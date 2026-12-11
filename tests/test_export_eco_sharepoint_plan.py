from __future__ import annotations

import json
import sqlite3
import unittest
from contextlib import closing
from pathlib import Path
from uuid import uuid4

import test_agile_eco_dates  # Provides the offline credential helper.

import export_eco_sharepoint_plan as exporter
import full_eco_refresh as refresh


class SharePointExportTests(unittest.TestCase):
    def setUp(self):
        self.folder = Path(__file__).resolve().parents[1] / f".sharepoint-export-test-{uuid4().hex}"
        self.folder.mkdir()
        self.addCleanup(self.remove_fixture)
        self.checkpoint = self.folder / "checkpoint.sqlite3"
        self.report = self.folder / "preview.xlsx"
        self.report.write_bytes(b"Original approved preview")
        self.cells = {
            "eco": ["s", "ca123"], "system": ["s", " Sys-1 "], "spec": ["d", "2026-06-15T00:00:00"],
            "submitted": ["d", "2026-06-17T00:00:00"], "submitted_days": ["n", 2],
            "submitted_weekdays": ["f", "=E2"], "released": ["n", None],
            "released_days": ["n", 99], "released_weekdays": ["n", 99],
        }
        self.lookup = {"status": "OK", "submitted": "2026-06-16", "released": "2026-06-17"}
        row = {"eco": "CA123", "cells": self.cells}
        changes, _ = refresh.plan_row(row, self.lookup)
        self.meta = {
            "version": refresh.CHECKPOINT_VERSION, "sheet": "Sheet1",
            "report_hash": refresh.digest(self.report), "rows": {"2": row}, "plan": {"2": changes},
        }
        with closing(sqlite3.connect(self.checkpoint)) as db:
            db.execute("CREATE TABLE results (eco TEXT PRIMARY KEY, data TEXT NOT NULL)")
            db.execute("INSERT INTO results VALUES (?, ?)", ("CA123", json.dumps(self.lookup)))
            db.execute("CREATE TABLE metadata (id INTEGER PRIMARY KEY, data TEXT NOT NULL)")
            db.execute("INSERT INTO metadata VALUES (1, ?)", (json.dumps(self.meta),))
            db.commit()

    def remove_fixture(self):
        for path in self.folder.iterdir():
            path.unlink()
        self.folder.rmdir()

    def update_metadata(self):
        with closing(sqlite3.connect(self.checkpoint)) as db:
            db.execute("UPDATE metadata SET data=? WHERE id=1", (json.dumps(self.meta),))
            db.commit()

    def test_export_reuses_exact_plan_and_keeps_inputs_read_only(self):
        original = self.checkpoint.read_bytes()
        report = self.report.read_bytes()
        plan = exporter.build_export(self.checkpoint, self.report, batch_rows=2)
        self.assertEqual(self.checkpoint.read_bytes(), original)
        self.assertEqual(self.report.read_bytes(), report)
        self.assertEqual(plan["cellCount"], 5)
        self.assertEqual(plan["batchRows"], 2)
        record = plan["records"][0]
        self.assertEqual((record["eco"], record["system"]), ("CA123", "SYS-1"))
        self.assertEqual(record["before"]["submitted_weekdays"], {"formula": "=E2"})
        self.assertEqual(record["before"]["spec"], 46188)
        self.assertIsNone(record["before"]["released"])
        self.assertEqual(record["changes"]["submitted"], 46189)
        self.assertEqual(record["changes"]["released"], 46190)
        self.assertNotIn("submitted_weekdays", record["changes"])

    def test_export_rejects_modified_report_or_checkpoint_plan(self):
        report = self.report.read_bytes()
        self.report.write_bytes(b"Modified preview")
        with self.assertRaisesRegex(ValueError, "unchanged Excel preview"):
            exporter.build_export(self.checkpoint, self.report, 2)
        self.report.write_bytes(report)
        self.meta["plan"]["2"]["submitted_days"] = 9
        self.update_metadata()
        with self.assertRaisesRegex(ValueError, "no longer match"):
            exporter.build_export(self.checkpoint, self.report, 2)

    def test_export_rejects_missing_results_or_duplicate_identities(self):
        self.meta["rows"]["3"] = self.meta["rows"]["2"]
        self.meta["plan"]["3"] = self.meta["plan"]["2"]
        self.update_metadata()
        with self.assertRaisesRegex(ValueError, "duplicate"):
            exporter.build_export(self.checkpoint, self.report, 2)
        with closing(sqlite3.connect(self.checkpoint)) as db:
            db.execute("DELETE FROM results")
            db.commit()
        with self.assertRaisesRegex(ValueError, "entire preview"):
            exporter.build_export(self.checkpoint, self.report, 2)
