from __future__ import annotations

import sqlite3
import unittest
from collections import Counter
from contextlib import closing
from datetime import date
from pathlib import Path
from unittest.mock import patch
from uuid import uuid4
from zipfile import ZipFile

from lxml import etree
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill
from openpyxl.worksheet.table import Table

from test_agile_eco_dates import make_row

import full_eco_refresh as refresh


def history_row(status, timestamp):
    return make_row(action="Change Status", nextstatus=status, localclienttime=timestamp)


class FakeClient:
    def __init__(self):
        self.calls = []
        self.fail = {"CA300"}

    def load_table(self, eco, class_name, table_name):
        self.calls.append((eco, class_name, table_name))
        if class_name != "ECO" or table_name != "History" or eco in self.fail:
            return []
        rows = [history_row("Submitted", "2026-06-16T13:01:10Z")]
        if eco != "CA400":
            rows.append(history_row("Released", "2026-06-17T13:28:17Z"))
        if eco == "CA200":
            rows.append(history_row("Released", "2026-06-19T12:00:00Z"))
        return rows


class FullRefreshTests(unittest.TestCase):
    @staticmethod
    def remove_fixture(folder):
        for path in folder.iterdir():
            path.unlink()
        folder.rmdir()

    def setUp(self):
        folder = Path(__file__).resolve().parents[1] / f".refresh-test-{uuid4().hex}"
        folder.mkdir()
        self.addCleanup(self.remove_fixture, folder)
        self.source = folder / "Tracker.xlsx"
        self.checkpoint = folder / "checkpoint.sqlite3"
        self.report = folder / "preview.xlsx"
        self.client = FakeClient()
        book = Workbook()
        sheet = book.active
        sheet.title = "Tracker"
        sheet.append([*refresh.HEADERS.values(), "Remarks"])
        for system, eco in (
            ("SYS1", "CA100"), ("SYS2", "ca100"), ("SYS3", "CA200"),
            ("SYS4", "CA300"), ("SYS5", "CA400"), ("SYS6", "N/A"),
        ):
            sheet.append([
                system, date(2026, 6, 15), eco, date(2026, 6, 17), 2, 2,
                date(2026, 6, 18), 3, 3, f"Manual note for {system}",
            ])
        sheet["D3"] = None
        sheet["G3"] = None
        sheet["E3"] = None
        sheet["F3"] = "=E3"
        sheet["D2"].fill = PatternFill("solid", fgColor="003366")
        sheet.protection.sheet = True
        sheet.add_table(Table(displayName="Table1", ref="A1:J7"))
        book.create_sheet("Sheet outside the tracker")["A1"] = "=1+2"
        book.save(self.source)
        book.close()

    def preview(self, retry_failed=False, attempts=1):
        refresh.preview(
            self.source, self.checkpoint, self.report, None, 1, attempts, retry_failed,
            client_factory=lambda: self.client,
        )

    def test_preview_resume_and_apply_preserve_tracker_data(self):
        original = self.source.read_bytes()
        self.preview()
        self.assertEqual(self.source.read_bytes(), original)
        self.assertEqual(
            Counter(eco for eco, cls, table in self.client.calls if (cls, table) == ("ECO", "History")),
            {"CA100": 1, "CA200": 1, "CA300": 1, "CA400": 1},
        )
        self.client.calls.clear()
        self.preview()
        self.assertEqual(self.client.calls, [])

        report = load_workbook(self.report)
        try:
            rows = list(report["Comparison"].values)
            self.assertEqual(len(rows), 6)
            self.assertEqual([r[4] for r in rows[1:]], ["OK", "OK", "Ambiguous", "Failed", "Partial"])
            self.assertEqual([rows[1][i].date() for i in (6, 7, 12, 13)], [
                date(2026, 6, 17), date(2026, 6, 16), date(2026, 6, 18), date(2026, 6, 17),
            ])
            self.assertEqual(rows[2][10:12], ("=E3", "=E3"))
            self.assertEqual(report["Comparison"]["K3"].data_type, "s")
        finally:
            report.close()

        backup = refresh.apply(self.source, self.checkpoint, self.report)
        self.assertEqual(backup.read_bytes(), original)
        with ZipFile(backup) as before, ZipFile(self.source) as after:
            part = refresh.get_sheet_part(before, "Tracker")
            self.assertEqual(before.namelist(), after.namelist())
            self.assertEqual([name for name in before.namelist() if before.read(name) != after.read(name)], [part])
            expected = {"D2", "E2", "F2", "G2", "H2", "I2", "D3", "E3", "G3", "H3", "I3", "D6", "E6", "F6"}
            cells = lambda xml: {
                cell.get("r"): etree.tostring(cell)
                for cell in etree.fromstring(xml).iter(f"{refresh.NS}c")
            }
            previous, current = cells(before.read(part)), cells(after.read(part))
            self.assertEqual(
                {key for key in previous.keys() | current.keys() if previous.get(key) != current.get(key)},
                expected,
            )
        book = load_workbook(self.source)
        try:
            sheet = book["Tracker"]
            self.assertEqual(sheet["G2"].value.date(), date(2026, 6, 17))
            self.assertEqual(sheet["G4"].value.date(), date(2026, 6, 18))
            self.assertEqual(sheet["G5"].value.date(), date(2026, 6, 18))
            self.assertEqual(sheet["G6"].value.date(), date(2026, 6, 18))
            self.assertEqual(sheet["F3"].value, "=E3")
            self.assertEqual(sheet["J2"].value, "Manual note for SYS1")
            self.assertEqual(sheet["D2"].fill.fgColor.rgb, "00003366")
            self.assertTrue(sheet.protection.sheet)
        finally:
            book.close()

    def test_apply_rejects_changed_identity_or_dates_without_writing(self):
        self.preview()
        original = self.source.read_bytes()
        for address, value in (
            ("A2", "MOVED"), ("C2", "OTHER100"), ("D2", date(2026, 7, 17)),
            ("G2", date(2026, 7, 18)), ("B2", date(2026, 7, 15)),
        ):
            with self.subTest(cell=address):
                self.source.write_bytes(original)
                book = load_workbook(self.source)
                book.active[address] = value
                book.save(self.source)
                book.close()
                changed = self.source.read_bytes()
                with self.assertRaisesRegex(ValueError, "changed since preview"):
                    refresh.apply(self.source, self.checkpoint, self.report)
                self.assertEqual(self.source.read_bytes(), changed)
        self.assertEqual(list(self.source.parent.glob("*.backup-*.xlsx")), [])

    def test_retry_only_requeries_failed_eco(self):
        self.preview()
        self.client.calls.clear()
        self.client.fail.clear()
        self.preview(retry_failed=True)
        self.assertEqual(self.client.calls, [("CA300", "ECO", "History")])
        with closing(sqlite3.connect(self.checkpoint)) as db:
            self.assertEqual(refresh.lookup_results(db)["CA300"]["status"], "OK")

    def test_resume_keeps_results_committed_before_interruption(self):
        original_lookup = refresh.lookup_eco

        def interrupt_second_lookup(eco, get_client, attempts):
            if eco == "CA200":
                raise KeyboardInterrupt
            return original_lookup(eco, get_client, attempts)

        with patch.object(refresh, "lookup_eco", side_effect=interrupt_second_lookup):
            with self.assertRaises(KeyboardInterrupt):
                self.preview()
        self.assertFalse(self.report.exists())
        with closing(sqlite3.connect(self.checkpoint)) as db:
            self.assertEqual(set(refresh.lookup_results(db)), {"CA100"})
        self.client.calls.clear()
        self.preview()
        self.assertTrue(self.report.exists())
        self.assertNotIn("CA100", {eco for eco, _, _ in self.client.calls})

    def test_lookup_retries_transient_failure(self):
        with (
            patch.object(refresh.agile, "fetch_eco_dates", side_effect=[
                RuntimeError("Offline"), refresh.agile.EcoDates("16 Jun 2026", "17 Jun 2026", "ECO", "History"),
            ]) as fetch,
            patch.object(refresh.time, "sleep"),
        ):
            outcome = refresh.lookup_eco("CA100", lambda: self.client, 2)
        self.assertEqual(outcome["attempts"], 2)
        self.assertEqual(outcome["status"], "OK")
        self.assertEqual(fetch.call_count, 2)

    def test_modified_report_cannot_be_applied(self):
        self.preview()
        original = self.source.read_bytes()
        with self.report.open("ab") as handle:
            handle.write(b"changed")
        with self.assertRaisesRegex(ValueError, "original completed preview"):
            refresh.apply(self.source, self.checkpoint, self.report)
        self.assertEqual(self.source.read_bytes(), original)
