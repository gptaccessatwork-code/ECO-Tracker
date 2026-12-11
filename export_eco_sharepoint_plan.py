"""Export a completed ECO refresh preview for the one-time SharePoint script."""

from __future__ import annotations

import argparse
import json
import math
import os
import sqlite3
from collections import Counter
from contextlib import closing
from datetime import date, datetime
from pathlib import Path

from openpyxl.utils.datetime import WINDOWS_EPOCH, to_excel

from full_eco_refresh import (
    CHECKPOINT_VERSION, DATE_KEYS, HEADERS, TARGETS, digest, lookup_results, plan_row, staged_file,
)


FIELDS = ("spec", *TARGETS)
MAX_BATCH_ROWS = 200
MAX_PAYLOAD_BYTES = 2_000_000


def identity(snapshot: dict) -> tuple[str, str]:
    cells = snapshot["cells"]
    key = tuple(str(cells[field][1] or "").strip().upper() for field in ("eco", "system"))
    return key[0], key[1]


def excel_value(snapshot: list):
    kind, value = snapshot
    if value is None:
        return None
    if kind == "d":
        return to_excel(datetime.fromisoformat(value), WINDOWS_EPOCH)
    if kind == "f" and isinstance(value, str) and value.startswith("="):
        return {"formula": value}
    if kind in {"s", "inlineStr", "n", "b"} and type(value) in (str, int, float, bool):
        if isinstance(value, float) and not math.isfinite(value):
            raise ValueError("The snapshot has a non-finite numeric value.")
        return value
    raise ValueError(f"Unsupported snapshot cell type {kind!r} in the proposed corrections.")


def build_export(checkpoint: Path, report: Path, batch_rows: int) -> dict:
    if not 1 <= batch_rows <= MAX_BATCH_ROWS:
        raise ValueError(f"Batch size must be between 1 and {MAX_BATCH_ROWS} records.")
    with closing(sqlite3.connect(checkpoint.resolve().as_uri() + "?mode=ro", uri=True)) as db:
        stored = db.execute("SELECT data FROM metadata WHERE id=1").fetchone()
        if not stored:
            raise ValueError("Checkpoint has no preview.")
        meta = json.loads(stored[0])
        results = lookup_results(db)
    report_hash = digest(report)
    if meta.get("version") != CHECKPOINT_VERSION or meta.get("report_hash") != report_hash:
        raise ValueError("Use the original, unchanged Excel preview from the completed checkpoint.")
    if set(results) != {row["eco"] for row in meta["rows"].values()}:
        raise ValueError("The checkpoint does not contain results for the entire preview.")
    rebuilt = {}
    for row_id, row in meta["rows"].items():
        changes, _ = plan_row(row, results[row["eco"]])
        if changes:
            rebuilt[row_id] = changes
    if rebuilt != meta["plan"]:
        raise ValueError("Saved corrections no longer match the validated lookup results.")

    identities = Counter(identity(row) for row in meta["rows"].values())
    records = []
    for row_id, changes in sorted(rebuilt.items(), key=lambda pair: int(pair[0])):
        row = meta["rows"][row_id]
        eco, system = identity(row)
        if not eco or not system or identities[(eco, system)] != 1:
            raise ValueError(f"Missing or duplicate ECO/System Number in the checkpoint: {eco} / {system}.")
        approved = {}
        for field, value in changes.items():
            if field not in TARGETS or row["cells"][field][0] == "f":
                raise ValueError(f"Invalid write to {HEADERS.get(field, field)}: {eco} / {system}.")
            if field in DATE_KEYS:
                approved[field] = int(to_excel(date.fromisoformat(value), WINDOWS_EPOCH))
            elif type(value) is int:
                approved[field] = value
            else:
                raise ValueError(f"Non-integer turnaround time: {eco} / {system}.")
        records.append({
            "eco": eco, "system": system,
            "before": {field: excel_value(row["cells"][field]) for field in FIELDS},
            "changes": approved,
        })

    return {
        "schemaVersion": 1,
        "planId": report_hash,
        "sheetName": meta["sheet"],
        "tableName": "Table1",
        "dateSystem": 1900,
        "batchRows": batch_rows,
        "cellCount": sum(len(record["changes"]) for record in records),
        "records": records,
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--checkpoint", required=True, type=Path)
    parser.add_argument("--report", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--batch-rows", type=int, default=MAX_BATCH_ROWS)
    args = parser.parse_args()
    try:
        if args.output.suffix.lower() != ".json" or args.output.exists():
            raise ValueError("Use a new .json output file.")
        plan = build_export(args.checkpoint, args.report, args.batch_rows)
        data = json.dumps(plan, ensure_ascii=True, separators=(",", ":"), allow_nan=False).encode()
        if len(data) > MAX_PAYLOAD_BYTES:
            raise ValueError(f"Plan exceeds this script's {MAX_PAYLOAD_BYTES:,}-byte payload budget.")
        with staged_file(args.output) as stage:
            stage.write_bytes(data)
            # Rename rather than replace so an existing output is protected on Windows.
            if args.output.exists():
                raise ValueError("The output file already exists.")
            os.rename(stage, args.output)
        rows = len(plan["records"])
        batches = (rows + args.batch_rows - 1) // args.batch_rows
        print(f"Exported {rows} records, {plan['cellCount']} cells, {batches} batches, {len(data):,} bytes.")
    except (ValueError, OSError, sqlite3.Error, KeyError) as exc:
        parser.exit(1, f"Export failed: {exc}" + os.linesep)


if __name__ == "__main__":
    main()
