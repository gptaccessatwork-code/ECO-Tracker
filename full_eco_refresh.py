"""Preview or apply a standalone full refresh of the Spec Award ECO tracker."""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sqlite3
import tempfile
import threading
import time
from collections import Counter
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from contextlib import closing, contextmanager
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.styles.numbers import is_date_format
from openpyxl.utils.cell import column_index_from_string, get_column_letter
from openpyxl.utils.datetime import to_excel
from requests.exceptions import RequestException
from zeep.exceptions import TransportError

import agile_eco_dates as agile
from workbook_sync_utils import MAIN_NS, REL_NS, _resolve_worksheet_part, is_workbook_open


HEADERS = {
    "system": "System Number",
    "spec": "Spec Award Date",
    "eco": "ECO Number",
    "submitted": "Submitted Date",
    "submitted_days": "Delta (Spec to Submitted)",
    "submitted_weekdays": "Delta (excl weekend)",
    "released": "Released Date",
    "released_days": "Delta (Spec to Released)",
    "released_weekdays": "Delta (excl weekend)2",
}
TARGETS = tuple(HEADERS)[3:]
CLASS_IDENTIFIERS = ["ECO", "Change Orders", "Change"]
NS = f"{{{MAIN_NS}}}"
CHECKPOINT_VERSION = 1


def digest(path):
    with path.open("rb") as handle:
        return hashlib.file_digest(handle, "sha256").hexdigest()


@contextmanager
def staged_file(destination):
    fd, name = tempfile.mkstemp(dir=destination.parent, suffix=destination.suffix)
    os.close(fd)
    path = Path(name)
    try:
        yield path
    finally:
        path.unlink(missing_ok=True)


@contextmanager
def run_lock(path):
    """Release the operating-system lock even if the process is terminated."""
    with path.with_suffix(path.suffix + ".lock").open("a+b") as handle:
        if os.name == "nt":
            import msvcrt

            handle.seek(0)
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl

            fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
        yield


def tracking_number(value):
    if value is None or isinstance(value, bool):
        return None
    text = str(value).strip().upper()
    if agile.is_unusable_tracking_number(text) or not re.fullmatch(
        r"(?=.*[0-9])[A-Z0-9][A-Z0-9._/-]*", text
    ):
        return None
    return text


def tracker_columns(sheet):
    headers = [str(cell.value or "").strip().casefold() for cell in sheet[1]]
    result = {}
    for key, header in HEADERS.items():
        matches = [i for i, value in enumerate(headers, 1) if value == header.casefold()]
        if len(matches) != 1:
            raise ValueError(f"{sheet.title}: expected one column named {header!r}.")
        result[key] = matches[0]
    return result


def cell_snapshot(cell):
    value = cell.value
    if isinstance(value, (date, datetime)):
        value = value.isoformat()
    elif not isinstance(value, (str, int, float, bool, type(None))):
        # Formula objects are never writable targets. Keep their attributes for validation.
        value = vars(value)
    return [cell.data_type, value]


def snapshot_tracker(source, sheet_name):
    with source.open("rb") as handle:
        workbook = load_workbook(handle)
    try:
        if sheet_name:
            sheet = workbook[sheet_name]
        else:
            candidates = [sheet for sheet in workbook if "Table1" in sheet.tables]
            if len(candidates) != 1:
                raise ValueError("Specify --sheet if the tracker has no unique Table1.")
            sheet = candidates[0]
        columns = tracker_columns(sheet)
        rows = {}
        skipped = Counter()
        for row in range(2, sheet.max_row + 1):
            eco = sheet.cell(row, columns["eco"])
            key = tracking_number(eco.value) if eco.data_type != "f" else None
            if key:
                rows[str(row)] = {
                    "eco": key,
                    "cells": {name: cell_snapshot(sheet.cell(row, col)) for name, col in columns.items()},
                }
            else:
                skipped["blank ECO" if eco.value in (None, "") else "invalid or N/A ECO"] += 1
        return sheet.title, columns, rows, dict(skipped)
    finally:
        workbook.close()


def initialize_checkpoint(db, source, report, sheet):
    db.execute("CREATE TABLE IF NOT EXISTS metadata (id INTEGER PRIMARY KEY, data TEXT NOT NULL)")
    db.execute("CREATE TABLE IF NOT EXISTS results (eco TEXT PRIMARY KEY, data TEXT NOT NULL)")
    existing = db.execute("SELECT data FROM metadata WHERE id=1").fetchone()
    if existing:
        meta = json.loads(existing[0])
        if (
            meta["version"] != CHECKPOINT_VERSION or meta["source"] != str(source)
            or meta["report"] != str(report) or (sheet and meta["sheet"] != sheet)
        ):
            raise ValueError("Checkpoint belongs to a different workbook, report, or format.")
        return meta
    if report.exists():
        raise ValueError("Use a new report path when starting a new checkpoint.")

    name, columns, rows, skipped = snapshot_tracker(source, sheet)
    meta = {
        "version": CHECKPOINT_VERSION, "source": str(source), "sheet": name,
        "report": str(report), "as_of": agile.singapore_today().isoformat(),
        "columns": columns, "rows": rows, "skipped": skipped,
    }
    db.execute("INSERT INTO metadata VALUES (1, ?)", (json.dumps(meta),))
    db.commit()
    return meta


def lookup_results(db):
    return {eco: json.loads(value) for eco, value in db.execute("SELECT eco,data FROM results")}


def lookup_eco(eco, get_client, attempts):
    for attempt in range(1, attempts + 1):
        try:
            result = agile.fetch_eco_dates(
                get_client(), eco, CLASS_IDENTIFIERS, agile.DEFAULT_TABLE_CANDIDATES, False,
                reject_ambiguous=True,
            )
            submitted = agile.parse_sheet_date(result.submitted_date)
            released = agile.parse_sheet_date(result.released_date)
            if submitted and released and released < submitted:
                raise agile.AmbiguousEcoDatesError("Released date precedes Submitted date.")
            return {
                "status": "OK" if submitted and released else "Partial",
                "submitted": submitted.isoformat() if submitted else None,
                "released": released.isoformat() if released else None,
                "source": f"{result.class_identifier} / {result.table_identifier}",
                "detail": "" if submitted and released else "A milestone date was unavailable.",
                "attempts": attempt,
            }
        except agile.AmbiguousEcoDatesError as exc:
            return {"status": "Ambiguous", "detail": str(exc), "attempts": attempt}
        except (RuntimeError, RequestException, TransportError, OSError) as exc:
            if attempt == attempts:
                return {"status": "Failed", "detail": str(exc)[:1000], "attempts": attempt}
            time.sleep(attempt)
    raise AssertionError("Lookup requires at least one attempt.")


def complete_lookups(db, meta, workers, attempts, retry_failed, client_factory=None):
    results = lookup_results(db)
    ecos = list(dict.fromkeys(row["eco"] for row in meta["rows"].values()))
    pending = [
        eco for eco in ecos
        if eco not in results or (retry_failed and results[eco]["status"] == "Failed")
    ]
    print(f"{len(meta['rows'])} rows, {len(ecos)} unique ECOs. {len(pending)} lookups to run.", flush=True)
    if not pending:
        return results

    local = threading.local()
    if client_factory is None:
        credentials = agile.load_agile_credentials()

        def client_factory():
            return agile.AgileEcoClient(*credentials, request_timeout=8)

    def get_client():
        if not hasattr(local, "client"):
            local.client = client_factory()
        return local.client

    queue = iter(pending)
    with ThreadPoolExecutor(max_workers=workers) as pool:
        running = {}

        def enqueue():
            eco = next(queue, None)
            if eco is not None:
                running[pool.submit(lookup_eco, eco, get_client, attempts)] = eco

        for _ in range(workers):
            enqueue()
        completed = len(ecos) - len(pending)
        while running:
            done, _ = wait(running, return_when=FIRST_COMPLETED)
            for future in done:
                eco = running.pop(future)
                outcome = future.result()
                db.execute("INSERT OR REPLACE INTO results VALUES (?, ?)", (eco, json.dumps(outcome)))
                db.commit()
                results[eco] = outcome
                completed += 1
                if completed % 50 == 0 or completed == len(ecos):
                    print(f"Lookups checkpointed: {completed}/{len(ecos)}", flush=True)
                enqueue()
    return results


def stored_date(snapshot):
    value = snapshot[1]
    if snapshot[0] == "d":
        return datetime.fromisoformat(value).date()
    return agile.parse_sheet_date(value)


def plan_row(row, result):
    cells = row["cells"]
    updates = {}
    notes = []
    if result["status"] not in {"OK", "Partial"}:
        return updates, notes
    if cells["system"][0] == "f" or not str(cells["system"][1] or "").strip():
        return updates, ["System Number is blank or a formula. Review this row."]

    existing = {key: stored_date(cells[key]) for key in ("submitted", "released")}
    proposed = existing.copy()
    for key in proposed:
        value = result.get(key)
        if value is None:
            if existing[key]:
                notes.append(f"Existing {HEADERS[key]} retained because Agile provided no date.")
            continue
        if cells[key][0] == "f":
            notes.append(f"{HEADERS[key]} formula retained.")
            continue
        proposed[key] = date.fromisoformat(value)
        if proposed[key] != existing[key]:
            updates[key] = proposed[key].isoformat()

    if proposed["submitted"] and proposed["released"] and proposed["released"] < proposed["submitted"]:
        return {}, notes + ["Result conflicts with an existing milestone. Review both dates."]

    base = stored_date(cells["spec"])
    if base is None:
        return updates, notes + ["Spec Award Date unavailable. Existing deltas retained."]

    for milestone in ("submitted", "released"):
        # Leave unresolved or formula-driven milestones and their stored deltas alone.
        if not result.get(milestone) or cells[milestone][0] == "f":
            continue
        end = proposed[milestone]
        for suffix, calculate in (
            ("days", agile.calculate_delta_days),
            ("weekdays", agile.calculate_delta_excluding_weekends),
        ):
            key = f"{milestone}_{suffix}"
            proposed_delta = calculate(base, end)
            if cells[key][0] == "f":
                notes.append(f"{HEADERS[key]} formula retained.")
            elif cells[key][1] != proposed_delta:
                updates[key] = proposed_delta
    return updates, notes


DATE_KEYS = {"submitted", "released"}
DATE_LABELS = {
    "submitted_days": "Submitted calendar days",
    "submitted_weekdays": "Submitted weekdays",
    "released_days": "Released calendar days",
    "released_weekdays": "Released weekdays",
}


def append_report_row(sheet, values, row_number=None):
    if row_number is None:
        row_number = sheet.max_row + 1
    for column, value in enumerate(values, 1):
        if isinstance(value, dict):
            value = json.dumps(value)
        cell = sheet.cell(row_number, column, value)
        if cell.data_type == "f":
            cell.data_type = "s"
        if cell.data_type == "d":
            cell.number_format = "dd mmm yyyy"


def create_report(db, meta, results, report):
    workbook = Workbook()
    overview = workbook.active
    overview.title = "Summary"
    comparison = workbook.create_sheet("Comparison")
    headers = ["Tracker row", "System Number", "ECO Number", "Spec Award Date", "Lookup", "Action"]
    for key in TARGETS:
        label = DATE_LABELS.get(key, HEADERS[key])
        headers.extend([f"Existing {label}", f"Proposed {label}"])
    headers.extend(["Agile source", "Details"])
    comparison.append(headers)

    plan = {}
    summary = Counter()
    for line, (index, row) in enumerate(meta["rows"].items(), start=2):
        result = results[row["eco"]]
        updates, notes = plan_row(row, result)
        cells = row["cells"]
        if updates:
            plan[index] = updates
        action = "Update" if updates else "No change"
        if result["status"] != "OK" or notes:
            action = "Update and review" if updates else "Review"
        summary[(result["status"], action)] += 1
        values = [
            int(index), cells["system"][1], cells["eco"][1],
            stored_date(cells["spec"]) or cells["spec"][1], result["status"], action,
        ]
        for key in TARGETS:
            current = cells[key][1]
            proposed = updates.get(key)
            if key in DATE_KEYS:
                current = stored_date(cells[key]) or current
                proposed = date.fromisoformat(proposed) if proposed else None
            values.extend([current, proposed if key in updates else current])
        details = " ".join(part for part in (result["detail"], *notes) if part)
        append_report_row(comparison, values + [result.get("source"), details], line)

    overview.append(["Spec Award ECO refresh preview", "Count or value"])
    for label, value in (
        ("Workbook", meta["source"]), ("Worksheet", meta["sheet"]),
        ("Snapshot date (Singapore)", meta["as_of"]), ("Workbook rows with valid ECO", len(meta["rows"])),
        ("Unique ECO lookups", len(results)), ("Rows with proposed updates", len(plan)),
        ("Cells with proposed updates", sum(len(changes) for changes in plan.values())),
        *meta["skipped"].items(),
    ):
        append_report_row(overview, [label, value])
    for status, count in sorted(Counter(result["status"] for result in results.values()).items()):
        overview.append([f"Unique ECOs with lookup status {status}", count])
    for (status, action), count in sorted(summary.items()):
        overview.append([f"Workbook rows: {status} / {action}", count])
    overview.append(["Proposed values reflect the apply plan. Unresolved values and formulas are retained."])

    for sheet in (overview, comparison):
        sheet.freeze_panes = "G2" if sheet == comparison else "A2"
        for cell in sheet[1]:
            cell.fill = PatternFill("solid", fgColor="17365D")
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
    overview.column_dimensions["A"].width = 61
    overview.column_dimensions["B"].width = 79
    comparison.auto_filter.ref = comparison.dimensions
    comparison.row_dimensions[1].height = 32
    for col in range(1, len(headers) + 1):
        comparison.column_dimensions[get_column_letter(col)].width = 22
    comparison.column_dimensions["A"].width = 13
    comparison.column_dimensions["T"].width = 72

    with staged_file(report) as stage:
        workbook.save(stage)
        os.replace(stage, report)
    workbook.close()
    meta["plan"] = plan
    meta["report_hash"] = digest(report)
    db.execute("UPDATE metadata SET data=? WHERE id=1", (json.dumps(meta),))
    db.commit()
    print(f"Preview saved: {report} ({len(plan)} rows with proposed updates)", flush=True)


def preview(source, checkpoint, report, sheet, workers, attempts, retry_failed, client_factory=None):
    with run_lock(checkpoint), closing(sqlite3.connect(checkpoint)) as db:
        meta = initialize_checkpoint(db, source, report, sheet)
        if retry_failed and "report_hash" in meta:
            # An interrupted retry must not leave the old report eligible to apply.
            del meta["report_hash"]
            db.execute("UPDATE metadata SET data=? WHERE id=1", (json.dumps(meta),))
            db.commit()
        results = complete_lookups(db, meta, workers, attempts, retry_failed, client_factory)
        create_report(db, meta, results, report)


def get_sheet_part(package, sheet_name):
    workbook = etree.fromstring(package.read("xl/workbook.xml"))
    relationships = etree.fromstring(package.read("xl/_rels/workbook.xml.rels"))
    sheet_id = next(
        sheet.get(f"{{{REL_NS}}}id") for sheet in workbook.findall(f"{NS}sheets/{NS}sheet")
        if sheet.get("name") == sheet_name
    )
    return next(
        _resolve_worksheet_part(rel.get("Target"))
        for rel in relationships if rel.get("Id") == sheet_id
    )


def patch_sheet(content, updates):
    tree = etree.parse(BytesIO(content))
    rows = tree.getroot().find(f"{NS}sheetData")
    remaining = set(updates)
    for row in rows.findall(f"{NS}row"):
        changes = updates.get(row.get("r"))
        if not changes:
            continue
        remaining.remove(row.get("r"))
        cells = {cell.get("r"): cell for cell in row.findall(f"{NS}c")}
        for address, (kind, value) in changes.items():
            cell = cells.get(address)
            if cell is None:
                cell = etree.Element(f"{NS}c", r=address)
                col = column_index_from_string(address.rstrip("0123456789"))
                for existing in row.findall(f"{NS}c"):
                    if column_index_from_string(existing.get("r").rstrip("0123456789")) > col:
                        row.insert(row.index(existing), cell)
                        break
                else:
                    row.append(cell)
            if cell.find(f"{NS}f") is not None:
                raise ValueError(f"Formula at {address} was not eligible for replacement.")
            for child in tuple(cell):
                if child.tag in {f"{NS}v", f"{NS}is"}:
                    cell.remove(child)
            cell.set("t", kind)
            if kind == "inlineStr":
                text = etree.Element(f"{NS}is")
                etree.SubElement(text, f"{NS}t").text = value
                cell.insert(0, text)
            else:
                number = etree.Element(f"{NS}v")
                number.text = str(value)
                cell.insert(0, number)
    if remaining:
        raise ValueError(f"Worksheet XML is missing {len(remaining)} rows from the apply plan.")
    return etree.tostring(tree, encoding="UTF-8", xml_declaration=True)


def validate_and_prepare(original, meta):
    workbook = load_workbook(BytesIO(original))
    try:
        sheet = workbook[meta["sheet"]]
        columns = tracker_columns(sheet)
        if columns != meta["columns"]:
            raise ValueError("Tracker columns moved after preview. Create a new preview.")
        stale = []
        updates = {}
        for index, changes in meta["plan"].items():
            row = int(index)
            expected = meta["rows"][index]["cells"]
            live = {key: sheet.cell(row, col) for key, col in columns.items()}
            if any(cell_snapshot(cell) != expected[key] for key, cell in live.items()):
                stale.append(index)
                continue
            updates[index] = {}
            for key, value in changes.items():
                cell = live[key]
                if cell.data_type == "f":
                    raise ValueError(f"Formula at {cell.coordinate} cannot be updated.")
                if key in DATE_KEYS and is_date_format(cell.number_format):
                    kind, value = "n", to_excel(date.fromisoformat(value), workbook.epoch)
                else:
                    kind = "inlineStr" if key in DATE_KEYS else "n"
                updates[index][cell.coordinate] = (kind, value)
        if stale:
            indexes = ", ".join(stale[:15])
            raise ValueError(
                f"{len(stale)} proposed rows changed since preview (rows {indexes}). "
                "Create a new preview before applying."
            )
        return updates
    finally:
        workbook.close()


def apply(source, checkpoint, report):
    if not checkpoint.is_file() or not report.is_file():
        raise ValueError("Apply requires the completed preview report and checkpoint.")
    with run_lock(checkpoint), run_lock(source), closing(sqlite3.connect(checkpoint)) as db:
        row = db.execute("SELECT data FROM metadata WHERE id=1").fetchone()
        if not row:
            raise ValueError("Checkpoint has no completed preview.")
        meta = json.loads(row[0])
        if (
            meta["version"] != CHECKPOINT_VERSION or meta["source"] != str(source)
            or meta["report"] != str(report) or meta.get("report_hash") != digest(report)
        ):
            raise ValueError("Apply requires the original completed preview for this workbook.")
        if not meta["plan"]:
            print("Preview has no changes to apply.")
            return None
        if os.name == "nt" and is_workbook_open(source):
            raise ValueError("Close the tracker workbook before applying.")

        original = source.read_bytes()
        original_hash = hashlib.sha256(original).hexdigest()
        updates = validate_and_prepare(original, meta)
        with staged_file(source) as stage:
            with ZipFile(BytesIO(original)) as package, ZipFile(stage, "w") as output:
                part = get_sheet_part(package, meta["sheet"])
                for info in package.infolist():
                    data = package.read(info)
                    if info.filename == part:
                        data = patch_sheet(data, updates)
                    output.writestr(info, data)
                output.comment = package.comment
            backup_time = datetime.now(agile.SINGAPORE_TZ).strftime("%Y%m%d-%H%M%S-%f")
            backup = source.with_name(f"{source.stem}.backup-{backup_time}{source.suffix}")
            with backup.open("xb") as handle:
                handle.write(original)
                handle.flush()
                os.fsync(handle.fileno())
            if digest(source) != original_hash or (os.name == "nt" and is_workbook_open(source)):
                raise ValueError(f"Workbook changed or opened during apply. Backup: {backup}")
            os.replace(stage, source)
        print(f"Applied {sum(len(cells) for cells in updates.values())} cells in {len(updates)} rows.")
        print(f"Backup: {backup}")
        return backup


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    modes = parser.add_subparsers(dest="mode", required=True)
    for name in ("preview", "apply"):
        command = modes.add_parser(name)
        command.add_argument("--workbook", required=True, type=Path)
        command.add_argument("--report", required=True, type=Path)
        command.add_argument("--checkpoint", required=True, type=Path)
        if name == "preview":
            command.add_argument("--sheet")
            command.add_argument("--workers", type=int, choices=range(1, 9), default=5)
            command.add_argument("--attempts", type=int, choices=range(1, 6), default=2)
            command.add_argument("--retry-failed", action="store_true")

    args = parser.parse_args()
    source, checkpoint, report = (path.resolve() for path in (args.workbook, args.checkpoint, args.report))
    if len({source, checkpoint, report}) != 3 or checkpoint.suffix.lower() != ".sqlite3":
        parser.error("Use distinct workbook, report, and .sqlite3 checkpoint paths.")
    if source.suffix.lower() != ".xlsx" or report.suffix.lower() != ".xlsx":
        parser.error("Use .xlsx files for the tracker and report.")
    try:
        if args.mode == "preview":
            preview(source, checkpoint, report, args.sheet, args.workers, args.attempts, args.retry_failed)
        else:
            apply(source, checkpoint, report)
    except KeyboardInterrupt:
        parser.exit(130, "Interrupted. Rerun preview with the same paths to resume." + os.linesep)
    except (ValueError, OSError, sqlite3.Error) as exc:
        parser.exit(1, f"Refresh failed: {exc}" + os.linesep)


if __name__ == "__main__":
    main()
