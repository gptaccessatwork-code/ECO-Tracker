from __future__ import annotations

import sys
import types
import unittest
from datetime import date
from io import BytesIO
from pathlib import Path
from typing import Any
from unittest.mock import patch

from lxml import etree
from openpyxl import Workbook, load_workbook


PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

# Unit tests never load credentials, so keep the test suite independent of the
# shared Scripts-folder credential helper used in production.
credentials_module = types.ModuleType("script_credentials")
credentials_module.get_agile_credentials = lambda: ("", "")
credentials_module.credentials_file = lambda start=None: PROJECT_ROOT / "script_credentials.json"
sys.modules.setdefault("script_credentials", credentials_module)

import agile_eco_dates as subject


def make_row(**fields: str) -> dict[str, Any]:
    elements = []
    for name, value in fields.items():
        element = etree.Element(name)
        element.text = value
        elements.append(element)
    return {"_value_1": elements}


class FakeAgileClient:
    def __init__(self, rows_by_table: dict[str, list[dict[str, Any]]]) -> None:
        self.rows_by_table = rows_by_table
        self.calls: list[tuple[str, str]] = []

    def load_table(
        self,
        eco_number: str,
        class_identifier: str,
        table_identifier: str,
    ) -> list[dict[str, Any]]:
        self.calls.append((class_identifier, table_identifier))
        return self.rows_by_table.get(table_identifier, [])


class TrackingNumberTests(unittest.TestCase):
    def test_not_applicable_variants_are_unusable(self) -> None:
        variants = (
            "",
            " ",
            "NA",
            "na",
            "N/A",
            "N.A.",
            "N-A",
            "N A",
            "#N/A",
            "None",
            "not applicable",
            "Not-Applicable",
        )

        for value in variants:
            with self.subTest(value=value):
                self.assertTrue(subject.is_unusable_tracking_number(value))

    def test_real_identifiers_remain_usable(self) -> None:
        for value in ("CA90662HB", "DSM26134", "NA123", "N/A-123"):
            with self.subTest(value=value):
                self.assertFalse(subject.is_unusable_tracking_number(value))

    def test_only_explicit_not_applicable_values_request_delta_cleanup(self) -> None:
        for value in ("NA", "n/a", "N.A.", "None", "Not Applicable"):
            with self.subTest(value=value):
                self.assertTrue(subject.is_not_applicable_tracking_number(value))

        self.assertFalse(subject.is_not_applicable_tracking_number(""))
        self.assertFalse(subject.is_not_applicable_tracking_number("CA90662HB"))

    def test_delta_cleanup_preserves_non_delta_cells(self) -> None:
        workbook = Workbook()
        worksheet = workbook.active
        worksheet["C2"] = "N/A"
        worksheet["E2"] = 14
        worksheet["F2"] = 10
        worksheet["H2"] = 14
        worksheet["I2"] = 10
        worksheet["J2"] = "Slot has been cancelled by AMAT."

        subject.clear_row_delta_cells(worksheet, 2, ["E", "F", "H", "I"])

        self.assertEqual(worksheet["C2"].value, "N/A")
        for column in ("E", "F", "H", "I"):
            self.assertIsNone(worksheet[f"{column}2"].value)
        self.assertEqual(worksheet["J2"].value, "Slot has been cancelled by AMAT.")
        workbook.close()


class SelfTestTests(unittest.TestCase):
    def test_credentials_result_uses_shared_credentials_path(self) -> None:
        with (
            patch.object(
                subject,
                "load_agile_credentials",
                return_value=("test-user", "test-password"),
            ),
            patch.object(subject, "dispatch_outlook_application", return_value=object()),
        ):
            results = subject.collect_self_test_results(None, None, "", "", "")

        credentials_result = next(
            result for result in results if result.label == "Agile credentials file"
        )
        self.assertTrue(credentials_result.ok)
        self.assertIn("script_credentials.json", credentials_result.detail)


class AgileDateExtractionTests(unittest.TestCase):
    def test_timestamp_formats_convert_to_singapore(self) -> None:
        for raw, expected in (
            ("2026-06-16T13:01:10.000Z", "2026-06-16T21:01:10+08:00"),
            ("2026-06-17T13:28:17Z", "2026-06-17T21:28:17+08:00"),
            ("2026-06-16T06:01:10-07:00", "2026-06-16T21:01:10+08:00"),
            ("2026-06-16T21:01:10+0800", "2026-06-16T21:01:10+08:00"),
            ("2026-06-16T13:01:10 UTC", "2026-06-16T21:01:10+08:00"),
            ("16 Jun 2026 06:01:10 AM PDT", "2026-06-16T21:01:10+08:00"),
            ("07 Dec 2026 08:00:00 AM PST", "2026-12-08T00:00:00+08:00"),
            ("2026-11-01T01:30:00 PDT", "2026-11-01T16:30:00+08:00"),
            ("2026-11-01T01:30:00 PST", "2026-11-01T17:30:00+08:00"),
            ("6/16/2026 06:01:10 AM", "2026-06-16T21:01:10+08:00"),
            ("12/7/2026 08:00:00 AM", "2026-12-08T00:00:00+08:00"),
        ):
            with self.subTest(raw=raw):
                self.assertEqual(subject.convert_agile_time_to_singapore(raw).isoformat(), expected)

        self.assertIsNone(subject.convert_agile_time_to_singapore("invalid"))

    def test_history_matches_the_destination_of_status_changes(self) -> None:
        rows = [
            make_row(
                action="Change Status", status="Released", nextstatus="Implemented",
                localclienttime="2026-06-18T06:00:00Z",
            ),
            make_row(
                action="Change Status", status="Submitted", nextstatus="CCB",
                localclienttime="2026-06-16T23:45:29Z",
            ),
            make_row(
                action="Change Status", status="Pending", nextstatus="45597SUBMITTEDSubmitted",
                localclienttime="2026-06-16T06:01:10-07:00",
            ),
            make_row(
                action="Change Status", details="Austin Change Orders.CCB=>Austin Change Orders.Released",
                localclienttime="2026-06-17T13:28:17Z",
            ),
            make_row(action="Approve", nextstatus="Released", localclienttime="2026-06-01T00:00:00Z"),
            make_row(action="Change Status", nextstatus="Unreleased", localclienttime="2026-06-01T00:00:00Z"),
            make_row(action="Change Status", nextstatus="Released", localclienttime="invalid"),
            make_row(action="Change Status", nextstatus="Released", localclienttime="2026-06-20T00:00:00Z"),
            make_row(action="Change Status", nextstatus="Released", localclienttime="2026-06-17T15:00:00+01:00"),
        ]
        milestones = subject.extract_milestone_times(rows, "History")
        self.assertEqual(
            {name: timestamp.isoformat() for name, timestamp in milestones.items()},
            {
                "submitted": "2026-06-16T21:01:10+08:00",
                "ccb": "2026-06-17T07:45:29+08:00",
                "released": "2026-06-17T21:28:17+08:00",
                "implemented": "2026-06-18T14:00:00+08:00",
            },
        )

    def test_workflow_uses_status_exits_and_excludes_approval_rows(self) -> None:
        rows = [
            make_row(workflowstatus="Implemented", localclienttime="2026-06-19T00:00:00Z"),
            make_row(workflowstatus="Released", localclienttime="2026-06-18T06:00:00Z"),
            make_row(workflowstatus="CCB", action="Approved", localclienttime="2026-06-16T01:00:00Z"),
            make_row(workflowstatus="CCB", reviewer="Reviewer", localclienttime="2026-06-16T02:00:00Z"),
            make_row(
                workflowstatus="45600CCBCCB", action="Change Status",
                statuschangedby="Operator", localclienttime="2026-06-17T13:28:17Z",
            ),
            make_row(workflowstatus="Submitted", localclienttime="2026-06-16T23:45:29Z"),
            make_row(workflowstatus="Pending", localclienttime="2026-06-16T13:01:10Z"),
            make_row(workflowstatus="Pending"),
        ]
        milestones = subject.extract_milestone_times(rows, "Workflow")
        self.assertEqual(
            {name: timestamp.isoformat() for name, timestamp in milestones.items()},
            {
                "submitted": "2026-06-16T21:01:10+08:00",
                "ccb": "2026-06-17T07:45:29+08:00",
                "released": "2026-06-17T21:28:17+08:00",
                "implemented": "2026-06-18T14:00:00+08:00",
            },
        )
        self.assertEqual(subject.extract_milestone_times(rows[:1] + rows[2:4], "Workflow"), {})
        result = subject.fetch_eco_dates(
            FakeAgileClient({"42": rows}), "TEST-ECO", ["ECO"], ["42"], False
        )
        self.assertEqual((result.submitted_date, result.released_date), ("16 Jun 2026", "17 Jun 2026"))

    def test_cover_page_date_released_is_recognized(self) -> None:
        submitted, released = subject.extract_status_dates(
            [
                make_row(
                    status="45603RELEASEDReleased",
                    datereleased="2026-07-29T00:00:45.000Z",
                )
            ]
        )

        self.assertIsNone(submitted)
        self.assertEqual(released, "29 Jul 2026")

    def test_change_status_next_status_is_recognized(self) -> None:
        submitted, released = subject.extract_status_dates(
            [
                make_row(
                    status="45600CCBCCB",
                    nextstatus="45603RELEASEDReleased",
                    action="65CHANGE_STATUSChange Status",
                    localclienttime="2026-07-28T02:38:43.000Z",
                    details="Austin Change Orders.CCB=>Austin Change Orders.Released",
                )
            ]
        )

        self.assertIsNone(submitted)
        self.assertEqual(released, "28 Jul 2026")

    def test_partial_history_result_is_completed_from_cover_page(self) -> None:
        client = FakeAgileClient(
            {
                "History": [
                    make_row(
                        status="45594PENDINGPending",
                        nextstatus="45597SUBMITTEDSubmitted",
                        action="65CHANGE_STATUSChange Status",
                        localclienttime="2026-07-27T13:02:02.000Z",
                        details="Pending=>Submitted",
                    )
                ],
                "Cover Page": [
                    make_row(
                        status="45603RELEASEDReleased",
                        datereleased="2026-07-29T00:00:45.000Z",
                    )
                ],
            }
        )

        result = subject.fetch_eco_dates(
            client=client,
            eco_number="TEST-ECO",
            class_identifiers=["ECO"],
            table_identifiers=["History", "Cover Page", "Workflow"],
            inspect=False,
        )

        self.assertEqual(result.submitted_date, "27 Jul 2026")
        self.assertEqual(result.released_date, "29 Jul 2026")
        self.assertEqual(result.table_identifier, "History, Cover Page")
        self.assertEqual(
            client.calls,
            [("ECO", "History"), ("ECO", "Cover Page")],
        )


class EmailBridgeTests(unittest.TestCase):
    def test_outlook_send_receive_is_requested_without_showing_dialog(self) -> None:
        class FakeNamespace:
            def __init__(self) -> None:
                self.calls: list[bool] = []

            def SendAndReceive(self, show_progress: bool) -> None:
                self.calls.append(show_progress)

        namespace = FakeNamespace()

        self.assertTrue(subject.request_outlook_send_receive(namespace))
        self.assertEqual(namespace.calls, [False])

    def test_bridge_rejects_invalid_wait_settings_before_starting_outlook(self) -> None:
        with self.assertRaisesRegex(ValueError, "wait-seconds cannot be negative"):
            subject.run_email_bridge(
                mailbox="worker@example.com",
                expected_sender="worker@example.com",
                folder_path="Inbox",
                wait_seconds=-1,
                poll_seconds=10,
                class_identifiers=["ECO"],
                table_identifiers=["History"],
                crf_class_identifiers=["CRF"],
                crf_table_identifiers=["History"],
            )

    def test_bridge_request_validation_normalizes_fields(self) -> None:
        request = subject.validate_bridge_request(
            {
                "schemaVersion": "1.0",
                "eventType": "agile.lookup.request",
                "jobId": " job-1 ",
                "items": [
                    {
                        "recordType": "eco",
                        "recordId": "row-2",
                        "trackingNumber": " CA123 ",
                    }
                ],
            }
        )

        self.assertEqual(request["jobId"], "job-1")
        self.assertEqual(request["items"][0]["recordType"], "ECO")
        self.assertEqual(request["items"][0]["trackingNumber"], "CA123")

    def test_bridge_deduplicates_agile_lookups_and_preserves_rows(self) -> None:
        fake_client = FakeAgileClient(
            {
                "History": [
                    make_row(
                        nextstatus="45597SUBMITTEDSubmitted",
                        action="65CHANGE_STATUSChange Status",
                        localclienttime="2026-07-27T13:02:02.000Z",
                    )
                ]
            }
        )
        request = {
            "schemaVersion": "1.0",
            "eventType": "agile.lookup.request",
            "jobId": "job-2",
            "items": [
                {
                    "recordType": "ECO",
                    "recordId": "row-2",
                    "trackingNumber": "CA123",
                    "systemNumber": "SYS-1",
                },
                {
                    "recordType": "ECO",
                    "recordId": "row-3",
                    "trackingNumber": "ca123",
                    "systemNumber": "SYS-2",
                },
                {
                    "recordType": "ECO",
                    "recordId": "row-4",
                    "trackingNumber": "N/A",
                    "systemNumber": "SYS-3",
                },
                {
                    "recordType": "ECO",
                    "recordId": "row-5",
                    "trackingNumber": "",
                },
            ],
        }

        result = subject.build_bridge_result(
            request,
            class_identifiers=["ECO"],
            table_identifiers=["History"],
            crf_class_identifiers=["CRF"],
            crf_table_identifiers=["History"],
            client_factory=lambda: fake_client,
        )

        self.assertEqual(result["eventType"], "agile.lookup.result")
        self.assertEqual(len(fake_client.calls), 1)
        self.assertEqual(result["items"][0]["submittedDate"], "2026-07-27")
        self.assertEqual(result["items"][1]["submittedDate"], "2026-07-27")
        self.assertEqual(result["items"][2]["lookupStatus"], "not-applicable")
        self.assertEqual(result["items"][3]["lookupStatus"], "blank")

    def test_bridge_lookup_failure_does_not_claim_success(self) -> None:
        request = {
            "schemaVersion": "1.0",
            "eventType": "agile.lookup.request",
            "jobId": "job-3",
            "items": [
                {
                    "recordType": "ECO",
                    "recordId": "row-2",
                    "trackingNumber": "MISSING",
                }
            ],
        }

        result = subject.build_bridge_result(
            request,
            class_identifiers=["ECO"],
            table_identifiers=["History"],
            crf_class_identifiers=["CRF"],
            crf_table_identifiers=["History"],
            client_factory=lambda: FakeAgileClient({}),
        )

        self.assertFalse(result["items"][0]["lookupSucceeded"])
        self.assertEqual(result["items"][0]["lookupStatus"], "failed")
        self.assertTrue(result["items"][0]["lookupError"])

    def test_crf_bridge_returns_corrected_dates_with_the_existing_contract(self) -> None:
        fake_client = FakeAgileClient(
            {
                "Workflow": [
                    make_row(workflowstatus="Pending", localclienttime="2026-06-16T13:01:10Z"),
                    make_row(workflowstatus="CCB", localclienttime="2026-06-17T13:28:17Z"),
                ],
            }
        )
        result = subject.build_bridge_result(
            {
                "schemaVersion": "1.0",
                "eventType": "agile.lookup.request",
                "jobId": "crf-job",
                "trackerType": "CRF",
                "items": [
                    {"recordType": "CRF", "recordId": "crf-2", "trackingNumber": "1392045"}
                ],
            },
            class_identifiers=["ECO"],
            table_identifiers=["History"],
            crf_class_identifiers=["CRF"],
            crf_table_identifiers=["Workflow"],
            client_factory=lambda: fake_client,
        )
        self.assertEqual(fake_client.calls, [("CRF", "Workflow")])
        self.assertEqual(result["schemaVersion"], "1.0")
        self.assertEqual(result["trackerType"], "CRF")
        item = result["items"][0]
        self.assertEqual(item["lookupStatus"], "completed")
        self.assertEqual(item["submittedDate"], "2026-06-16")
        self.assertEqual(item["releasedDate"], "2026-06-17")


class WorkbookRefreshTests(unittest.TestCase):
    def test_refresh_corrects_pending_rows_and_skips_released_rows(self) -> None:
        fake_client = FakeAgileClient(
            {
                "History": [
                    make_row(
                        action="Change Status", nextstatus="Submitted",
                        localclienttime="2026-06-16T13:01:10Z",
                    ),
                    make_row(
                        action="Change Status", nextstatus="Released",
                        localclienttime="2026-06-17T13:28:17Z",
                    ),
                ],
            }
        )
        workbook = Workbook()
        try:
            sheet = workbook.active
            sheet.append(["System Number", "Spec Award Date", "ECO Number"])
            sheet.append(["SYS-1", date(2026, 6, 15), "CA123"])
            sheet.append(
                ["SYS-2", date(2026, 6, 15), "CA456", date(2026, 6, 17), 2, 2,
                 date(2026, 6, 18), 3, 3, "Existing remark"]
            )

            with BytesIO() as saved:
                with (
                    patch.object(subject.Path, "exists", return_value=True),
                    patch.object(subject, "load_workbook", return_value=workbook),
                    patch.object(subject, "wait_for_workbook_ready"),
                    patch.object(subject, "save_workbook_with_retry", side_effect=lambda book, *_: book.save(saved)),
                    patch.object(subject, "load_reminder_state", return_value={}),
                    patch.object(subject, "create_agile_client_from_file", return_value=fake_client),
                    patch.object(subject, "log_event"),
                    patch.object(subject, "send_reminder_email") as send_reminder,
                ):
                    updated = subject.update_workbook_dates(
                        workbook_file="Tracker.xlsx", worksheet_name=None, spec_award_column="B",
                        eco_column="C", submitted_column="D", submitted_delta_column="E",
                        submitted_delta_excl_weekend_column="F", released_column="G",
                        released_delta_column="H", released_delta_excl_weekend_column="I",
                        start_row=2, class_identifiers=["ECO"], table_identifiers=["History"],
                        reminder_to="", reminder_cc="", reminder_bcc="", preview_reminder=False,
                    )
                    send_reminder.assert_not_called()

                result = load_workbook(saved)
            try:
                self.assertEqual(updated, 1)
                self.assertEqual(fake_client.calls, [("ECO", "History")])
                sheet = result.active
                self.assertEqual(sheet["D2"].value.date(), date(2026, 6, 16))
                self.assertEqual(sheet["G2"].value.date(), date(2026, 6, 17))
                self.assertEqual([sheet[f"{col}2"].value for col in "EFHI"], [1, 1, 2, 2])
                self.assertEqual(sheet["D3"].value.date(), date(2026, 6, 17))
                self.assertEqual(sheet["G3"].value.date(), date(2026, 6, 18))
                self.assertEqual([sheet[f"{col}3"].value for col in "EFHIJ"], [2, 2, 3, 3, "Existing remark"])
            finally:
                result.close()
        finally:
            workbook.close()


class ConditionalFormattingTests(unittest.TestCase):
    def test_empty_data_range_is_ignored(self) -> None:
        workbook = Workbook()
        worksheet = workbook.active

        subject.refresh_delta_conditional_formatting(
            worksheet=worksheet,
            start_row=2,
            end_row=1,
            submitted_column="D",
            released_column="G",
            submitted_delta_column="E",
            released_delta_column="H",
            delta_columns=["E", "F", "H", "I"],
        )

        self.assertEqual(len(worksheet.conditional_formatting), 0)
        workbook.close()

    def test_tracker_threshold_formulas_are_preserved(self) -> None:
        workbook = Workbook()
        worksheet = workbook.active

        subject.refresh_delta_conditional_formatting(
            worksheet=worksheet,
            start_row=2,
            end_row=10,
            submitted_column="D",
            released_column="G",
            submitted_delta_column="E",
            released_delta_column="H",
            delta_columns=["E", "F", "H", "I"],
        )

        formulas = [
            rule.formula[0]
            for rules in worksheet.conditional_formatting._cf_rules.values()
            for rule in rules
        ]
        self.assertEqual(
            formulas,
            [
                'AND(ISNUMBER($E2),$E2>=2,$D2="")',
                'AND(ISNUMBER($H2),$D2<>"",$G2="",TODAY()-$D2>=3)',
            ],
        )
        workbook.close()


if __name__ == "__main__":
    unittest.main()
