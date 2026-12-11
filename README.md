# ECO Tracker Scripts

## Power Automate migration

See [POWER_AUTOMATE_MIGRATION.md](POWER_AUTOMATE_MIGRATION.md) for the phased
migration plan, the first CRF HTTP flow, retry/deduplication rules, and the JSON
request schemas in `power_automate/`.

This folder contains two main scripts:

- `excel_to_sharepoint.py`
  - Appends rows from a local Excel file into an existing Excel table in a target workbook
  - Can write either to a locally synced OneDrive/SharePoint workbook or through Microsoft Graph
- `agile_eco_dates.py`
  - Looks up ECO workflow dates from Agile WSDL
  - Updates the workbook with Submitted Date, Released Date, delta columns, conditional highlighting, and reminder emails

Recommended if you do not have Entra app registration access:

- Sync the SharePoint workbook locally with OneDrive
- Point the scripts at that local synced file
- Let OneDrive upload the saved changes back to SharePoint

## Install

```powershell
pip install -r requirements.txt
```

## excel_to_sharepoint.py

### Required values

You can pass these as command-line arguments or environment variables.

- `TARGET_WORKBOOK_FILE` or `WORKBOOK_URL` or `WORKBOOK_PATH`
- `TABLE_NAME` like `Table1`
- `EXCEL_FILE`

Optional:

- `TENANT_ID`
- `CLIENT_ID`
- `SHAREPOINT_HOSTNAME` like `contoso.sharepoint.com`
- `SHAREPOINT_SITE_PATH` like `/sites/ECO-Tracker`
- `EXCEL_SHEET`
- `BATCH_SIZE`
- `TOKEN_CACHE_FILE`
- `DRY_RUN=true`

### Run

Using a synced local workbook is easiest if you do not have admin/app-registration access:

```powershell
python .\excel_to_sharepoint.py `
  --target-workbook-file "C:\Users\kmageshkumar\OneDrive - Ichor Systems\AMAT SGP ECO Tracker.xlsx" `
  --table-name "Table1" `
  --excel-file "C:\Users\kmageshkumar\Downloads\AMAT SGP ECO Tracker.xlsx"
```

Using the workbook URL is useful if Graph access is available:

```powershell
python .\excel_to_sharepoint.py `
  --workbook-url "https://contoso.sharepoint.com/:x:/r/personal/user_contoso_com/_layouts/15/Doc.aspx?..." `
  --table-name "Table1" `
  --excel-file ".\data.xlsx"
```

You can also use the SharePoint path if you know it:

```powershell
python .\excel_to_sharepoint.py --workbook-path "Shared Documents/Tracker.xlsx" --table-name "Table1" --excel-file ".\data.xlsx"
```

If your Excel headers do not match the target workbook table columns, add mappings:

```powershell
python .\excel_to_sharepoint.py `
  --workbook-path "Shared Documents/Tracker.xlsx" `
  --table-name "Table1" `
  --excel-file ".\data.xlsx" `
  --map "LocalHeader1=SharePointColumn1" `
  --map "LocalHeader2=SharePointColumn2"
```

### Important note

If you use `TARGET_WORKBOOK_FILE`, the script edits the local synced file directly and does not use Microsoft Graph.

If you use `WORKBOOK_URL` or `WORKBOOK_PATH`, the script uses Microsoft Graph Excel APIs and the first run will prompt you to sign in with device code flow.

### Conflict retry queue

For the Spec Award intake flow, `excel_to_sharepoint.py` can now be used in queue mode:

- the source staging workbook acts as the pending queue
- if the target workbook is busy, a background retry worker is launched
- the worker retries every 15 minutes until the write succeeds
- only the processed rows are removed from the staging workbook after a successful sync
- rows that arrive while a retry is waiting remain in the staging workbook and are included in a later successful sync

## agile_eco_dates.py

### Purpose

This script updates the tracker workbook in place by:

- reading ECO numbers from column `C`
- writing Submitted Date to column `D`
- writing Released Date to column `G`
- calculating delta columns
- applying overdue highlighting
- sending reminder emails for overdue rows

### SharePoint email-bridge mode

To avoid unreliable OneDrive synchronization, the script can process JSON job
attachments delivered through Outlook while Power Automate reads and writes the
SharePoint workbooks with Excel Online. See
[`POWER_AUTOMATE_AGILE_EMAIL_BRIDGE.md`](POWER_AUTOMATE_AGILE_EMAIL_BRIDGE.md)
for the Office Scripts, flow configuration, Task Scheduler cutover, testing, and
rollback instructions.

Email-bridge mode starts Classic Outlook Send/Receive and waits up to five
minutes for a job email by default, so Classic Outlook does not have to be
opened manually before the scheduled run. An interactive, logged-on Windows
session and a configured Classic Outlook profile are still required.

For efficient repeat runs, rows that already contain a valid Released Date are
left unchanged and are not looked up in Agile. Blank and not-applicable ECO
values are also ignored; matching is case-insensitive and accepts punctuation
variants such as `NA`, `N/A`, `N.A.`, and `Not Applicable`.
For these explicit not-applicable values, the four delta cells are cleared to
empty cells while other row data, including Remarks, is preserved.

Date lookup uses Agile History first. If History supplies only one workflow
date, the script continues through its fallback tables and can read the
authoritative `Date Released` value from Cover Page.

Default workbook columns:

- `A`: System Number
- `B`: Spec Award Date
- `C`: ECO Number
- `D`: Submitted Date
- `E`: Delta (Spec to Submitted)
- `F`: Delta (excl weekend)
- `G`: Released Date
- `H`: Delta (Spec to Released)
- `I`: Delta (excl weekend)2

### Required setup

Create a `script_credentials.json` file in the root `Scripts` folder with:

```json
{
  "AGILE_USER": "your-agile-username",
  "AGILE_PASS": "your-agile-password"
}
```

The script reads Agile credentials from that shared JSON file instead of environment variables.

Optional environment variables:

- `TARGET_WORKBOOK_FILE`
- `TARGET_WORKSHEET`
- `ECO_REMINDER_TO`
- `ECO_REMINDER_CC`
- `ECO_REMINDER_BCC`

### Run

Update the workbook and send reminders if overdue rows are found:

```powershell
python .\agile_eco_dates.py `
  --workbook-file "C:\Users\kmageshkumar\OneDrive - Ichor Systems\AMAT SGP ECO Tracker.xlsx" `
  --reminder-to "your.email@ichorsystems.com"
```

Check a single ECO only:

```powershell
python .\agile_eco_dates.py DSM25859
```

### Reminder rules

The script flags and follows up on these conditions:

- no ECO number and Spec Award Date is 2 or more days old
- ECO exists but is still not submitted 2 or more days after Spec Award Date
- Submitted Date exists but Released Date is still blank 3 or more days later

### Testing modes

Run a setup-only self-test without modifying the workbook or sending email:

```powershell
python .\agile_eco_dates.py `
  --workbook-file "C:\Users\kmageshkumar\OneDrive - Ichor Systems\AMAT SGP ECO Tracker.xlsx" `
  --self-test
```

This checks items such as:

- `AGILE_USER`
- `AGILE_PASS`
- `script_credentials.json`
- Outlook COM availability
- workbook file existence
- worksheet availability
- reminder recipient configuration

Run the offline regression tests without changing a workbook or contacting
Agile:

```powershell
python -m unittest discover -s tests -v
```

Preview the reminder email as an Outlook draft instead of sending it:

```powershell
python .\agile_eco_dates.py `
  --workbook-file "C:\Users\kmageshkumar\OneDrive - Ichor Systems\AMAT SGP ECO Tracker.xlsx" `
  --preview-reminder `
  --reminder-to "your.email@ichorsystems.com"
```

Notes:

- `--preview-reminder` still updates the workbook
- the email opens as a draft window using Outlook instead of sending immediately
- preview mode does not mark the reminder as sent in `.eco_reminder_state.json`

## Standalone full ECO refresh

`full_eco_refresh.py` checks every row with a valid ECO number, including released rows. The scheduled refresh continues to skip previously released rows.

```powershell
py .\full_eco_refresh.py preview `
  --workbook '..\..\AMAT SGP ECO Tracker.xlsx' `
  --report '.\eco-refresh-preview.xlsx' `
  --checkpoint '.\eco-refresh.sqlite3'
```

Preview captures the tracker values at the start of the run. It uses the sheet containing `Table1` by default, or a sheet selected with `--sheet`. Rerun the same command to resume. The checkpoint reuses completed results for every occurrence of each ECO. `--retry-failed` reattempts failed lookups. Use new report and checkpoint names for a fresh tracker snapshot.

Keep the generated report and checkpoint together. The **Comparison** sheet shows existing and proposed dates, calendar-day and weekday deltas, and rows that need review. Distinct transition timestamps for the same milestone are flagged as ambiguous. Failed and ambiguous ECOs have no proposed writes. For a partial result, the available date can be used after the existing dates are checked for chronology. Missing dates and their deltas are retained.

For an approved apply, close the tracker and read the original preview without saving changes to it. Use the same three paths with `apply` in place of `preview`. Apply checks that the preview is unchanged and that each proposed row still matches its saved System Number, ECO Number, spec award date, milestone dates, and delta values. If any proposed row has changed, create a fresh preview. Apply makes a timestamped backup before atomically replacing the workbook with only the planned cells updated.

## CRF support in `agile_eco_dates.py`

The same script can now also update the CRF tracker workbook without changing the ECO path.

CRF defaults:

- workbook file: `CRF_TARGET_WORKBOOK_FILE`
- worksheet: `CRF_TARGET_WORKSHEET`
- number column: `A`
- received date column: `B`
- submitted date column: `C`
- released date column: `F`

Example:

```powershell
python .\agile_eco_dates.py `
  --crf-workbook-file "C:\Users\kmageshkumar\OneDrive - Ichor Systems\AMAT SGP CRF Tracker.xlsx" `
  --crf-worksheet "AMAT SGP CRF Tracker" `
  --crf-reminder-to "your.email@ichorsystems.com"
```

## crf_tracker.py

### Purpose

This script uses the same offline queue pattern as the ECO tracker:

- writes CRF rows into a staging workbook in `Downloads`
- waits until the OneDrive workbook is stable and unlocked
- appends all queued CRF rows to the synced workbook at once
- removes only the processed rows from the staging queue after success
- skips duplicate CRF numbers already present in the target workbook

### Run

```powershell
python .\crf_tracker.py `
  --staging-workbook-file "C:\Users\kmageshkumar\Downloads\AMAT SGP CRF Tracker.xlsx" `
  --staging-sheet-name "Sheet1" `
  --target-workbook-file "C:\Users\kmageshkumar\OneDrive - Ichor Systems\AMAT SGP CRF Tracker.xlsx" `
  --target-sheet-name "AMAT SGP CRF Tracker" `
  --crf-number "123456" `
  --received-time "2026-07-02 08:30:00"
```
