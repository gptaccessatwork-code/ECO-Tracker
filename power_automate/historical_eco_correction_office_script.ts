type ExcelValue = string | number | boolean;
type ExpectedValue = ExcelValue | null | { formula: string };
type Field = "spec" | "submitted" | "submitted_days" | "submitted_weekdays" |
  "released" | "released_days" | "released_weekdays";
type WriteField = Exclude<Field, "spec">;

const FIELD_HEADERS: Record<Field, string> = {
  spec: "Spec Award Date",
  submitted: "Submitted Date",
  submitted_days: "Delta (Spec to Submitted)",
  submitted_weekdays: "Delta (excl weekend)",
  released: "Released Date",
  released_days: "Delta (Spec to Released)",
  released_weekdays: "Delta (excl weekend)2"
};
const FIELDS = Object.keys(FIELD_HEADERS) as Field[];
const WRITE_FIELDS = FIELDS.filter((field): field is WriteField => field !== "spec");
const MAX_BATCH_ROWS = 200;
const MAX_DETAILS = 40;

interface Correction {
  eco: string;
  system: string;
  before: Record<Field, ExpectedValue>;
  changes: Partial<Record<WriteField, number>>;
}

interface CorrectionPlan {
  schemaVersion: number;
  planId: string;
  sheetName: string;
  tableName: string;
  dateSystem: number;
  batchRows: number;
  cellCount: number;
  records: Correction[];
}

interface WorkbookColumns {
  eco: number;
  system: number;
  fields: Record<Field, number>;
}

interface Reconciliation {
  status: string;
  planId: string;
  workbookName: string;
  mode: string;
  batchNumber: number;
  batchCount: number;
  plannedRows: number;
  plannedCells: number;
  matchedRows: number;
  verifiedAppliedRows: number;
  verifiedAppliedCells: number;
  verifiedBatchRows: number;
  verifiedBatchCells: number;
  writeRanges: number;
  issueCount: number;
  issues: string[];
  elapsedMilliseconds: number;
}

interface Inspection {
  rowPositions: number[];
  matchedRows: number;
  verifiedAppliedRows: number;
  verifiedAppliedCells: number;
  verifiedBatchRows: number;
  verifiedBatchCells: number;
  issueCount: number;
  issues: string[];
}

function main(
  workbook: ExcelScript.Workbook,
  payloadJson: string,
  expectedWorkbookName: string,
  mode: "Validate" | "Apply" = "Validate",
  batchNumber: number = 0
): Reconciliation {
  const started = Date.now();
  const plan = parsePlan(payloadJson);
  const totalBatches = Math.ceil(plan.records.length / plan.batchRows);
  const workbookName = workbook.getName();
  if (!expectedWorkbookName.trim() || normalized(workbookName) !== normalized(expectedWorkbookName)) {
    throw new Error("Workbook name differs from expectedWorkbookName. Check the selected file.");
  }
  if ((mode !== "Validate" && mode !== "Apply") || !Number.isInteger(batchNumber) ||
      batchNumber < (mode === "Apply" ? 1 : 0) || batchNumber > totalBatches) {
    throw new Error("Validate takes the number of completed batches. Apply takes the next batch number.");
  }
  const table = workbook.getTable(plan.tableName);
  if (!table || table.getWorksheet().getName() !== plan.sheetName) {
    throw new Error("The checkpoint worksheet or Table1 was not found in the selected workbook.");
  }
  const sheet = table.getWorksheet();
  const protection = sheet.getProtection();
  const columns = identifyColumns(table.getHeaderRowRange().getTexts()[0]);
  const body = table.getRangeBetweenHeaderAndTotal();
  const completed = mode === "Apply" ? batchNumber - 1 : batchNumber;
  const state = inspect(plan, body, table.getRowCount(), columns, completed);

  let status = state.issueCount ? "blocked" : "validated";
  let writeRanges = 0;
  let verification = state;
  if (!state.issueCount && completed < totalBatches &&
      protection.getProtected() && !protection.getIsPaused() &&
      (!protection.getCanPauseProtection() || protection.getIsPasswordProtected())) {
    recordIssue(state, "Sheet protection must allow a session pause before corrections can be applied.");
    status = "blocked";
  }

  if (mode === "Apply" && !state.issueCount) {
    let pausedHere = false;
    const writeIssues: string[] = [];
    try {
      if (protection.getProtected() && !protection.getIsPaused()) {
        protection.pauseProtection();
        pausedHere = true;
      }
      writeRanges = writeBatch(sheet, body, columns, plan, state.rowPositions, batchNumber);
    } catch (error) {
      writeIssues.push("The write did not complete cleanly. " + String(error));
    } finally {
      if (pausedHere) {
        try {
          protection.resumeProtection();
        } catch (error) {
          writeIssues.push("The worksheet protection session could not be resumed. " + String(error));
        }
      }
    }
    try {
      verification = inspect(plan, body, table.getRowCount(), columns, batchNumber);
    } catch (error) {
      writeIssues.push("Read-back verification failed. " + String(error));
    }
    for (const issue of writeIssues) recordIssue(verification, issue);
    status = verification.issueCount ? "reconciliation-needed" : "applied";
  }

  return {
    status, planId: plan.planId, workbookName, mode, batchNumber, batchCount: totalBatches,
    plannedRows: plan.records.length, plannedCells: plan.cellCount,
    matchedRows: verification.matchedRows, verifiedAppliedRows: verification.verifiedAppliedRows,
    verifiedAppliedCells: verification.verifiedAppliedCells,
    verifiedBatchRows: status === "blocked" && mode === "Apply" ? 0 : verification.verifiedBatchRows,
    verifiedBatchCells: status === "blocked" && mode === "Apply" ? 0 : verification.verifiedBatchCells,
    writeRanges, issueCount: verification.issueCount, issues: verification.issues,
    elapsedMilliseconds: Date.now() - started
  };
}

function normalized(value: ExcelValue): string {
  return String(value).trim().toUpperCase();
}

function keyFor(eco: ExcelValue, system: ExcelValue): string {
  return JSON.stringify([normalized(eco), normalized(system)]);
}

function isDateField(field: Field): boolean {
  return field === "submitted" || field === "released";
}

function isExpected(value: ExpectedValue): boolean {
  if (value === null || typeof value === "string" || typeof value === "boolean") return true;
  if (typeof value === "number") return Number.isFinite(value);
  return typeof value === "object" && Object.keys(value).length === 1 &&
    typeof value.formula === "string" && value.formula.startsWith("=");
}

function parsePlan(payloadJson: string): CorrectionPlan {
  if (!payloadJson || payloadJson.length > 2_000_000) {
    throw new Error("Provide the exported JSON within the two-million-character budget.");
  }
  const plan = JSON.parse(payloadJson) as CorrectionPlan;
  if (!plan || plan.schemaVersion !== 1 || !/^[a-f0-9]{64}$/.test(plan.planId) ||
      typeof plan.sheetName !== "string" || !plan.sheetName.trim() ||
      plan.tableName !== "Table1" || plan.dateSystem !== 1900 ||
      !Number.isInteger(plan.batchRows) || plan.batchRows < 1 || plan.batchRows > MAX_BATCH_ROWS ||
      !Array.isArray(plan.records)) {
    throw new Error("Invalid correction plan metadata.");
  }
  const keys = new Set<string>();
  let cellCount = 0;
  for (const record of plan.records) {
    if (!record || typeof record.eco !== "string" || !record.eco.trim() ||
        typeof record.system !== "string" || !record.system.trim() ||
        !record.before || !record.changes || Object.keys(record.before).length !== FIELDS.length ||
        !FIELDS.every(field => isExpected(record.before[field]))) {
      throw new Error("A correction record is missing an identifier or original value.");
    }
    const key = keyFor(record.eco, record.system);
    if (keys.has(key)) throw new Error("Duplicate ECO/System Number in the correction payload.");
    keys.add(key);
    const writes = Object.keys(record.changes) as WriteField[];
    if (!writes.length) throw new Error("A correction record has no approved writes.");
    for (const field of writes) {
      const value = record.changes[field];
      const before = record.before[field];
      if (!WRITE_FIELDS.includes(field) || !Number.isSafeInteger(value) ||
          (isDateField(field) && (value < 1 || value > 2958465)) ||
          (before !== null && typeof before === "object") || value === before) {
        throw new Error("Invalid approved write for " + record.eco + " / " + record.system + ".");
      }
      cellCount++;
    }
  }
  if (cellCount !== plan.cellCount) throw new Error("Correction payload cell count mismatch.");
  return plan;
}

function identifyColumns(headers: string[]): WorkbookColumns {
  function indexFor(name: string): number {
    const expected = normalized(name);
    const positions: number[] = [];
    headers.forEach((text, index) => {
      if (normalized(text) === expected) positions.push(index);
    });
    if (positions.length !== 1) throw new Error("Expected one tracker column named " + name + ".");
    return positions[0];
  }
  const fields = {} as Record<Field, number>;
  for (const field of FIELDS) fields[field] = indexFor(FIELD_HEADERS[field]);
  return { eco: indexFor("ECO Number"), system: indexFor("System Number"), fields };
}

function recordIssue(inspection: Inspection, issue: string) {
  inspection.issueCount++;
  if (inspection.issues.length < MAX_DETAILS) inspection.issues.push(issue);
}

function hasFormula(formula: string, value: ExcelValue): boolean {
  return typeof formula === "string" && formula.startsWith("=") && formula !== value;
}

function matchesCell(expected: ExpectedValue, value: ExcelValue, formula: string): boolean {
  const formulaPresent = hasFormula(formula, value);
  if (expected !== null && typeof expected === "object") {
    return formulaPresent && formula === expected.formula;
  }
  if (formulaPresent) return false;
  return expected === null ? value === "" : expected === value;
}

function hasDateFormat(format: string): boolean {
  const code = format.toLowerCase().replace(/"[^"]*"|\[[^\]]*\]|\\.|_.|\*./g, "").split(";")[0];
  return code.includes("d") && code.includes("y");
}

function inspect(
  plan: CorrectionPlan, body: ExcelScript.Range, rowCount: number,
  columns: WorkbookColumns, completedBatches: number
): Inspection {
  const values = rowCount ? body.getValues() : [];
  const formulas = rowCount ? body.getFormulas() : [];
  const formats = rowCount ? body.getNumberFormats() : [];
  const positions = new Map<string, number>();
  const duplicateKeys = new Set<string>();
  values.forEach((row, index) => {
    const key = keyFor(row[columns.eco], row[columns.system]);
    if (positions.has(key)) duplicateKeys.add(key);
    else positions.set(key, index);
  });
  const inspection: Inspection = {
    rowPositions: [], matchedRows: 0, verifiedAppliedRows: 0, verifiedAppliedCells: 0,
    verifiedBatchRows: 0, verifiedBatchCells: 0, issueCount: 0, issues: []
  };
  plan.records.forEach((record, index) => {
    const label = record.eco + " / " + record.system;
    const key = keyFor(record.eco, record.system);
    const position = positions.get(key);
    if (duplicateKeys.has(key) || position === undefined) {
      recordIssue(inspection, label + (duplicateKeys.has(key) ? " is duplicated." : " is missing."));
      return;
    }
    inspection.rowPositions[index] = position;
    inspection.matchedRows++;
    const row = values[position];
    const rowFormulas = formulas[position];
    if (hasFormula(rowFormulas[columns.eco], row[columns.eco]) ||
        hasFormula(rowFormulas[columns.system], row[columns.system])) {
      recordIssue(inspection, label + " has a formula in an identifier cell.");
      return;
    }

    const batch = Math.floor(index / plan.batchRows) + 1;
    const applied = batch <= completedBatches;
    const changed = WRITE_FIELDS.filter(field => record.changes[field] !== undefined);
    const mismatch = FIELDS.filter(field => {
      const col = columns.fields[field];
      const approved = field === "spec" ? undefined : record.changes[field];
      const expected = applied && approved !== undefined ? approved : record.before[field];
      return !matchesCell(expected, row[col], rowFormulas[col]) ||
        (approved !== undefined && isDateField(field) && !hasDateFormat(formats[position][col]));
    });
    if (mismatch.length) {
      const names = mismatch.map(field => FIELD_HEADERS[field]);
      recordIssue(inspection, label + " differs from the expected " +
        (applied ? "applied" : "preview") + " values or date formats: " + names.join(", ") + ".");
    } else if (applied) {
      inspection.verifiedAppliedRows++;
      inspection.verifiedAppliedCells += changed.length;
      if (batch === completedBatches) {
        inspection.verifiedBatchRows++;
        inspection.verifiedBatchCells += changed.length;
      }
    }
  });
  return inspection;
}

function writeBatch(
  sheet: ExcelScript.Worksheet, body: ExcelScript.Range, columns: WorkbookColumns,
  plan: CorrectionPlan, positions: number[], batchNumber: number
): number {
  const start = (batchNumber - 1) * plan.batchRows;
  const records = plan.records.slice(start, start + plan.batchRows);
  const top = body.getRowIndex();
  const left = body.getColumnIndex();
  let ranges = 0;
  for (const field of WRITE_FIELDS) {
    const writes: { row: number; value: number }[] = [];
    records.forEach((record, index) => {
      const value = record.changes[field];
      if (value !== undefined) writes.push({ row: positions[start + index], value });
    });
    writes.sort((first, second) => first.row - second.row);
    for (let offset = 0; offset < writes.length;) {
      const first = writes[offset];
      const matrix: number[][] = [[first.value]];
      offset++;
      while (offset < writes.length && writes[offset].row === first.row + matrix.length) {
        matrix.push([writes[offset].value]);
        offset++;
      }
      sheet.getRangeByIndexes(top + first.row, left + columns.fields[field], matrix.length, 1)
        .setValues(matrix);
      ranges++;
    }
  }
  return ranges;
}
