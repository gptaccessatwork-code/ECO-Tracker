const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { stripTypeScriptTypes } = require("node:module");
const vm = require("node:vm");

const source = fs.readFileSync(
  path.join(__dirname, "../power_automate/historical_eco_correction_office_script.ts"), "utf8"
);
const context = vm.createContext({});
vm.runInContext(stripTypeScriptTypes(source), context);
const main = context.main;
const fields = [
  "spec", "submitted", "submitted_days", "submitted_weekdays",
  "released", "released_days", "released_weekdays"
];
const headers = [
  "ECO Number", "System Number", "Spec Award Date", "Submitted Date", "Delta (Spec to Submitted)",
  "Delta (excl weekend)", "Released Date", "Delta (Spec to Released)", "Delta (excl weekend)2", "Remarks"
];
const usualPlan = {
  schemaVersion: 1, planId: "a".repeat(64), sheetName: "Sheet1", tableName: "Table1", dateSystem: 1900,
  batchRows: 1, cellCount: 4,
  records: [
    {
      eco: "CA123", system: "SYSTEM-1",
      before: {
        spec: 46188, submitted: 46190, submitted_days: 2, submitted_weekdays: { formula: "=E3" },
        released: 46191, released_days: 3, released_weekdays: 3
      },
      changes: { submitted: 46189, submitted_days: 1 }
    },
    {
      eco: "CA123", system: "SYSTEM-2",
      before: {
        spec: "15 Jun 2026", submitted: 46190, submitted_days: 2, submitted_weekdays: 2,
        released: null, released_days: 3, released_weekdays: 3
      },
      changes: { released: 46191, released_days: 2 }
    }
  ]
};

function fixture() {
  return {
    headers,
    rows: [
      ["CA123", "SYSTEM-2", "15 Jun 2026", 46190, 2, 2, "", 3, 3, "Manual remark 2"],
      ["CA123", "SYSTEM-1", 46188, 46190, 2, 2, 46191, 3, 3, "Manual remark 1"],
      ["CA456", "OTHER", 46188, 46190, 2, 2, 46191, 3, 3, "Unrelated row"]
    ],
    formulas: [
      ["", "", "", "", "", "", "", "", "", ""],
      ["", "", "", "", "", "=E3", "", "", "", ""],
      ["", "", "", "", "", "", "", "", "", '="Unrelated row"']
    ],
    formats: Array.from({ length: 3 }, () =>
      ["General", "General", "dd mmm yyyy", "dd\\ mmm\\ yyyy", "0", "0", "dd mmm yyyy", "0", "0", "General"])
  };
}

function mockWorkbook(data) {
  const book = structuredClone(data);
  const writes = [];
  const ranges = [];
  const protection = {
    paused: false, pauses: 0, resumes: 0, canPause: true,
    getProtected() { return true; },
    getIsPaused() { return this.paused; },
    getIsPasswordProtected() { return false; },
    getCanPauseProtection() { return this.canPause; },
    pauseProtection() { this.paused = true; this.pauses++; },
    resumeProtection() { this.paused = false; this.resumes++; }
  };
  const body = {
    getValues: () => structuredClone(book.rows),
    getFormulas: () => book.formulas.map((row, i) => row.map((value, j) => value || book.rows[i][j])),
    getNumberFormats: () => structuredClone(book.formats),
    getColumnIndex: () => 2,
    getRowIndex: () => 3
  };
  const sheet = {
    getName: () => "Sheet1",
    getProtection: () => protection,
    getRangeByIndexes: (row, column, height, width) => ({
      setValues: matrix => {
        assert(protection.paused);
        assert.equal(width, 1);
        assert.equal(matrix.length, height);
        if (book.failAfter === writes.length) throw new Error("Injected write failure");
        ranges.push([row, column, height, width]);
        matrix.forEach(([value], offset) => {
          const index = row + offset - 3;
          const col = column - 2;
          assert(!book.formulas[index][col], "Tried to overwrite a formula");
          book.rows[index][col] = value;
          writes.push([index, col, value]);
        });
      }
    })
  };
  const table = {
    getWorksheet: () => sheet,
    getHeaderRowRange: () => ({ getTexts: () => [book.headers] }),
    getRangeBetweenHeaderAndTotal: () => body,
    getRowCount: () => book.rows.length
  };
  return {
    book, writes, ranges, protection,
    getName: () => "Tracker rehearsal.xlsx",
    getTable: name => name === "Table1" ? table : undefined
  };
}

function run(workbook, mode, batch, plan = usualPlan) {
  return main(workbook, JSON.stringify(plan), "Tracker rehearsal.xlsx", mode, batch);
}

{
  const workbook = mockWorkbook(fixture());
  assert.equal(run(workbook, "Validate", 0).status, "validated");
  assert.equal(workbook.writes.length, 0);
  assert.equal(run(workbook, "Apply", 2).status, "blocked", "Future batches cannot be applied first");
  assert.equal(workbook.writes.length, 0);
  const first = run(workbook, "Apply", 1);
  assert.equal(first.status, "applied");
  assert.equal(first.verifiedBatchCells, 2);
  assert.equal(run(workbook, "Apply", 1).status, "blocked", "An old batch cannot be replayed");
  const last = run(workbook, "Apply", 2);
  assert.equal(last.status, "applied");
  assert.equal(last.verifiedAppliedCells, 4);
  assert.equal(run(workbook, "Validate", 2).verifiedAppliedCells, 4);
  assert.deepEqual(workbook.writes, [[1, 3, 46189], [1, 4, 1], [0, 6, 46191], [0, 7, 2]]);
  assert.deepEqual(workbook.book.formats, fixture().formats);
  assert.deepEqual(workbook.book.formulas, fixture().formulas);
  assert.equal(workbook.book.rows[1][9], "Manual remark 1");
  assert.deepEqual(workbook.book.rows[2], fixture().rows[2]);
  assert.equal(workbook.protection.pauses, 2);
  assert.equal(workbook.protection.resumes, 2);
}

for (const [failure, mutate] of [
  ["missing ECO/System pair", workbook => { workbook.book.rows[0][1] = "Changed System"; }],
  ["duplicate pair", workbook => { workbook.book.rows[2].splice(0, 2, ...workbook.book.rows[0].slice(0, 2)); }],
  ["changed later batch spec date", workbook => { workbook.book.rows[0][2] = "14 Jun 2026"; }],
  ["changed later batch release date", workbook => { workbook.book.rows[0][6] = 46189; }],
  ["changed delta", workbook => { workbook.book.rows[0][7] = 99; }],
  ["formula substituted for an equal date", workbook => { workbook.book.formulas[1][3] = "=46190"; }],
  ["formula removed", workbook => { workbook.book.formulas[1][5] = ""; }],
  ["incompatible date format", workbook => { workbook.book.formats[0][6] = "General"; }],
  ["unavailable protection pause", workbook => { workbook.protection.canPause = false; }]
]) {
  const workbook = mockWorkbook(fixture());
  mutate(workbook);
  assert.equal(run(workbook, "Apply", 1).status, "blocked", failure);
  assert.equal(workbook.writes.length, 0, failure);
}

{
  const workbook = mockWorkbook(fixture());
  workbook.book.failAfter = 1;
  const result = run(workbook, "Apply", 1);
  assert.equal(result.status, "reconciliation-needed");
  assert.equal(result.verifiedBatchCells, 0);
  assert.equal(workbook.protection.resumes, 1);
  assert.equal(run(workbook, "Apply", 1).status, "blocked");
  assert.equal(workbook.writes.length, 1);
}

{
  const workbook = mockWorkbook(fixture());
  const invalid = structuredClone(usualPlan);
  invalid.records[0].changes.remarks = 7;
  assert.throws(() => run(workbook, "Apply", 1, invalid), /Invalid approved write/);
  const duplicate = structuredClone(usualPlan);
  duplicate.records[1].system = duplicate.records[0].system;
  assert.throws(() => run(workbook, "Apply", 1, duplicate), /Duplicate ECO\/System/);
  assert.throws(() => main(workbook, JSON.stringify(usualPlan), "Production.xlsx", "Apply", 1), /name differs/);
  assert.equal(workbook.writes.length, 0);
}

console.log("Office Script offline cases passed.");

// Optional full-scale replay using a read-only Excel snapshot on stdin.
if (process.argv[2]) {
  const plan = JSON.parse(fs.readFileSync(process.argv[2], "utf8"));
  const workbook = mockWorkbook(JSON.parse(fs.readFileSync(process.argv[3] || 0, "utf8").replace(/^\uFEFF/, "")));
  const before = structuredClone(workbook.book);
  const initial = run(workbook, "Validate", 0, plan);
  assert.equal(initial.status, "validated", JSON.stringify(initial.issues));
  let maxRanges = 0;
  for (let batch = 1; batch <= initial.batchCount; batch++) {
    const result = run(workbook, "Apply", batch, plan);
    assert.equal(result.status, "applied", JSON.stringify(result.issues));
    maxRanges = Math.max(result.writeRanges, maxRanges);
  }
  const final = run(workbook, "Validate", initial.batchCount, plan);
  assert.equal(final.status, "validated");
  assert.equal(final.verifiedAppliedRows, plan.records.length);
  assert.equal(final.verifiedAppliedCells, plan.cellCount);
  const expected = new Map();
  const canonical = value => String(value).trim().toUpperCase();
  for (const record of plan.records) {
    const row = before.rows.findIndex(values => canonical(values[0]) === record.system &&
      canonical(values[2]) === record.eco);
    assert(row >= 0);
    for (const [field, value] of Object.entries(record.changes)) {
      const columns = [1, 3, 4, 5, 6, 7, 8];
      expected.set(row + ":" + columns[fields.indexOf(field)], value);
    }
  }
  assert.equal(workbook.writes.length, expected.size);
  for (const [row, col, value] of workbook.writes) assert.equal(value, expected.get(row + ":" + col));
  before.rows.forEach((row, i) => row.forEach((value, j) => {
    assert.equal(workbook.book.rows[i][j], expected.get(i + ":" + j) ?? value);
  }));
  assert.deepEqual(workbook.book.formulas, before.formulas);
  assert.deepEqual(workbook.book.formats, before.formats);
  console.log({ matchedRows: final.matchedRows, verifiedCells: final.verifiedAppliedCells, batches: final.batchCount,
    maxWriteRangesPerBatch: maxRanges });
}
