import fs from "fs";
import vm from "vm";
import {
  SAMPLE,
  analyzeCell,
  buildTable,
  classifySheetCell,
  minLenFromOver,
  prefixLongCodes,
  processWorkbookCells,
  rowsToCsv,
  rowsToMatrix,
  rowsToTsv,
  summarize,
} from "../logic.js";

const module = { exports: {} };
const sandbox = {
  module,
  exports: module.exports,
  console,
  setTimeout,
  clearTimeout,
};
vm.createContext(sandbox);
vm.runInContext(fs.readFileSync(new URL("../vendor/xlsx.full.min.js", import.meta.url), "utf8"), sandbox);
const XLSX = module.exports;

const minLen = minLenFromOver(10);
let failed = 0;

function assert(condition, message) {
  if (!condition) {
    failed += 1;
    console.error("FAIL", message);
  }
}

const prefixed = prefixLongCodes(SAMPLE, minLen);
assert(prefixed.includes("'990101200001010001"), "18-digit id gets an apostrophe");
assert(prefixed.includes("'99010120000101000X"), "id ending in X gets an apostrophe");
assert(!prefixed.includes("'428.5"), "decimal hours stay numeric");
assert(!prefixed.includes("'304.7"), "decimal 304.7 stays numeric");
assert(!prefixed.includes("'750"), "750 stays numeric");
assert(!/^'2$/m.test(prefixed) && !prefixed.includes("\n'2\n"), "single digit 2 stays numeric");
assert(prefixLongCodes(prefixed, minLen) === prefixed, "prefix is idempotent");
assert(!prefixLongCodes("编号990101200001010001完", minLen).includes("'"), "digits inside a sentence stay untouched");

const built = buildTable(SAMPLE, { minLen, recordSize: 6, layout: "auto" });
assert(built.mode === "records", "sample groups into records");
assert(built.rows.length === 3 && built.rows[0].length === 6, "3 records of 6 fields");
assert(built.rows[1][3] === "428.5", "decimal stays in its own cell");

const summary = summarize(built.rows, minLen);
assert(summary.longCount === 3, "three long ids");
assert(rowsToTsv(built.rows, minLen).includes("'990101200001010001"), "tsv carries the apostrophe");
assert(!rowsToTsv(built.rows, minLen).includes("'428.5"), "tsv leaves decimals alone");

const matrix = rowsToMatrix(built.rows, minLen);
assert(matrix[0][1].t === "s" && matrix[0][1].v === "990101200001010001", "xlsx id is exact text");
assert(matrix[0][3].t === "n" && matrix[0][3].v === 750, "750 stays a number");
assert(matrix[1][3].t === "n" && matrix[1][3].v === 428.5, "428.5 stays a number");
assert(matrix[2][1].v === "99010120000101000X", "X id is unchanged");

const csv = rowsToCsv(built.rows, minLen);
assert(csv.includes('"=""990101200001010001"""'), "csv uses a text formula");

const sheet = {};
matrix.forEach((row, r) => {
  row.forEach((cell, c) => {
    if (!cell.v && cell.v !== 0) return;
    const addr = XLSX.utils.encode_cell({ r, c });
    sheet[addr] = { t: cell.t, v: cell.v };
    if (cell.z) sheet[addr].z = cell.z;
  });
});
sheet["!ref"] = XLSX.utils.encode_range({
  s: { r: 0, c: 0 },
  e: { r: matrix.length - 1, c: matrix[0].length - 1 },
});
const book = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(book, sheet, "文本");
const written = XLSX.write(book, { type: "array", bookType: "xlsx" });
const readBack = XLSX.read(written, { type: "array" });
const idCell = readBack.Sheets["文本"].B1;
const hoursCell = readBack.Sheets["文本"].D2;
assert(idCell.t === "s" && idCell.v === "990101200001010001", "roundtrip keeps the full id");
assert(hoursCell.t === "n" && hoursCell.v === 428.5, "roundtrip keeps decimals");

const unsafe = Number("990101200001010001");
assert(!Number.isSafeInteger(Math.round(unsafe)), "18-digit number is not a safe integer");
const damagedBook = {
  SheetNames: ["名单"],
  Sheets: {
    名单: {
      A1: { t: "n", v: unsafe },
      A2: { t: "s", v: "990101200001010009" },
      A3: { t: "n", v: 428.5 },
      A4: { t: "n", v: 99010120000101 },
      "!ref": "A1:A4",
    },
  },
};
const report = processWorkbookCells(damagedBook, minLen);
assert(report.damaged.length === 1 && report.damaged[0].addr === "A1", "unsafe number is flagged");
assert(report.damaged[0].value !== "990101200001010001", "lost digits are not invented");
assert(report.locked.length === 1 && report.locked[0].value === "990101200001010009", "text id is locked");
assert(damagedBook.Sheets["名单"].A3.t === "n", "decimals in a file are left alone");
assert(report.converted.length === 1 && report.converted[0].value === "99010120000101", "15-digit-safe integers convert exactly");
assert(classifySheetCell({ t: "n", v: 2 }, minLen).action === "keep", "short integers stay numbers");
assert(analyzeCell("4.11321E+17", minLen).kind === "damaged", "scientific notation is damaged");

const tsv = buildTable("姓名\t990101200001010001\n李四\t12", {
  minLen,
  recordSize: 6,
  layout: "auto",
});
assert(tsv.mode === "tsv" && tsv.rows[0][1] === "990101200001010001", "tabbed paste stays in columns");

if (failed) {
  console.error(`${failed} failed`);
  process.exit(1);
}
console.log("ok");
