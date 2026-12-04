import fs from "fs";
import vm from "vm";
import {
  SAMPLE,
  analyzeCell,
  buildTable,
  classifySheetCell,
  minLenFromOver,
  prefixLongCodes,
  parseCsv,
  processWorkbookCells,
  rowsToCsv,
  rowsToHtml,
  rowsToMatrix,
  rowsToTsv,
  summarize,
} from "../logic.js";
import { centerWorkbookBytes, patchOriginalXlsx, unzip, zipStore } from "../zipCenter.js";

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
assert(rowsToHtml([["姓名", "990101200001010001"]], minLen).includes("text-align:center"), "copied table is centered");

const originalCsv = parseCsv("姓名,身份证号,时长\n张三,990101200001010001,428.5").map((row) => row.map((cell) => cell.trim()));
const keptCsv = rowsToCsv(originalCsv, minLen);
assert(keptCsv.startsWith("姓名,身份证号,时长"), "csv keeps the header row");
assert(keptCsv.includes('"=""990101200001010001"""'), "csv keeps the id column as text");
assert(keptCsv.includes(",428.5"), "csv keeps the hours column");

const originalBook = XLSX.utils.book_new();
const originalSheet = {
  A1: { t: "s", v: "姓名" },
  B1: { t: "s", v: "身份证号" },
  A2: { t: "s", v: "张三" },
  B2: { t: "s", v: "990101200001010001" },
  C2: { t: "n", v: 428.5 },
  "!ref": "A1:C2",
  "!cols": [{ wch: 10 }, { wch: 22 }, { wch: 8 }],
};
XLSX.utils.book_append_sheet(originalBook, originalSheet, "志愿名单");
processWorkbookCells(originalBook, minLen);
const centered = await centerWorkbookBytes(XLSX.write(originalBook, { type: "array", bookType: "xlsx" }));
const restored = XLSX.read(centered, { type: "array" });
const restoredSheet = restored.Sheets["志愿名单"];
assert(restored.SheetNames[0] === "志愿名单", "uploaded workbook keeps its sheet name");
assert(restoredSheet.A1.v === "姓名" && restoredSheet.B1.v === "身份证号", "uploaded workbook keeps its header");
assert(restoredSheet.B2.t === "s" && restoredSheet.B2.v === "990101200001010001", "uploaded id stays exact text");
assert(restoredSheet.C2.v === 428.5, "uploaded decimals stay in place");
const packed = await unzip(centered);
const styles = new TextDecoder().decode(packed.get("xl/styles.xml"));
const sheetXml = new TextDecoder().decode(packed.get("xl/worksheets/sheet1.xml"));
assert(styles.includes('horizontal="center"') && styles.includes('vertical="center"'), "xlsx cells are centered");
assert(sheetXml.includes('width="10') && sheetXml.includes('width="22'), "generated column widths stay");

const originalStyles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><color theme="1"/><name val="宋体"/></font><font><sz val="11"/><color rgb="FFFF0000"/><name val="宋体"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFCCEEFF"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs></styleSheet>`;
const originalSheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:C2"/><cols><col min="1" max="1" width="18.5" customWidth="1"/><col min="2" max="2" width="26" customWidth="1"/><col min="3" max="3" width="8" customWidth="1"/></cols><sheetData><row r="1"><c r="A1" s="1" t="inlineStr"><is><t>姓名</t></is></c><c r="B1" s="1" t="inlineStr"><is><t>身份证号</t></is></c><c r="C1" s="1" t="inlineStr"><is><t>时长</t></is></c></row><row r="2"><c r="A2" s="1" t="inlineStr"><is><t>张三</t></is></c><c r="B2" s="1"><v>990101200001010001</v></c><c r="C2" s="1"><v>428.5</v></c></row></sheetData></worksheet>`;
const styledBook = await zipStore(new Map([
  ["[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>`],
  ["_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`],
  ["xl/workbook.xml", `<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="志愿名单" sheetId="1" r:id="rId1"/></sheets></workbook>`],
  ["xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`],
  ["xl/styles.xml", originalStyles],
  ["xl/worksheets/sheet1.xml", originalSheetXml],
]));
const preserved = await patchOriginalXlsx(styledBook, minLen);
const preservedFiles = await unzip(preserved.bytes);
const preservedSheet = new TextDecoder().decode(preservedFiles.get("xl/worksheets/sheet1.xml"));
const preservedStyles = new TextDecoder().decode(preservedFiles.get("xl/styles.xml"));
assert(preservedSheet.includes('width="18.5"') && preservedSheet.includes('width="26"') && preservedSheet.includes('width="8"'), "original column widths are untouched");
assert(preservedStyles.includes('rgb="FFFF0000"') && preservedStyles.includes('rgb="FFCCEEFF"') && preservedStyles.includes('name val="宋体"'), "font and fill colors stay");
assert(preservedStyles.includes('fontId="1"') && preservedStyles.includes('fillId="2"'), "cells keep their original style ids");
assert(preservedSheet.includes(">990101200001010001<") && preservedSheet.includes('t="inlineStr"'), "long id becomes text without changing digits");
assert(preservedSheet.includes("<v>428.5</v>"), "decimal cell stays numeric");
assert(preservedSheet.includes(">姓名<") && preservedSheet.includes(">身份证号<"), "header text stays");
assert(preserved.report.converted.length === 1, "one long id is converted");

if (failed) {
  console.error(`${failed} failed`);
  process.exit(1);
}
console.log("ok");
