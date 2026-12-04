import {
  SAMPLE,
  analyzeCell,
  buildTable,
  escapeHtml,
  minLenFromOver,
  modeLabel,
  parseCsv,
  prefixLongCodes,
  processWorkbookCells,
  rowsToCsv,
  rowsToHtml,
  rowsToMatrix,
  rowsToTsv,
  splitHeaders,
  summarize,
} from "./logic.js";
import { centerWorkbookBytes, isZip, patchOriginalXlsx } from "./zipCenter.js";

const inputText = document.querySelector("#inputText");
const overDigits = document.querySelector("#overDigits");
const layout = document.querySelector("#layout");
const recordSize = document.querySelector("#recordSize");
const headers = document.querySelector("#headers");
const summary = document.querySelector("#summary");
const warnings = document.querySelector("#warnings");
const preview = document.querySelector("#preview");
const plainOut = document.querySelector("#plainOut");
const status = document.querySelector("#status");
const copyTable = document.querySelector("#copyTable");
const downloadXlsx = document.querySelector("#downloadXlsx");
const downloadCsv = document.querySelector("#downloadCsv");
const fileReport = document.querySelector("#fileReport");
const downloadFixed = document.querySelector("#downloadFixed");
const dropzone = document.querySelector("#dropzone");
const fileInput = document.querySelector("#fileInput");

const XLSX = globalThis.XLSX;
let fixedFile = null;

function options() {
  const size = Number(recordSize.value);
  return {
    minLen: minLenFromOver(overDigits.value),
    recordSize: Number.isFinite(size) ? Math.min(30, Math.max(2, Math.round(size))) : 6,
    layout: layout.value,
  };
}

function currentView() {
  const opt = options();
  const built = buildTable(inputText.value, opt);
  const headerCells = splitHeaders(headers.value);
  let rows = built.rows;
  let usedHeaders = false;
  const extraWarnings = [];
  if (headerCells.length && rows.length) {
    if (headerCells.length === rows[0].length) {
      rows = [headerCells, ...rows];
      usedHeaders = true;
    } else {
      extraWarnings.push(`表头有 ${headerCells.length} 列，数据有 ${rows[0].length} 列，这次没有加表头。`);
    }
  }
  return {
    ...built,
    rows,
    usedHeaders,
    warnings: [...built.warnings, ...extraWarnings],
    minLen: opt.minLen,
    recordSize: opt.recordSize,
  };
}

function render() {
  const view = currentView();
  const counts = summarize(view.rows, view.minLen, view.usedHeaders);
  const ready = view.rows.length > 0;
  copyTable.disabled = !ready;
  downloadXlsx.disabled = !ready;
  downloadCsv.disabled = !ready;
  summary.textContent = ready
    ? `${modeLabel(view.mode, view.recordSize, view.usedHeaders ? view.rows.length - 1 : view.rows.length)}，${counts.longCount} 个长编号会按文本处理`
    : "还没有数据";
  warnings.hidden = view.warnings.length === 0 && counts.damaged.length === 0;
  const damagedText = counts.damaged.slice(0, 6).map((item) => item.value).join("、");
  warnings.innerHTML = [
    ...view.warnings,
    counts.damaged.length
      ? `有 ${counts.damaged.length} 处已经是科学计数法${damagedText ? `：${escapeHtml(damagedText)}` : ""}。`
      : "",
  ].filter(Boolean).map((item) => `<p>${item}</p>`).join("");
  plainOut.value = prefixLongCodes(inputText.value, view.minLen);
  renderTable(view);
}

function renderTable(view) {
  if (!view.rows.length) {
    preview.innerHTML = "";
    return;
  }
  const body = view.rows.map((row, rowIndex) => {
    const tag = view.usedHeaders && rowIndex === 0 ? "th" : "td";
    const cells = row.map((value) => {
      const cell = analyzeCell(value, view.minLen);
      const cls = cell.kind === "long" || cell.kind === "damaged" ? ` class="${cell.kind}"` : "";
      return `<${tag}${cls}>${escapeHtml(cell.text)}</${tag}>`;
    }).join("");
    return `<tr>${cells}</tr>`;
  }).join("");
  preview.innerHTML = body;
}

function sheetFromMatrix(matrix, rows) {
  const sheet = {};
  let maxRow = 0;
  let maxCol = 0;
  matrix.forEach((row, r) => {
    row.forEach((cell, c) => {
      if (cell.v === "") return;
      const addr = XLSX.utils.encode_cell({ r, c });
      sheet[addr] = { t: cell.t, v: cell.v };
      if (cell.z) sheet[addr].z = cell.z;
      maxRow = Math.max(maxRow, r);
      maxCol = Math.max(maxCol, c);
    });
  });
  sheet["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxRow, c: maxCol } });
  const width = rows[0] ? rows[0].length : 0;
  sheet["!cols"] = Array.from({ length: width }, (_, column) => {
    let size = 10;
    rows.forEach((row) => {
      size = Math.max(size, displayWidth(row[column] || ""));
    });
    return { wch: Math.min(48, size) };
  });
  return sheet;
}

function displayWidth(value) {
  let size = 0;
  for (const ch of String(value)) size += ch.codePointAt(0) > 255 ? 2 : 1;
  return size + 2;
}

function workbookFromRows(rows, minLen) {
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheetFromMatrix(rowsToMatrix(rows, minLen), rows), "文本");
  return book;
}

const XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

async function toCenteredXlsx(book) {
  const raw = XLSX.write(book, { bookType: "xlsx", type: "array" });
  return centerWorkbookBytes(raw);
}

function downloadBlob(data, filename, type) {
  const blob = new Blob([data], { type });
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = filename;
  link.click();
  URL.revokeObjectURL(link.href);
}

async function copyResult() {
  const view = currentView();
  if (!view.rows.length) return;
  const tsv = rowsToTsv(view.rows, view.minLen);
  const html = rowsToHtml(view.rows, view.minLen);
  try {
    if (navigator.clipboard?.write && window.ClipboardItem) {
      await navigator.clipboard.write([
        new ClipboardItem({
          "text/html": new Blob([html], { type: "text/html" }),
          "text/plain": new Blob([tsv], { type: "text/plain" }),
        }),
      ]);
    } else {
      await navigator.clipboard.writeText(tsv);
    }
    status.textContent = "已复制。选中 Excel 或 WPS 的一个单元格后粘贴。";
  } catch {
    plainOut.focus();
    plainOut.select();
    status.textContent = "浏览器没有允许自动复制。下面的原文已可以手动复制。";
  }
}

async function downloadSheet() {
  const view = currentView();
  if (!view.rows.length || !XLSX) return;
  const bytes = await toCenteredXlsx(workbookFromRows(view.rows, view.minLen));
  downloadBlob(bytes, "长编号文本.xlsx", XLSX_TYPE);
  status.textContent = "已下载。编号是文本，单元格已居中。";
}

function downloadComma() {
  const view = currentView();
  if (!view.rows.length) return;
  const csv = `\uFEFF${rowsToCsv(view.rows, view.minLen)}`;
  downloadBlob(csv, "长编号文本.csv", "text/csv;charset=utf-8");
  status.textContent = "已下载 csv。用 Excel 或 WPS 打开时，长编号会以文本公式显示。";
}

function sourceRows(text, kind) {
  if (kind === "csv") return parseCsv(text).map((row) => row.map((cell) => cell.trim()));
  return text
    .replace(/^\uFEFF/, "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .replace(/\n+$/, "")
    .split("\n")
    .map((line) => line.split("\t").map((cell) => cell.trim()))
    .filter((row) => row.some((cell) => cell !== ""));
}

function decodeText(buffer) {
  const bytes = new Uint8Array(buffer);
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return new TextDecoder("utf-8").decode(buffer);
  }
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(buffer);
  } catch {
    return new TextDecoder("gbk").decode(buffer);
  }
}

function reportFile(report, filename) {
  const lines = [
    `文件：${escapeHtml(filename)}`,
    `精确转为文本：${report.converted.length} 个`,
    `本来就是文本，已固定格式：${report.locked.length} 个`,
    `精度可能已经丢失：${report.damaged.length} 个`,
  ];
  const damaged = report.damaged.slice(0, 8).map((item) => {
    return `<li>${escapeHtml(item.sheet)}!${escapeHtml(item.addr)} 现在是 ${escapeHtml(item.value)}</li>`;
  }).join("");
  const more = report.damaged.length > 8 ? `<li>还有 ${report.damaged.length - 8} 个</li>` : "";
  fileReport.hidden = false;
  fileReport.innerHTML = `<p>${lines.join("<br>")}</p>${damaged ? `<ul>${damaged}${more}</ul>` : ""}`;
  downloadFixed.hidden = false;
}

async function handleFile(file) {
  if (!file || !XLSX) {
    fileReport.hidden = false;
    fileReport.textContent = "页面没有载入表格组件，请用本地打开的完整页面重试。";
    return;
  }
  status.textContent = "";
  const buffer = await file.arrayBuffer();
  const name = file.name.toLowerCase();
  const minLen = options().minLen;
  try {
    const base = file.name.replace(/\.(xlsx|xls|csv|txt|et|ett)$/i, "");
    if (name.endsWith(".csv") || name.endsWith(".txt")) {
      const text = decodeText(buffer);
      const tabular = name.endsWith(".csv") || text.includes("\t");
      const rows = tabular ? sourceRows(text, name.endsWith(".csv") ? "csv" : "tsv") : null;
      if (!rows) {
        const plain = prefixLongCodes(text, minLen);
        fixedFile = {
          name: `${base}-文本.txt`,
          bytes: new TextEncoder().encode(plain),
          type: "text/plain;charset=utf-8",
        };
        reportFile({ converted: [], locked: [], damaged: [] }, file.name);
        return;
      }
      const counts = summarize(rows, minLen);
      reportFile({
        converted: Array.from({ length: counts.longCount }, () => ({})),
        locked: [],
        damaged: counts.damaged.map((item) => ({
          sheet: "原表",
          addr: `第${item.row + 1}行`,
          value: item.value,
        })),
      }, file.name);
      if (name.endsWith(".csv")) {
        fixedFile = {
          name: `${base}-文本.csv`,
          bytes: new TextEncoder().encode(`\uFEFF${rowsToCsv(rows, minLen)}`),
          type: "text/csv;charset=utf-8",
        };
      } else {
        fixedFile = {
          name: `${base}-文本.txt`,
          bytes: new TextEncoder().encode(rowsToTsv(rows, minLen)),
          type: "text/plain;charset=utf-8",
        };
      }
      return;
    }
    const source = new Uint8Array(buffer);
    if (!isZip(source)) {
      fixedFile = null;
      downloadFixed.hidden = true;
      fileReport.hidden = false;
      fileReport.textContent = "这是旧版 xls，列宽、字体和颜色保不住。请在 WPS 或 Excel 里另存为 xlsx 后再拖进来。";
      return;
    }
    const patched = await patchOriginalXlsx(source, minLen);
    reportFile(patched.report, file.name);
    fixedFile = {
      name: `${base}-文本.xlsx`,
      bytes: patched.bytes,
      type: XLSX_TYPE,
    };
  } catch {
    fixedFile = null;
    downloadFixed.hidden = true;
    fileReport.hidden = false;
    fileReport.textContent = "这个文件没有读出来。请在 WPS 或 Excel 里另存为 xlsx 后再上传。";
  }
}

inputText.addEventListener("input", () => {
  status.textContent = "";
  render();
});
overDigits.addEventListener("input", render);
layout.addEventListener("change", render);
recordSize.addEventListener("input", render);
headers.addEventListener("input", render);
document.querySelector("#fillSample").addEventListener("click", () => {
  inputText.value = SAMPLE;
  render();
  status.textContent = "这是虚构编号，用来看效果。";
});
copyTable.addEventListener("click", copyResult);
downloadXlsx.addEventListener("click", downloadSheet);
downloadCsv.addEventListener("click", downloadComma);
fileInput.addEventListener("change", () => {
  const file = fileInput.files && fileInput.files[0];
  if (file) handleFile(file);
});
dropzone.addEventListener("dragover", (event) => {
  event.preventDefault();
});
dropzone.addEventListener("drop", (event) => {
  event.preventDefault();
  const file = event.dataTransfer?.files?.[0];
  if (file) handleFile(file);
});
downloadFixed.addEventListener("click", () => {
  if (!fixedFile) return;
  downloadBlob(fixedFile.bytes, fixedFile.name, fixedFile.type);
});

render();
