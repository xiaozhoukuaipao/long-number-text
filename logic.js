/** Long digit sequences are locked as text before Excel or WPS can parse them. */

export const SAMPLE = [
  "张三",
  "990101200001010001",
  "2",
  "750",
  "2026年11月8日参加社区广场清洁",
  "已通过",
  "李四",
  "990101200001010002",
  "2",
  "428.5",
  "2026年11月7日参加社区广场清洁",
  "已通过",
  "王五",
  "99010120000101000X",
  "2",
  "304.7",
  "2026年11月6日参加社区广场清洁",
  "已通过",
].join("\n");

export function minLenFromOver(over) {
  const n = Number(over);
  if (!Number.isFinite(n)) return 11;
  const int = Math.round(n);
  if (int < 1) return 2;
  if (int > 40) return 41;
  return int + 1;
}

export function isScientific(value) {
  return /^[+-]?(?:\d+\.?\d*|\.\d+)[eE][+-]?\d+$/.test(String(value).trim());
}

export function shouldProtectToken(token, minLen) {
  if (/^\d+[Xx]$/.test(token)) return token.length >= minLen;
  if (/^\d+$/.test(token)) return token.length >= minLen;
  if (/^\d+\.\d+$/.test(token)) return token.split(".")[0].length >= minLen;
  return false;
}

export function analyzeCell(value, minLen) {
  let text = String(value ?? "").trim();
  if (text.startsWith("'")) {
    const rest = text.slice(1).trim();
    if (isScientific(rest) || shouldProtectToken(rest, minLen) || /^-?\d+(?:\.\d+)?$/.test(rest)) {
      text = rest;
    }
  }
  if (!text) return { text: "", kind: "empty" };
  if (isScientific(text)) return { text, kind: "damaged" };
  if (shouldProtectToken(text, minLen)) return { text, kind: "long" };
  return { text, kind: "plain" };
}

export function prefixLongCodes(text, minLen) {
  return String(text)
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .split("\n")
    .map((line) => {
      const matched = line.match(/^(\s*)(.*?)(\s*)$/);
      if (!matched) return line;
      const core = matched[2];
      if (core.startsWith("'")) return line;
      if (shouldProtectToken(core, minLen) || isScientific(core)) {
        return `${matched[1]}'${core}${matched[3]}`;
      }
      return line;
    })
    .join("\n");
}

function linesOf(text) {
  return String(text)
    .replace(/\n+$/, "")
    .split("\n")
    .map((line) => line.trim());
}

function tryChunk(lines, size) {
  if (size < 2 || !lines.length || lines.length % size !== 0) return null;
  const rows = [];
  for (let i = 0; i < lines.length; i += size) rows.push(lines.slice(i, i + size));
  return rows;
}

function hasLongLine(lines, minLen) {
  return lines.some((line) => {
    const kind = analyzeCell(line, minLen).kind;
    return kind === "long" || kind === "damaged";
  });
}

export function parseCsv(text) {
  const rows = [];
  let row = [];
  let cell = "";
  let quoted = false;
  const source = String(text).replace(/^\uFEFF/, "");
  for (let i = 0; i < source.length; i += 1) {
    const ch = source[i];
    if (quoted) {
      if (ch === '"') {
        if (source[i + 1] === '"') {
          cell += '"';
          i += 1;
        } else {
          quoted = false;
        }
      } else {
        cell += ch;
      }
      continue;
    }
    if (ch === '"') {
      quoted = true;
      continue;
    }
    if (ch === ",") {
      row.push(cell);
      cell = "";
      continue;
    }
    if (ch === "\n") {
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
      continue;
    }
    if (ch === "\r") continue;
    cell += ch;
  }
  if (cell.length || row.length) {
    row.push(cell);
    rows.push(row);
  }
  return rows.filter((items) => items.some((item) => item.trim() !== ""));
}

function looksLikeCsv(text, minLen) {
  if (text.includes("\t")) return false;
  const rows = parseCsv(text).map((row) => row.map((cell) => cell.trim()));
  if (rows.length < 2) return false;
  const width = Math.max(...rows.map((row) => row.length));
  if (width < 2) return false;
  const aligned = rows.filter((row) => row.length === width).length;
  if (aligned < rows.length * 0.8) return false;
  return rows.some((row) => row.some((cell) => analyzeCell(cell, minLen).kind === "long"));
}

export function splitHeaders(text) {
  return String(text || "")
    .split(/[,，、\t]/)
    .map((item) => item.trim())
    .filter(Boolean);
}

export function buildTable(text, options) {
  const minLen = options.minLen;
  const recordSize = options.recordSize;
  const normalized = String(text)
    .replace(/^\uFEFF/, "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .replace(/\n+$/, "");
  const warnings = [];
  if (!normalized.trim()) return { rows: [], mode: "empty", warnings };

  if ([...normalized.split("\n")].some((line) => isScientific(line.trim()))) {
    warnings.push("文本里已经有科学计数法。这些编号的末尾位数已经丢了，需要回到原始记录重新处理。");
  }

  let mode = options.layout;
  if (mode === "auto") {
    if (normalized.includes("\t")) mode = "tsv";
    else if (canUseRecords(normalized, recordSize, minLen)) mode = "records";
    else if (looksLikeCsv(normalized, minLen)) mode = "csv";
    else mode = "column";
  }

  if (mode === "tsv") {
    const rows = normalized.split("\n").map((line) => line.split("\t").map((cell) => cell.trim()));
    return { rows: rows.filter((row) => row.some((cell) => cell !== "")), mode, warnings };
  }

  if (mode === "csv") {
    const rows = parseCsv(normalized).map((row) => row.map((cell) => cell.trim()));
    return { rows, mode, warnings };
  }

  if (mode === "records") {
    const raw = linesOf(normalized);
    let rows = tryChunk(raw, recordSize);
    if (!rows) rows = tryChunk(raw.filter((line) => line !== ""), recordSize);
    if (!rows) {
      warnings.push(`去掉空行后不能按每 ${recordSize} 行拆开，已改成每行单独一格。`);
      const lines = raw.filter((line) => line !== "");
      return { rows: lines.map((line) => [line]), mode: "column", warnings };
    }
    return { rows, mode, warnings };
  }

  const lines = linesOf(normalized).filter((line) => line !== "");
  return { rows: lines.map((line) => [line]), mode: "column", warnings };
}

function canUseRecords(text, recordSize, minLen) {
  const raw = linesOf(text);
  const compact = raw.filter((line) => line !== "");
  const rows = tryChunk(raw, recordSize) || tryChunk(compact, recordSize);
  if (!rows) return false;
  return hasLongLine(rows.flat(), minLen);
}

export function summarize(rows, minLen, skipFirst = false) {
  let longCount = 0;
  const damaged = [];
  rows.forEach((row, rowIndex) => {
    if (skipFirst && rowIndex === 0) return;
    row.forEach((value, columnIndex) => {
      const cell = analyzeCell(value, minLen);
      if (cell.kind === "long") longCount += 1;
      if (cell.kind === "damaged") damaged.push({ row: rowIndex, column: columnIndex, value: cell.text });
    });
  });
  return { longCount, damaged };
}

export function rowsToTsv(rows, minLen) {
  return rows
    .map((row) => row.map((value) => tsvCell(value, minLen)).join("\t"))
    .join("\n");
}

function tsvCell(value, minLen) {
  const cell = analyzeCell(value, minLen);
  const text = cell.text.replace(/[\t\r\n]/g, " ");
  if (cell.kind === "long" || cell.kind === "damaged") return `'${text}`;
  return text;
}

export function rowsToHtml(rows, minLen) {
  const body = rows
    .map((row) => `<tr>${row.map((value) => htmlCell(value, minLen)).join("")}</tr>`)
    .join("");
  return `<!DOCTYPE html><html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta charset="utf-8"></head><body><table style="text-align:center;">${body}</table></body></html>`;
}

function htmlCell(value, minLen) {
  const cell = analyzeCell(value, minLen);
  const text = escapeHtml(cell.text);
  const align = "text-align:center;vertical-align:middle;";
  if (cell.kind === "long" || cell.kind === "damaged") {
    return `<td align="center" style="${align}mso-number-format:'\\@';">${text}</td>`;
  }
  return `<td align="center" style="${align}">${text}</td>`;
}

export function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (ch) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;",
  }[ch]));
}

export function rowsToCsv(rows, minLen) {
  return rows.map((row) => row.map((value) => csvField(value, minLen)).join(",")).join("\r\n");
}

function csvField(value, minLen) {
  const cell = analyzeCell(value, minLen);
  if (cell.kind === "long" || cell.kind === "damaged") {
    return `"=""${cell.text.replace(/"/g, '""')}"""`;
  }
  if (/[",\r\n]/.test(cell.text)) return `"${cell.text.replace(/"/g, '""')}"`;
  return cell.text;
}

export function rowsToMatrix(rows, minLen) {
  return rows.map((row) => row.map((value) => cellDescriptor(value, minLen)));
}

function cellDescriptor(value, minLen) {
  const cell = analyzeCell(value, minLen);
  if (cell.kind === "empty") return { t: "s", v: "" };
  if (cell.kind === "long" || cell.kind === "damaged") return { t: "s", v: cell.text, z: "@" };
  if (cell.kind === "plain" && /^-?\d+$/.test(cell.text)) {
    const digits = cell.text.replace("-", "");
    if (digits.length >= 2 && digits.startsWith("0")) return { t: "s", v: cell.text, z: "@" };
    return { t: "n", v: Number(cell.text) };
  }
  if (cell.kind === "plain" && /^-?\d+\.\d+$/.test(cell.text)) {
    const whole = cell.text.replace("-", "").split(".")[0];
    if (whole.length >= minLen) return { t: "s", v: cell.text, z: "@" };
    return { t: "n", v: Number(cell.text) };
  }
  return { t: "s", v: cell.text };
}

export function classifySheetCell(cell, minLen) {
  if (!cell || cell.t === "z" || cell.t === "b" || cell.t === "d") return { action: "keep" };
  if (cell.t === "s" || cell.t === "str") {
    const analyzed = analyzeCell(cell.v, minLen);
    if (analyzed.kind === "long") return { action: "text", value: analyzed.text, note: "locked" };
    if (analyzed.kind === "damaged") return { action: "text", value: analyzed.text, note: "damaged" };
    return { action: "keep" };
  }
  if (cell.t === "n" && typeof cell.v === "number" && Number.isFinite(cell.v)) {
    const rounded = Math.round(cell.v);
    if (Math.abs(cell.v - rounded) > 1e-6) return { action: "keep" };
    if (rounded === 0) return { action: "keep" };
    const digits = Math.floor(Math.log10(Math.abs(rounded))) + 1;
    if (digits < minLen) return { action: "keep" };
    return {
      action: "text",
      value: Number.isSafeInteger(rounded) ? String(rounded) : rounded.toFixed(0),
      note: Number.isSafeInteger(rounded) ? "converted" : "damaged",
    };
  }
  return { action: "keep" };
}

export function processWorkbookCells(workbook, minLen) {
  const report = { converted: [], locked: [], damaged: [] };
  for (const name of workbook.SheetNames || []) {
    const sheet = workbook.Sheets[name];
    if (!sheet) continue;
    for (const addr of Object.keys(sheet)) {
      if (addr.startsWith("!")) continue;
      const cell = sheet[addr];
      const decision = classifySheetCell(cell, minLen);
      if (decision.action !== "text") continue;
      cell.t = "s";
      cell.v = decision.value;
      cell.z = "@";
      delete cell.w;
      delete cell.h;
      delete cell.r;
      report[decision.note].push({ sheet: name, addr, value: decision.value });
    }
  }
  return report;
}

export function modeLabel(mode, recordSize, rowCount) {
  if (mode === "empty") return "还没有数据";
  if (mode === "records") return `已按每 ${recordSize} 行整理成 ${rowCount} 条`;
  if (mode === "tsv") return `已按制表符分成 ${rowCount} 行`;
  if (mode === "csv") return `已按逗号分成 ${rowCount} 行`;
  return `每行单独一格，共 ${rowCount} 行`;
}
