const CRC_TABLE = new Uint32Array(256);
for (let n = 0; n < 256; n += 1) {
  let crc = n;
  for (let k = 0; k < 8; k += 1) crc = crc & 1 ? 0xedb88320 ^ (crc >>> 1) : crc >>> 1;
  CRC_TABLE[n] = crc;
}

function crc32(data) {
  let crc = ~0;
  for (let i = 0; i < data.length; i += 1) crc = CRC_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
  return ~crc >>> 0;
}

function asBytes(bytes) {
  return bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
}

async function inflateRaw(data) {
  const stream = new DecompressionStream("deflate-raw");
  const response = new Response(new Blob([data]).stream().pipeThrough(stream));
  return new Uint8Array(await response.arrayBuffer());
}

async function deflateRaw(data) {
  const stream = new CompressionStream("deflate-raw");
  const response = new Response(new Blob([data]).stream().pipeThrough(stream));
  return new Uint8Array(await response.arrayBuffer());
}

export async function unzip(bytes) {
  const view = asBytes(bytes);
  const dv = new DataView(view.buffer, view.byteOffset, view.byteLength);
  const files = new Map();
  let offset = 0;
  while (offset + 30 <= view.length && dv.getUint32(offset, true) === 0x04034b50) {
    const flags = dv.getUint16(offset + 6, true);
    const method = dv.getUint16(offset + 8, true);
    const compSize = dv.getUint32(offset + 18, true);
    const nameLen = dv.getUint16(offset + 26, true);
    const extraLen = dv.getUint16(offset + 28, true);
    const nameStart = offset + 30;
    const name = new TextDecoder().decode(view.subarray(nameStart, nameStart + nameLen));
    const dataStart = nameStart + nameLen + extraLen;
    if (flags & 0x8) throw new Error("暂不支持这种压缩方式");
    const compressed = view.subarray(dataStart, dataStart + compSize);
    const data = method === 0 ? compressed : await inflateRaw(compressed);
    files.set(name, data);
    offset = dataStart + compSize;
  }
  return files;
}

function dosStamp(date) {
  return {
    time: (date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >> 1),
    date: ((date.getFullYear() - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate(),
  };
}

export async function zipStore(files) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  const stamp = dosStamp(new Date());
  for (const [name, content] of files) {
    const nameBytes = new TextEncoder().encode(name);
    const raw = typeof content === "string" ? new TextEncoder().encode(content) : asBytes(content);
    const compressed = await deflateRaw(raw);
    const local = new Uint8Array(30 + nameBytes.length + compressed.length);
    const view = new DataView(local.buffer);
    view.setUint32(0, 0x04034b50, true);
    view.setUint16(4, 20, true);
    view.setUint16(8, 8, true);
    view.setUint16(10, stamp.time, true);
    view.setUint16(12, stamp.date, true);
    view.setUint32(14, crc32(raw), true);
    view.setUint32(18, compressed.length, true);
    view.setUint32(22, raw.length, true);
    view.setUint16(26, nameBytes.length, true);
    local.set(nameBytes, 30);
    local.set(compressed, 30 + nameBytes.length);
    locals.push(local);

    const central = new Uint8Array(46 + nameBytes.length);
    const centralView = new DataView(central.buffer);
    centralView.setUint32(0, 0x02014b50, true);
    centralView.setUint16(4, 20, true);
    centralView.setUint16(6, 20, true);
    centralView.setUint16(10, 8, true);
    centralView.setUint16(12, stamp.time, true);
    centralView.setUint16(14, stamp.date, true);
    centralView.setUint32(16, view.getUint32(14, true), true);
    centralView.setUint32(20, compressed.length, true);
    centralView.setUint32(24, raw.length, true);
    centralView.setUint16(28, nameBytes.length, true);
    centralView.setUint32(42, offset, true);
    central.set(nameBytes, 46);
    centrals.push(central);
    offset += local.length;
  }
  const centralSize = centrals.reduce((sum, part) => sum + part.length, 0);
  const out = new Uint8Array(offset + centralSize + 22);
  let cursor = 0;
  for (const part of locals) {
    out.set(part, cursor);
    cursor += part.length;
  }
  for (const part of centrals) {
    out.set(part, cursor);
    cursor += part.length;
  }
  const end = new DataView(out.buffer, cursor, 22);
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, files.size, true);
  end.setUint16(10, files.size, true);
  end.setUint32(12, centralSize, true);
  end.setUint32(16, offset, true);
  return out;
}

export function centerStyleSheet(xml) {
  return xml.replace(/<cellXfs\b([^>]*)>([\s\S]*?)<\/cellXfs>/, (full, attrs, inner) => {
    const cells = inner.replace(/<xf\b([^>/]*?)\/>|<xf\b([^>]*)>([\s\S]*?)<\/xf>/g, (match, emptyAttrs, openAttrs, body) => {
      const source = emptyAttrs == null ? openAttrs : emptyAttrs;
      const cleaned = source.replace(/\sapplyAlignment="[^"]*"/g, "");
      const align = '<alignment horizontal="center" vertical="center"/>';
      const kept = body ? body.replace(/<alignment\b[^>]*\/>/g, "") : "";
      return `<xf${cleaned} applyAlignment="1">${align}${kept}</xf>`;
    });
    return `<cellXfs${attrs}>${cells}</cellXfs>`;
  });
}

const DATE_FORMAT_IDS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58]);

function decodeXml(value) {
  return value
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function escapeXml(value) {
  return value.replace(/[&<>]/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[ch]));
}

function attr(source, name) {
  const found = new RegExp(`(?:^|\\s)${name}="([^"]*)"`).exec(source);
  return found ? found[1] : "";
}

function readStyleInfo(xml) {
  const formats = new Map();
  for (const match of xml.matchAll(/<numFmt\b([^>]*)\/?>/g)) {
    const id = attr(match[1], "numFmtId");
    const code = attr(match[1], "formatCode");
    if (id) formats.set(Number(id), decodeXml(code));
  }
  const xfs = [];
  const cellXfs = xml.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/);
  if (cellXfs) {
    for (const match of cellXfs[1].matchAll(/<xf\b([^>]*)\/?>/g)) {
      const id = attr(match[1], "numFmtId");
      xfs.push(id ? Number(id) : 0);
    }
  }
  return {
    isDate(index) {
      const formatId = xfs[index] ?? 0;
      if (DATE_FORMAT_IDS.has(formatId)) return true;
      const code = (formats.get(formatId) || "").replace(/\[[^\]]*\]/g, "");
      return /[ymdhss]/i.test(code);
    },
  };
}

function classifyRawNumber(raw, minLen) {
  const text = raw.trim();
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)[eE][+-]?\d+$/.test(text)) return { kind: "damaged", text };
    if (/^[+]?\d+\.0+$/.test(text)) {
    const whole = text.replace(/\.0+$/, "").replace(/^\+/, "");
    if (whole.length >= minLen) return { kind: "long", text: whole };
  }
  if (/^[+]?\d+$/.test(text)) {
    const digits = text.replace(/^\+/, "");
    if (digits.length >= minLen) return { kind: "long", text: digits };
  }
  return null;
}

function patchSheetXml(xml, minLen, styles, strings, report, sheetName) {
  return xml.replace(/<([a-zA-Z0-9]*:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/\1c>)/g, (match, prefix = "", attrs, inner) => {
    if (inner == null || /<[a-zA-Z0-9]*:?f[\s>]/.test(inner)) return match;
    const type = attr(attrs, "t");
    const ref = attr(attrs, "r") || "";
    if (type === "s") {
      const index = Number((inner.match(/<v>([\s\S]*?)<\/v>/) || [])[1]);
      const value = strings[index] || "";
      if (/^\d+$/.test(value) && value.length >= minLen) {
        report.locked.push({ sheet: sheetName, addr: ref, value });
      } else if (/^[+-]?(?:\d+\.?\d*|\.\d+)[eE][+-]?\d+$/.test(value)) {
        report.damaged.push({ sheet: sheetName, addr: ref, value });
      }
      return match;
    }
    if (type && type !== "n") return match;
    const styleId = Number(attr(attrs, "s") || "0");
    if (styles.isDate(styleId)) return match;
    const valueMatch = inner.match(/<v>([\s\S]*?)<\/v>/);
    if (!valueMatch) return match;
    const decision = classifyRawNumber(decodeXml(valueMatch[1]), minLen);
    if (!decision) return match;
    report[decision.kind === "long" ? "converted" : "damaged"].push({
      sheet: sheetName,
      addr: ref,
      value: decision.text,
    });
    const cleaned = attrs.replace(/\st="[^"]*"/, "");
    return `<${prefix}c${cleaned} t="inlineStr"><is><t xml:space="preserve">${escapeXml(decision.text)}</t></is></${prefix}c>`;
  });
}

function sheetTitle(files, path) {
  const workbook = [...files.keys()].find((name) => name.replace(/\\/g, "/").endsWith("xl/workbook.xml"));
  const rels = [...files.keys()].find((name) => name.replace(/\\/g, "/").endsWith("xl/_rels/workbook.xml.rels"));
  if (!workbook || !rels) return path.split("/").pop();
  const workbookXml = new TextDecoder().decode(files.get(workbook));
  const relsXml = new TextDecoder().decode(files.get(rels));
  const ids = new Map();
  for (const match of relsXml.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    const id = attr(match[1], "Id");
    const target = attr(match[1], "Target").replace(/\\/g, "/");
    if (id && target) ids.set(id, target);
  }
  for (const match of workbookXml.matchAll(/<sheet\b([^>]*)\/?>/g)) {
    const id = attr(match[1], "id") || (match[1].match(/[\w]+:id="([^"]*)"/) || [])[1];
    const target = ids.get(id) || "";
    if (target && path.endsWith(target.replace(/^\//, ""))) return decodeXml(attr(match[1], "name") || path);
  }
  return path.split("/").pop();
}

export function isZip(bytes) {
  const view = asBytes(bytes);
  return view.length > 4 && view[0] === 0x50 && view[1] === 0x4b;
}

export async function patchOriginalXlsx(bytes, minLen) {
  const files = await unzip(bytes);
  const sheets = [...files.keys()].filter((name) => /xl\/worksheets\/sheet\d+\.xml$/i.test(name.replace(/\\/g, "/")));
  if (!sheets.length) throw new Error("不是可保留格式的 xlsx");
  const styleName = [...files.keys()].find((name) => name.replace(/\\/g, "/") === "xl/styles.xml");
  const styles = readStyleInfo(styleName ? new TextDecoder().decode(files.get(styleName)) : "");
  const stringName = [...files.keys()].find((name) => name.replace(/\\/g, "/") === "xl/sharedStrings.xml");
  const strings = stringName ? sharedStrings(new TextDecoder().decode(files.get(stringName))) : [];
  const report = { converted: [], locked: [], damaged: [] };
  for (const name of sheets) {
    const xml = new TextDecoder().decode(files.get(name));
    const patched = patchSheetXml(xml, minLen, styles, strings, report, sheetTitle(files, name.replace(/\\/g, "/")));
    files.set(name, new TextEncoder().encode(patched));
  }
  if (styleName) {
    const xml = new TextDecoder().decode(files.get(styleName));
    files.set(styleName, new TextEncoder().encode(centerStyleSheet(xml)));
  }
  return { bytes: await zipStore(files), report };
}

function sharedStrings(xml) {
  const items = [];
  for (const match of xml.matchAll(/<si\b[^>]*>([\s\S]*?)<\/si>/g)) {
    items.push([...match[1].matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((item) => decodeXml(item[1])).join(""));
  }
  return items;
}

export async function centerWorkbookBytes(bytes) {
  const files = await unzip(bytes);
  const name = [...files.keys()].find((item) => item.replace(/\\/g, "/") === "xl/styles.xml");
  if (!name) return asBytes(bytes);
  const xml = new TextDecoder().decode(files.get(name));
  const centered = centerStyleSheet(xml);
  if (centered === xml) return asBytes(bytes);
  files.set(name, new TextEncoder().encode(centered));
  return zipStore(files);
}
