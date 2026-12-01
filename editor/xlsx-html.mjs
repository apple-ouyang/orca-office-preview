/**
 * Spreadsheet -> HTML tables, read straight from OOXML parts.
 *
 * Uses `JSZip` + `TextDecoder('utf-8')` + browser `DOMParser` (with a lightweight
 * pure-JS XML fallback when running in Node tests without DOMParser). Reads cached
 * cell values directly so UTF-8 / CJK text is never mangled, and formats dates and
 * percentages according to Excel number formats.
 */

const MAX_ROWS = 5000;
const MAX_COLUMNS = 120;
const MAX_CELL_CHARACTERS = 4000;

/** Built-in number formats Excel stores as ids instead of a pattern. */
const BUILTIN_DATE_FORMATS = new Set([
  14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 30, 36, 45, 46, 47, 50, 57,
]);

/**
 * Render an XLSX/XLSM workbook into HTML section markup (one table per sheet).
 * @param {Uint8Array} bytes
 * @param {{ parseXml?: (text: string) => any }} [options]
 * @returns {Promise<string>}
 */
export async function xlsxBodyHtml(bytes, options = {}) {
  const { JSZip } = await import("./office.esm.mjs");
  const parseXml = options.parseXml ?? defaultParseXml;
  const archive = await JSZip.loadAsync(bytes);
  const workbookXml = await readXml(archive, "xl/workbook.xml", parseXml);
  const relationships = await readRelationships(
    archive,
    "xl/_rels/workbook.xml.rels",
    parseXml,
  );
  const sharedStrings = await readSharedStrings(archive, parseXml);
  const styles = await readStyles(archive, parseXml);
  const sheets = readSheetEntries(workbookXml, relationships);

  if (sheets.length === 0) {
    return `<div class="office-page"><p class="office-note">No sheets.</p></div>`;
  }

  const sections = [];
  for (const sheet of sheets) {
    let xml;
    try {
      xml = await readXml(archive, sheet.path, parseXml);
    } catch {
      sections.push(
        `<section class="sheet"><h2>${escapeHtml(sheet.name)}</h2><div class="sheet-empty">This sheet could not be read.</div></section>`,
      );
      continue;
    }
    const rendered = renderSheet(xml, sharedStrings, styles);
    const note = rendered.truncated
      ? `<p class="office-note">Showing the first ${MAX_ROWS} rows and ${MAX_COLUMNS} columns.</p>`
      : "";
    sections.push(
      `<section class="sheet"><h2>${escapeHtml(sheet.name)}</h2>${
        rendered.table.length > 0
          ? `<div class="sheet-scroll">${rendered.table}</div>`
          : `<div class="sheet-empty">This sheet is empty.</div>`
      }${note}</section>`,
    );
  }
  return `<div class="office-page">${sections.join("")}</div>`;
}

/* --------------------------------------------------------------- package parts */

async function readText(archive, path) {
  const entry = archive.file(path);
  if (!entry) throw new Error(`Missing part: ${path}`);
  const bytes = await entry.async("uint8array");
  return new TextDecoder("utf-8").decode(bytes);
}

async function readXml(archive, path, parseXml) {
  const text = await readText(archive, path);
  const parsed = parseXml(text);
  if (parsed.getElementsByTagName("parsererror").length > 0) {
    throw new Error(`Malformed XML: ${path}`);
  }
  return parsed;
}

async function readRelationships(archive, path, parseXml) {
  const relationships = new Map();
  if (!archive.file(path)) return relationships;
  const doc = await readXml(archive, path, parseXml);
  for (const element of Array.from(doc.getElementsByTagName("Relationship"))) {
    const id = element.getAttribute("Id");
    const target = element.getAttribute("Target");
    if (!id || !target) continue;
    relationships.set(id, { target, type: element.getAttribute("Type") ?? "" });
  }
  return relationships;
}

function resolvePartPath(target) {
  if (target.startsWith("/")) return target.slice(1);
  return `xl/${target.replace(/^\.\//, "")}`;
}

function readSheetEntries(doc, relationships) {
  const entries = [];
  for (const sheet of Array.from(doc.getElementsByTagName("sheet"))) {
    const name = sheet.getAttribute("name") ?? "Sheet";
    const relationshipId = sheet.getAttribute("r:id") ?? "";
    const relationship = relationships.get(relationshipId);
    if (!relationship) continue;
    entries.push({ name, path: resolvePartPath(relationship.target) });
  }
  return entries;
}

async function readSharedStrings(archive, parseXml) {
  const path = "xl/sharedStrings.xml";
  if (!archive.file(path)) return [];
  const doc = await readXml(archive, path, parseXml);
  return Array.from(doc.getElementsByTagName("si")).map(textOfElement);
}

/** Text of a shared string or inline string: every run's `<t>`, in order. */
function textOfElement(element) {
  const parts = [];
  for (const text of Array.from(element.getElementsByTagName("t"))) {
    parts.push(text.textContent ?? "");
  }
  return parts.join("");
}

async function readStyles(archive, parseXml) {
  const empty = {
    cells: [
      {
        bold: false,
        italic: false,
        align: null,
        numberFormat: null,
        numberFormatId: null,
      },
    ],
  };
  const path = "xl/styles.xml";
  if (!archive.file(path)) return empty;
  const doc = await readXml(archive, path, parseXml);
  const customFormats = new Map();
  for (const format of Array.from(doc.getElementsByTagName("numFmt"))) {
    const id = Number(format.getAttribute("numFmtId"));
    const code = format.getAttribute("formatCode");
    if (Number.isFinite(id) && code) customFormats.set(id, code);
  }
  const fonts = Array.from(doc.getElementsByTagName("font")).map((font) => ({
    bold: font.getElementsByTagName("b").length > 0,
    italic: font.getElementsByTagName("i").length > 0,
  }));
  const cells = [];
  for (const xf of Array.from(doc.getElementsByTagName("cellXfs"))) {
    for (const entry of Array.from(xf.getElementsByTagName("xf"))) {
      const fontId = Number(entry.getAttribute("fontId") ?? "0");
      const numberFormatId = entry.getAttribute("numFmtId")
        ? Number(entry.getAttribute("numFmtId"))
        : null;
      const alignment = entry.getElementsByTagName("alignment")[0];
      const font = fonts[fontId] ?? { bold: false, italic: false };
      cells.push({
        bold: font.bold,
        italic: font.italic,
        align: alignment?.getAttribute("horizontal") ?? null,
        numberFormat:
          numberFormatId !== null
            ? (customFormats.get(numberFormatId) ?? builtinFormat(numberFormatId))
            : null,
        numberFormatId,
      });
    }
  }
  if (cells.length === 0) return empty;
  return { cells };
}

function builtinFormat(id) {
  return BUILTIN_DATE_FORMATS.has(id) ? "date" : null;
}

/* --------------------------------------------------------------- worksheets */

function renderSheet(doc, sharedStrings, styles) {
  const merges = readMerges(doc);
  const rows = Array.from(doc.getElementsByTagName("row"));
  const truncated = rows.length > MAX_ROWS;
  const body = [];
  for (const row of rows.slice(0, MAX_ROWS)) {
    const cells = Array.from(row.getElementsByTagName("c"));
    const columns = [];
    let nextColumn = 0;
    for (const cell of cells) {
      const reference = cell.getAttribute("r") ?? "";
      const column = columnIndex(reference);
      const columnCount = Math.min(column, MAX_COLUMNS);
      while (nextColumn < columnCount) {
        columns.push("<td></td>");
        nextColumn += 1;
      }
      if (column >= MAX_COLUMNS) break;
      const span = mergeSpan(merges, reference);
      // A cell covered by a merge above or to the left renders nothing of its own.
      if (span.columns === 0) continue;
      const styleIndex = Number(cell.getAttribute("s") ?? "0");
      const style = styles.cells[styleIndex] ?? styles.cells[0];
      const value = cellText(cell, sharedStrings, style);
      const attributes = cellAttributes(style, span);
      columns.push(`<td${attributes}>${escapeHtml(truncateText(value))}</td>`);
      nextColumn = column + Math.max(1, span.columns);
    }
    body.push(`<tr>${columns.join("")}</tr>`);
  }
  const table =
    body.length > 0
      ? `<table data-sheet-rows="${rows.length}"><tbody>${body.join("")}</tbody></table>`
      : "";
  return { table, truncated };
}

function truncateText(value) {
  return value.length > MAX_CELL_CHARACTERS
    ? `${value.slice(0, MAX_CELL_CHARACTERS)}…`
    : value;
}

function cellText(cell, sharedStrings, style) {
  const type = cell.getAttribute("t") ?? "n";
  if (type === "inlineStr") {
    const inline = cell.getElementsByTagName("is")[0];
    return inline ? textOfElement(inline) : "";
  }
  const raw = cell.getElementsByTagName("v")[0]?.textContent ?? "";
  switch (type) {
    case "s": {
      const index = Number(raw);
      return sharedStrings[index] ?? "";
    }
    case "b":
      return raw === "1" ? "TRUE" : "FALSE";
    case "str":
    case "e":
      return raw;
    default:
      return formatNumber(raw, style);
  }
}

function formatNumber(raw, style) {
  if (!raw) return "";
  const value = Number(raw);
  if (!Number.isFinite(value)) return raw;
  const format = style.numberFormat;
  if (format === "date" || (format && isDateFormat(format))) {
    if (
      style.numberFormatId !== null &&
      style.numberFormatId >= 14 &&
      style.numberFormatId <= 17
    ) {
      return formatDate(value, false);
    }
    return formatDate(value, hasTimeComponent(format));
  }
  if (format?.includes("%")) {
    return `${trimNumber(value * 100)}%`;
  }
  return raw;
}

function trimNumber(value) {
  const rounded = Math.round(value * 100) / 100;
  return String(rounded);
}

function hasTimeComponent(format) {
  if (!format) return false;
  const pattern = format.replace(/"[^"]*"/g, "").toLowerCase();
  return pattern.includes("h") || pattern.includes("s");
}

function isDateFormat(format) {
  const pattern = format.replace(/"[^"]*"/g, "").toLowerCase();
  return /[ymdhs]/.test(pattern);
}

/** Excel serial day 1 is 1900-01-01; the epoch for conversions is 1899-12-30. */
function formatDate(serial, withTime) {
  const milliseconds = Math.round(serial * 86400000);
  const date = new Date(Date.UTC(1899, 11, 30) + milliseconds);
  if (!Number.isFinite(date.getTime())) return String(serial);
  const pad = (input) => String(input).padStart(2, "0");
  const day = `${date.getUTCFullYear()}-${pad(date.getUTCMonth() + 1)}-${pad(date.getUTCDate())}`;
  if (!withTime) return day;
  return `${day} ${pad(date.getUTCHours())}:${pad(date.getUTCMinutes())}`;
}

function cellAttributes(style, span) {
  const attributes = [];
  if (span.columns > 1) attributes.push(` colspan="${span.columns}"`);
  if (span.rows > 1) attributes.push(` rowspan="${span.rows}"`);
  const css = [];
  if (style.bold) css.push("font-weight:600");
  if (style.italic) css.push("font-style:italic");
  if (style.align === "center") css.push("text-align:center");
  if (style.align === "right") css.push("text-align:right");
  if (css.length > 0) attributes.push(` style="${css.join(";")}"`);
  return attributes.join("");
}

function readMerges(doc) {
  const merges = new Map();
  const covered = new Set();
  for (const merge of Array.from(doc.getElementsByTagName("mergeCell"))) {
    const reference = merge.getAttribute("ref");
    if (!reference) continue;
    const [start, end] = reference.split(":");
    if (!start || !end) continue;
    const startColumn = columnIndex(start);
    const startRow = rowIndex(start);
    const endColumn = columnIndex(end);
    const endRow = rowIndex(end);
    merges.set(start, {
      columns: Math.max(1, endColumn - startColumn + 1),
      rows: Math.max(1, endRow - startRow + 1),
    });
    for (let row = startRow; row <= endRow; row += 1) {
      for (let column = startColumn; column <= endColumn; column += 1) {
        if (row === startRow && column === startColumn) continue;
        covered.add(cellReference(column, row));
      }
    }
  }
  for (const reference of covered) merges.set(reference, { columns: 0, rows: 0 });
  return merges;
}

function mergeSpan(merges, reference) {
  return merges.get(reference) ?? { columns: 1, rows: 1 };
}

/** "AB12" -> 27 */
export function columnIndex(reference) {
  let index = 0;
  for (const character of reference) {
    const code = character.charCodeAt(0);
    if (code < 65 || code > 90) break;
    index = index * 26 + (code - 64);
  }
  return Math.max(0, index - 1);
}

function rowIndex(reference) {
  const digits = reference.replace(/^[A-Z]+/i, "");
  return Math.max(0, Number(digits) - 1);
}

function cellReference(column, row) {
  let letters = "";
  let remaining = column + 1;
  while (remaining > 0) {
    const remainder = (remaining - 1) % 26;
    letters = String.fromCharCode(65 + remainder) + letters;
    remaining = Math.floor((remaining - 1) / 26);
  }
  return `${letters}${row + 1}`;
}

export function escapeHtml(text) {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/* ----------------------------------------------------- XML parser & Node fallback */

function defaultParseXml(text) {
  if (typeof globalThis.DOMParser === "function") {
    return new globalThis.DOMParser().parseFromString(text, "application/xml");
  }
  return parseXmlLite(text);
}

class LiteXmlElement {
  constructor(tagName, attributes) {
    this.tagName = tagName;
    this.attributes = attributes;
    this.children = [];
    this.textParts = [];
  }

  getAttribute(name) {
    return this.attributes.has(name) ? this.attributes.get(name) : null;
  }

  get textContent() {
    if (this.children.length === 0) return this.textParts.join("");
    return this.textParts.join("");
  }

  getElementsByTagName(name) {
    const results = [];
    const visit = (node) => {
      for (const child of node.children) {
        if (child.tagName === name) results.push(child);
        visit(child);
      }
    };
    visit(this);
    return results;
  }
}

function decodeXmlEntities(text) {
  return text.replace(
    /&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g,
    (_, entity) => {
      if (entity === "amp") return "&";
      if (entity === "lt") return "<";
      if (entity === "gt") return ">";
      if (entity === "quot") return '"';
      if (entity === "apos") return "'";
      if (entity.startsWith("#x")) {
        const code = Number.parseInt(entity.slice(2), 16);
        return Number.isFinite(code) ? String.fromCodePoint(code) : "";
      }
      if (entity.startsWith("#")) {
        const code = Number.parseInt(entity.slice(1), 10);
        return Number.isFinite(code) ? String.fromCodePoint(code) : "";
      }
      return `&${entity};`;
    },
  );
}

function makeParserErrorDoc(reason) {
  const root = new LiteXmlElement("#document", new Map());
  const err = new LiteXmlElement("parsererror", new Map());
  err.textParts.push(reason);
  root.children.push(err);
  return root;
}

/**
 * Minimal strict XML DOM parser for non-browser environments (Node tests).
 * Supports declarations, comments, CDATA, attributes, namespaces, and entity decoding.
 */
export function parseXmlLite(xml) {
  if (typeof xml !== "string" || xml.trim().length === 0) {
    return makeParserErrorDoc("Empty XML input");
  }
  const doc = new LiteXmlElement("#document", new Map());
  const stack = [doc];
  let index = 0;
  let sawRoot = false;
  const len = xml.length;

  const appendText = (text) => {
    for (let i = stack.length - 1; i >= 1; i -= 1) {
      stack[i].textParts.push(text);
    }
  };

  while (index < len) {
    const lt = xml.indexOf("<", index);
    if (lt === -1) {
      const trailing = xml.slice(index);
      if (stack.length === 1) {
        if (trailing.trim().length > 0) {
          return makeParserErrorDoc("Unexpected text outside root element");
        }
      } else {
        appendText(decodeXmlEntities(trailing));
      }
      break;
    }

    if (lt > index) {
      const chunk = xml.slice(index, lt);
      if (stack.length === 1) {
        if (chunk.trim().length > 0) {
          return makeParserErrorDoc("Unexpected text before root element");
        }
      } else {
        appendText(decodeXmlEntities(chunk));
      }
    }

    if (xml.startsWith("<!--", lt)) {
      const end = xml.indexOf("-->", lt + 4);
      if (end === -1) return makeParserErrorDoc("Unterminated XML comment");
      index = end + 3;
      continue;
    }

    if (xml.startsWith("<![CDATA[", lt)) {
      const end = xml.indexOf("]]>", lt + 9);
      if (end === -1) return makeParserErrorDoc("Unterminated CDATA section");
      if (stack.length > 1) appendText(xml.slice(lt + 9, end));
      index = end + 3;
      continue;
    }

    if (xml.startsWith("<?", lt)) {
      const end = xml.indexOf("?>", lt + 2);
      if (end === -1) return makeParserErrorDoc("Unterminated processing instruction");
      index = end + 2;
      continue;
    }

    if (xml.startsWith("<!", lt)) {
      const end = xml.indexOf(">", lt + 2);
      if (end === -1) return makeParserErrorDoc("Unterminated declaration");
      index = end + 1;
      continue;
    }

    if (xml.startsWith("</", lt)) {
      const gt = xml.indexOf(">", lt + 2);
      if (gt === -1) return makeParserErrorDoc("Unterminated closing tag");
      const closeName = xml.slice(lt + 2, gt).trim();
      const current = stack.pop();
      if (!current || current === doc || current.tagName !== closeName) {
        return makeParserErrorDoc(`Mismatched closing tag </${closeName}>`);
      }
      index = gt + 1;
      continue;
    }

    // Opening or self-closing tag
    let pos = lt + 1;
    let nameEnd = pos;
    while (nameEnd < len && !/[\s/>]/.test(xml[nameEnd])) nameEnd += 1;
    const tagName = xml.slice(pos, nameEnd);
    if (!tagName || !/^[A-Za-z_][\w:.-]*$/.test(tagName)) {
      return makeParserErrorDoc(`Invalid tag name at offset ${lt}`);
    }
    pos = nameEnd;

    const attributes = new Map();
    let selfClosing = false;
    let closed = false;

    while (pos < len) {
      while (pos < len && /\s/.test(xml[pos])) pos += 1;
      if (pos >= len) break;
      if (xml[pos] === ">") {
        pos += 1;
        closed = true;
        break;
      }
      if (xml[pos] === "/" && xml[pos + 1] === ">") {
        selfClosing = true;
        pos += 2;
        closed = true;
        break;
      }
      const attrStart = pos;
      while (pos < len && !/[\s=/>]/.test(xml[pos])) pos += 1;
      const attrName = xml.slice(attrStart, pos);
      while (pos < len && /\s/.test(xml[pos])) pos += 1;
      if (!attrName || xml[pos] !== "=") {
        return makeParserErrorDoc(`Malformed attribute in <${tagName}>`);
      }
      pos += 1;
      while (pos < len && /\s/.test(xml[pos])) pos += 1;
      const quote = xml[pos];
      if (quote !== '"' && quote !== "'") {
        return makeParserErrorDoc(`Unquoted attribute "${attrName}" in <${tagName}>`);
      }
      pos += 1;
      const valStart = pos;
      const valEnd = xml.indexOf(quote, valStart);
      if (valEnd === -1) {
        return makeParserErrorDoc(`Unterminated attribute "${attrName}" in <${tagName}>`);
      }
      attributes.set(attrName, decodeXmlEntities(xml.slice(valStart, valEnd)));
      pos = valEnd + 1;
    }

    if (!closed) {
      return makeParserErrorDoc(`Unterminated tag <${tagName}>`);
    }

    const element = new LiteXmlElement(tagName, attributes);
    const parent = stack[stack.length - 1];
    if (parent === doc) {
      if (sawRoot) return makeParserErrorDoc("Multiple root elements");
      sawRoot = true;
    }
    parent.children.push(element);
    if (!selfClosing) {
      stack.push(element);
    }
    index = pos;
  }

  if (!sawRoot || stack.length !== 1) {
    return makeParserErrorDoc("Unclosed XML elements");
  }
  return doc;
}
