// SPDX-License-Identifier: MIT OR Apache-2.0
//
// CSV and TSV read and written back the way they came.
//
// A CSV saved by Japanese Excel is Shift_JIS, not UTF-8, which a text editor
// shows as mojibake; Excel itself drops the leading zeros of codes and postal
// numbers when it opens one. Here every field stays the text it was, and a
// save writes the same encoding (Shift_JIS, UTF-8 with or without its BOM,
// UTF-16), the same delimiter, the same line ends and the same quoting back,
// so a file that is opened and saved unchanged comes out byte for byte the
// same.

/**
 * Read a CSV / TSV file. Returns { rows: string[][], format }, where format
 * says how to write it back: { encoding, bom, delimiter, eol, finalEol,
 * quoteAll }.
 */
export function decodeCsv(bytes, name = '') {
  const { text, encoding, bom } = decodeText(bytes);
  const delimiter = /\.tsv$/i.test(name) ? '\t' : sniffDelimiter(text);
  const eol = /\r\n/.test(text) ? '\r\n' : /\r(?!\n)/.test(text) && !/\n/.test(text) ? '\r' : '\n';
  const { rows, quoteAll, finalEol } = parse(text, delimiter);
  return { rows, format: { encoding, bom, delimiter, eol, finalEol, quoteAll } };
}

/** Write rows back as `format` says. Throws when a character has no place in the encoding. */
export function encodeCsv(rows, format) {
  const { delimiter, eol, finalEol, quoteAll } = format;
  const needs = new RegExp(`["\\r\\n${delimiter === '\t' ? '\\t' : escapeRegExp(delimiter)}]`);
  const field = (v) => {
    const s = v == null ? '' : String(v);
    return quoteAll || needs.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  let text = rows.map((r) => r.map(field).join(delimiter)).join(eol);
  if (finalEol && rows.length) text += eol;
  return encodeText(text, format.encoding, format.bom);
}

// ---- text ------------------------------------------------------------------

function decodeText(bytes) {
  const b = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  if (b[0] === 0xEF && b[1] === 0xBB && b[2] === 0xBF) {
    return { text: new TextDecoder('utf-8').decode(b.subarray(3)), encoding: 'utf-8', bom: true };
  }
  if (b[0] === 0xFF && b[1] === 0xFE) return { text: new TextDecoder('utf-16le').decode(b.subarray(2)), encoding: 'utf-16le', bom: true };
  if (b[0] === 0xFE && b[1] === 0xFF) return { text: new TextDecoder('utf-16be').decode(b.subarray(2)), encoding: 'utf-16be', bom: true };
  try {
    return { text: new TextDecoder('utf-8', { fatal: true }).decode(b), encoding: 'utf-8', bom: false };
  } catch {
    // Not UTF-8: what Japanese Windows and Excel write (Windows-31J).
    return { text: new TextDecoder('shift_jis').decode(b), encoding: 'shift_jis', bom: false };
  }
}

export class CsvEncodeError extends Error {
  constructor(encoding, chars) {
    super(`${encoding === 'shift_jis' ? 'Shift_JIS' : encoding} で保存できない文字があります: ${chars.join(' ')}`);
    this.chars = chars;
  }
}

function encodeText(text, encoding, bom) {
  if (encoding === 'utf-8') {
    const body = new TextEncoder().encode(text);
    if (!bom) return body;
    const out = new Uint8Array(body.length + 3);
    out.set([0xEF, 0xBB, 0xBF]);
    out.set(body, 3);
    return out;
  }
  if (encoding === 'utf-16le' || encoding === 'utf-16be') {
    const le = encoding === 'utf-16le';
    const out = new Uint8Array(text.length * 2 + (bom ? 2 : 0));
    let o = 0;
    if (bom) { out[o++] = le ? 0xFF : 0xFE; out[o++] = le ? 0xFE : 0xFF; }
    for (let i = 0; i < text.length; i++) {
      const c = text.charCodeAt(i);
      out[o++] = le ? c & 0xFF : c >> 8;
      out[o++] = le ? c >> 8 : c & 0xFF;
    }
    return out;
  }
  return encodeShiftJis(text);
}

let sjisTable = null;
/** Characters to Shift_JIS bytes, built from the browser's own decoder. */
function shiftJisTable() {
  if (sjisTable) return sjisTable;
  sjisTable = new Map();
  const dec = new TextDecoder('shift_jis');
  for (let lead = 0x81; lead <= 0xFC; lead++) {
    if (lead > 0x9F && lead < 0xE0) continue;
    for (let trail = 0x40; trail <= 0xFC; trail++) {
      if (trail === 0x7F) continue;
      // The encoder the WHATWG Encoding standard describes skips the NEC
      // selected IBM extensions (pointers 8272-8835) in favour of the IBM
      // rows, which is also what Windows writes.
      const pointer = (lead - (lead < 0xA0 ? 0x81 : 0xC1)) * 188 + (trail - (trail < 0x7F ? 0x40 : 0x41));
      if (pointer >= 8272 && pointer <= 8835) continue;
      const ch = dec.decode(new Uint8Array([lead, trail]));
      if (ch.length !== 1 || ch === '�' || sjisTable.has(ch)) continue;
      sjisTable.set(ch, [lead, trail]);
    }
  }
  return sjisTable;
}

function encodeShiftJis(text) {
  const out = [];
  const bad = new Set();
  let table = null;
  for (const ch of text) {
    const c = ch.codePointAt(0);
    if (c < 0x80) { out.push(c); continue; }
    if (c >= 0xFF61 && c <= 0xFF9F) { out.push(c - 0xFF61 + 0xA1); continue; }
    if (c === 0xA5) { out.push(0x5C); continue; }
    if (c === 0x203E) { out.push(0x7E); continue; }
    table ||= shiftJisTable();
    const bytes = table.get(ch);
    if (bytes) out.push(bytes[0], bytes[1]);
    else bad.add(ch);
  }
  if (bad.size) throw new CsvEncodeError('shift_jis', [...bad]);
  return new Uint8Array(out);
}

// ---- fields ------------------------------------------------------------------

function sniffDelimiter(text) {
  const head = text.slice(0, 4096).split(/\r\n|\n|\r/).slice(0, 10);
  let best = ',', bestScore = -1;
  for (const d of [',', '\t', ';', '|']) {
    const counts = head.map((l) => outsideQuotes(l, d)).filter((n) => n > 0);
    if (!counts.length) continue;
    // A delimiter that splits most lines the same way is the one.
    const same = counts.filter((n) => n === counts[0]).length;
    const score = same * 10 + counts[0];
    if (score > bestScore) { best = d; bestScore = score; }
  }
  return best;
}

function outsideQuotes(line, d) {
  let n = 0, inQ = false;
  for (const ch of line) {
    if (ch === '"') inQ = !inQ;
    else if (ch === d && !inQ) n++;
  }
  return n;
}

function parse(text, d) {
  const rows = [];
  let row = [], field = '', inQ = false, quoted = false, sawField = false;
  let fields = 0, quotedFields = 0;
  const endField = () => {
    row.push(field);
    fields++;
    if (quoted) quotedFields++;
    field = ''; quoted = false; sawField = false;
  };
  const endRow = () => { endField(); rows.push(row); row = []; };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQ) {
      if (ch === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; } else inQ = false;
      } else field += ch;
      continue;
    }
    if (ch === '"' && !sawField && field === '') { inQ = true; quoted = true; sawField = true; continue; }
    if (ch === d) { endField(); continue; }
    if (ch === '\r' || ch === '\n') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      endRow();
      continue;
    }
    field += ch;
    sawField = true;
  }
  const finalEol = /[\r\n]$/.test(text);
  if (!finalEol && (field !== '' || row.length || quoted)) endRow();
  return { rows, finalEol, quoteAll: fields > 0 && quotedFields === fields };
}

function escapeRegExp(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

// ---- the sheet a CSV is shown on ------------------------------------------------

/**
 * An empty workbook of one sheet (normal font Yu Gothic 11) for a CSV to be
 * laid on, so it opens in the same grid as a workbook and edits the same
 * way; on save only its cells go back into the CSV.
 */
const SHEET_TEMPLATE = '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';

export function sheetTemplate() {
  const bin = atob(SHEET_TEMPLATE);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

/** Lay CSV rows on the parsed template (parse_spreadsheet JSON), every field as text. */
export function fillSheet(workbook, rows, name) {
  const sheet = workbook.sheets[0];
  sheet.name = String(name).replace(/[\\/?*\[\]:]/g, '_').slice(0, 31) || 'Sheet1';
  // Text format, so what is typed stays text as it does in the CSV.
  const style = { ...structuredClone(workbook.default_style), number_format: '@' };
  sheet.rows = rows.map((fields, r) => ({
    index: r + 1,
    cells: fields.map((v, col) => (v === '' ? null : { col, value: { String: v }, style: structuredClone(style) })).filter(Boolean),
  })).filter((row) => row.cells.length);
  const widths = [];
  for (const fields of rows) {
    fields.forEach((v, c) => {
      const w = [...(v.split('\n')[0] || '')].reduce((n, ch) => n + (ch.charCodeAt(0) > 0xFF ? 2 : 1), 0);
      widths[c] = Math.max(widths[c] || 0, w);
    });
  }
  sheet.col_count = Math.max(widths.length, 1);
  sheet.col_widths = Array.from({ length: sheet.col_count }, (_, c) => Math.min(60, Math.max(6, (widths[c] || 0) + 2)));
  sheet.col_custom_widths = Object.fromEntries(sheet.col_widths.map((_, c) => [c, true]));
  return workbook;
}

/**
 * The rows to write back from the edited sheet: up to the last row and
 * column with anything in them, each row at least as long as it came in.
 */
export function rowsOfSheet(sheet, lengths = []) {
  const text = (cell) => {
    const v = cell && cell.value;
    if (!v || v === 'Empty' || typeof v !== 'object') return cell && cell.formula ? '=' + cell.formula : '';
    if ('String' in v) return v.String;
    if ('Number' in v) return String(v.Number);
    if ('Boolean' in v) return v.Boolean ? 'TRUE' : 'FALSE';
    if ('Utf16' in v) return String.fromCharCode(...v.Utf16);
    return '';
  };
  const byRow = new Map(sheet.rows.map((r) => [r.index, r]));
  let last = lengths.length;
  for (const r of sheet.rows) if (r.cells.some((c) => text(c) !== '')) last = Math.max(last, r.index);
  const out = [];
  for (let i = 1; i <= last; i++) {
    const cells = byRow.get(i)?.cells || [];
    let width = lengths[i - 1] || 0;
    for (const c of cells) if (text(c) !== '') width = Math.max(width, c.col + 1);
    const fields = Array(width).fill('');
    for (const c of cells) if (c.col < width) fields[c.col] = text(c);
    out.push(fields);
  }
  return out;
}

/** "Shift_JIS・カンマ区切り・CRLF" — how the file was read, for the status line. */
export function describeFormat(format) {
  const enc = { 'shift_jis': 'Shift_JIS', 'utf-8': format.bom ? 'UTF-8（BOM付き）' : 'UTF-8', 'utf-16le': 'UTF-16', 'utf-16be': 'UTF-16BE' }[format.encoding] || format.encoding;
  const sep = { ',': 'カンマ区切り', '\t': 'タブ区切り', ';': 'セミコロン区切り', '|': '縦棒区切り' }[format.delimiter] || '区切り ' + format.delimiter;
  const eol = { '\r\n': 'CRLF', '\n': 'LF', '\r': 'CR' }[format.eol];
  return `${enc}・${sep}・${eol}`;
}
