'use strict';
/**
 * Minimal .xlsx / .xlsm reader — values only, no dependencies.
 *
 * Exports from CoStar and similar systems are written by server-side libraries
 * that namespace-prefix every XML element (<x:row>, <x:c>) and use absolute
 * part paths. General-purpose readers often reject those files, so this one
 * ignores prefixes entirely and reads only what an import needs:
 * sheet names, cell values, and enough style information to tell dates and
 * percentages from plain numbers.
 */
const zlib = require('zlib');

const MAX_PART_BYTES = 150 * 1024 * 1024;   // per inflated part — guards against zip bombs

/* ── ZIP container ────────────────────────────────────────────────────────── */
function readZip(buf) {
  // End-of-central-directory record: scan back from the end (it may be followed by a comment).
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 66000); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('not a zip archive');
  const count = buf.readUInt16LE(eocd + 10);
  let p = buf.readUInt32LE(eocd + 16);
  const entries = new Map();
  for (let n = 0; n < count; n++) {
    if (p + 46 > buf.length || buf.readUInt32LE(p) !== 0x02014b50) throw new Error('corrupt zip directory');
    const method = buf.readUInt16LE(p + 10);
    const compSize = buf.readUInt32LE(p + 20);
    const size = buf.readUInt32LE(p + 24);
    const nameLen = buf.readUInt16LE(p + 28);
    const extraLen = buf.readUInt16LE(p + 30);
    const commentLen = buf.readUInt16LE(p + 32);
    const offset = buf.readUInt32LE(p + 42);
    const name = buf.toString('utf8', p + 46, p + 46 + nameLen).replace(/\\/g, '/').replace(/^\/+/, '');
    entries.set(name.toLowerCase(), { method, compSize, size, offset });
    p += 46 + nameLen + extraLen + commentLen;
  }
  return {
    has: name => entries.has(String(name).toLowerCase()),
    text(name) {
      const e = entries.get(String(name).toLowerCase());
      if (!e) return null;
      if (e.size > MAX_PART_BYTES || e.compSize === 0xffffffff) throw new Error('part too large');
      if (buf.readUInt32LE(e.offset) !== 0x04034b50) throw new Error('corrupt zip entry');
      const start = e.offset + 30 + buf.readUInt16LE(e.offset + 26) + buf.readUInt16LE(e.offset + 28);
      const raw = buf.subarray(start, start + e.compSize);
      let out;
      if (e.method === 0) out = raw;
      else if (e.method === 8) out = zlib.inflateRawSync(raw, { maxOutputLength: MAX_PART_BYTES });
      else throw new Error('unsupported zip compression');
      let s = out.toString('utf8');
      if (s.charCodeAt(0) === 0xfeff) s = s.slice(1);
      return s;
    },
  };
}

/* ── XML helpers (prefix-agnostic) ────────────────────────────────────────── */
const NS = '(?:[A-Za-z_][\\w.-]*:)?';
const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const unescapeXml = s => String(s)
  .replace(/&(#x[0-9a-fA-F]+|#\d+|\w+);/g, (m, e) => {
    if (e[0] === '#') {
      const code = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return Number.isFinite(code) && code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : '';
    }
    return ENT[e] !== undefined ? ENT[e] : m;
  })
  .replace(/_x([0-9A-Fa-f]{4})_/g, (m, h) => String.fromCharCode(parseInt(h, 16)));   // Excel's escaped control characters

/** Read one attribute from an element's attribute text, ignoring any namespace prefix. */
function attr(attrs, name) {
  const m = new RegExp(`(?:^|\\s)${NS}${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(attrs);
  return m ? unescapeXml(m[1] !== undefined ? m[1] : m[2]) : null;
}

/** Concatenate the <t> runs of a string item, skipping phonetic guides. */
function textRuns(xml) {
  const body = xml.replace(new RegExp(`<${NS}rPh\\b[\\s\\S]*?</${NS}rPh>`, 'g'), '');
  const re = new RegExp(`<${NS}t\\b[^>]*?(?:/>|>([\\s\\S]*?)</${NS}t>)`, 'g');
  let out = '', m;
  while ((m = re.exec(body))) out += m[1] === undefined ? '' : unescapeXml(m[1]);
  return out;
}

/* ── Styles: which cell formats are dates or percentages ──────────────────── */
const BUILTIN_DATE = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58]);
const isDateCode = code => /[dmyhs]/i.test(String(code).replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '').replace(/\\./g, ''))
  && !/^general$/i.test(code);

function readStyles(xml) {
  const kinds = [];
  if (!xml) return kinds;
  const custom = new Map();
  const nf = new RegExp(`<${NS}numFmt\\b([^>]*)>`, 'g');
  let m;
  while ((m = nf.exec(xml))) custom.set(parseInt(attr(m[1], 'numFmtId'), 10), attr(m[1], 'formatCode') || '');
  const block = new RegExp(`<${NS}cellXfs\\b[^>]*>([\\s\\S]*?)</${NS}cellXfs>`).exec(xml);
  if (!block) return kinds;
  const xf = new RegExp(`<${NS}xf\\b([^>]*)>`, 'g');
  while ((m = xf.exec(block[1]))) {
    const id = parseInt(attr(m[1], 'numFmtId') || '0', 10);
    const code = custom.get(id);
    if (code !== undefined) kinds.push(/%/.test(code) ? 'percent' : isDateCode(code) ? 'date' : '');
    else kinds.push(id === 9 || id === 10 ? 'percent' : BUILTIN_DATE.has(id) ? 'date' : '');
  }
  return kinds;
}

/* ── Cells ────────────────────────────────────────────────────────────────── */
function columnIndex(ref) {
  let n = 0;
  for (let i = 0; i < ref.length; i++) {
    const c = ref.charCodeAt(i);
    if (c >= 65 && c <= 90) n = n * 26 + (c - 64);
    else if (c >= 97 && c <= 122) n = n * 26 + (c - 96);
    else break;
  }
  return n - 1;
}

/** Excel serial date → Date (UTC). */
function serialToDate(serial, date1904) {
  const days = date1904 ? serial + 1462 : serial;
  const ms = Math.round((days - 25569) * 86400000);
  const d = new Date(ms);
  return isNaN(d) ? null : d;
}
const toPercent = n => `${Math.round(n * 1000) / 10}%`;

function readSheet(xml, shared, styleKinds, date1904, maxRows, maxCols) {
  const rows = [];
  const rowRe = new RegExp(`<${NS}row\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${NS}row>)`, 'g');
  const cellRe = new RegExp(`<${NS}c\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${NS}c>)`, 'g');
  const valRe = new RegExp(`<${NS}v\\b[^>]*>([\\s\\S]*?)</${NS}v>`);
  let rm;
  while ((rm = rowRe.exec(xml))) {
    if (rows.length >= maxRows) break;
    if (rm[2] === undefined) continue;
    const out = [];
    let next = 0, cm;
    cellRe.lastIndex = 0;
    while ((cm = cellRe.exec(rm[2]))) {
      const ref = attr(cm[1], 'r');
      const col = ref ? columnIndex(ref) : next;
      next = col + 1;
      if (col < 0 || col >= maxCols || cm[2] === undefined) continue;
      const type = attr(cm[1], 't') || 'n';
      const vm = valRe.exec(cm[2]);
      const raw = vm ? unescapeXml(vm[1]) : null;
      let value = null;
      if (type === 'inlineStr') value = textRuns(cm[2]).trim() || null;
      else if (raw === null || raw === '') value = null;
      else if (type === 's') { const s = shared[parseInt(raw, 10)]; value = s === undefined ? null : s.trim() || null; }
      else if (type === 'str') value = raw.trim() || null;
      else if (type === 'b') value = raw === '1' ? 'Yes' : 'No';
      else if (type === 'e') value = null;
      else if (type === 'd') { const d = new Date(raw); value = isNaN(d) ? raw : d; }
      else {
        const n = Number(raw);
        if (!Number.isFinite(n)) value = raw.trim() || null;
        else {
          const kind = styleKinds[parseInt(attr(cm[1], 's') || '-1', 10)] || '';
          value = kind === 'date' ? (serialToDate(n, date1904) || n) : kind === 'percent' ? toPercent(n) : n;
        }
      }
      while (out.length < col) out.push(null);
      out[col] = value;
    }
    if (out.some(v => v != null)) rows.push(out);
  }
  return rows;
}

/**
 * Read every visible worksheet.
 * → [{ name, rows: (string | number | Date | null)[][] }]
 */
function readXlsx(buffer, { maxRows = 5000, maxCols = 400 } = {}) {
  const zip = readZip(buffer);
  const workbook = zip.text('xl/workbook.xml');
  if (!workbook) throw new Error('workbook part missing');

  const rels = new Map();
  const relXml = zip.text('xl/_rels/workbook.xml.rels') || '';
  const relRe = new RegExp(`<${NS}Relationship\\b([^>]*)>`, 'g');
  let m;
  while ((m = relRe.exec(relXml))) {
    const target = attr(m[1], 'Target') || '';
    rels.set(attr(m[1], 'Id'), target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, ''));
  }

  const shared = [];
  const sstXml = zip.text('xl/sharedStrings.xml');
  if (sstXml) {
    const si = new RegExp(`<${NS}si\\b[^>]*?(?:/>|>([\\s\\S]*?)</${NS}si>)`, 'g');
    while ((m = si.exec(sstXml))) shared.push(m[1] === undefined ? '' : textRuns(m[1]));
  }

  const styleKinds = readStyles(zip.text('xl/styles.xml'));
  const date1904 = new RegExp(`<${NS}workbookPr\\b[^>]*\\bdate1904\\s*=\\s*["'](?:1|true)["']`).test(workbook);

  const sheets = [];
  const sheetRe = new RegExp(`<${NS}sheet\\b([^>]*)>`, 'g');
  let index = 0;
  while ((m = sheetRe.exec(workbook))) {
    index++;
    const state = attr(m[1], 'state');
    if (state && state !== 'visible') continue;
    const path = rels.get(attr(m[1], 'id')) || `xl/worksheets/sheet${index}.xml`;
    const xml = zip.text(path);
    if (!xml) continue;
    const rows = readSheet(xml, shared, styleKinds, date1904, maxRows, maxCols);
    if (rows.length) sheets.push({ name: attr(m[1], 'name') || `Sheet${index}`, rows });
  }
  return sheets;
}

module.exports = { readXlsx, readZip, unescapeXml, columnIndex, serialToDate };
