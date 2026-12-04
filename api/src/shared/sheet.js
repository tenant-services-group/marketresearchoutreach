'use strict';
/**
 * Spreadsheet reading (.xlsx / .xlsm via the built-in reader in xlsx.js, .csv here).
 * Produces plain rows of string | number | Date | null, then locates the
 * header row so columns can be matched to survey fields.
 */
const { readXlsx } = require('./xlsx');
const config = require('./config');
const { HttpError } = require('./http');
const { matchColumnsByRule } = require('./mapping');

function readWorkbook(buffer) {
  try {
    return readXlsx(buffer, { maxRows: config.limits.maxSheetRows + 60, maxCols: config.limits.maxSheetCols });
  } catch (e) {
    throw new HttpError(422, 'This spreadsheet could not be opened. Save it as .xlsx or .csv and try again.', String(e && e.message));
  }
}

/** RFC 4180 CSV → rows. Numbers stay as text; normalization handles them. */
function readCsv(buffer) {
  let text = buffer.toString('utf8');
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const delim = (text.split('\n', 1)[0].match(/\t/g) || []).length > (text.split('\n', 1)[0].match(/,/g) || []).length ? '\t' : ',';
  const rows = [];
  let row = [], cell = '', quoted = false;
  const endCell = () => { row.push(cell.trim() || null); cell = ''; };
  const endRow = () => { endCell(); if (row.some(v => v != null)) rows.push(row); row = []; };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') { cell += '"'; i++; } else quoted = false;
      } else cell += ch;
    } else if (ch === '"' && cell === '') quoted = true;
    else if (ch === delim) endCell();
    else if (ch === '\n') { endRow(); if (rows.length >= config.limits.maxSheetRows + 60) break; }
    else if (ch !== '\r') cell += ch;
  }
  if (cell !== '' || row.length) endRow();
  return rows.length ? [{ name: 'CSV', rows }] : [];
}

/**
 * Pick the sheet and header row that look most like a listing table.
 * Score = recognized column names (weighted) + count of text cells.
 */
function findTable(sheets, fields) {
  let best = null;
  for (const sheet of sheets) {
    const scan = Math.min(sheet.rows.length - 1, 30);
    for (let r = 0; r < scan; r++) {
      const row = sheet.rows[r];
      const texts = row.filter(v => typeof v === 'string').length;
      if (texts < 2) continue;
      const headers = row.map(v => (v == null ? '' : String(v)));
      const hits = Object.keys(matchColumnsByRule(headers, fields)).length;
      const score = hits * 5 + texts - r * 0.1;
      if (!best || score > best.score) best = { score, hits, sheet, headerRow: r, headers };
    }
  }
  if (!best) return null;
  const data = best.sheet.rows.slice(best.headerRow + 1)
    .filter(row => row.some(v => v != null))
    .slice(0, config.limits.maxSheetRows);
  // "% Leased" / "Percent Leased" columns hold bare numbers: fractions (0.81) in some exports,
  // whole percents (4.94, 100) in others. Either way show them as percentages.
  best.headers.forEach((h, c) => {
    if (!/%|percent|\bpct\b/i.test(h)) return;
    const nums = data.map(r => r[c]).filter(v => typeof v === 'number');
    if (!nums.length || nums.some(n => n < 0 || n > 100)) return;
    const fractions = nums.every(n => n <= 1) && nums.some(n => n > 0);
    data.forEach(r => {
      if (typeof r[c] === 'number') r[c] = fractions ? `${Math.round(r[c] * 1000) / 10}%` : `${Math.round(r[c] * 100) / 100}%`;
    });
  });
  return { sheetName: best.sheet.name, headers: best.headers, rows: data };
}

module.exports = { readWorkbook, readCsv, findTable };
