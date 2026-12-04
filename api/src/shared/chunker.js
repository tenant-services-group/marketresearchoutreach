'use strict';
/**
 * Split OCR output into sections small enough for one fast AI mapping call.
 *
 * Reports often carry long availability tables. A section never breaks in the
 * middle of a table row, and every section that starts after a table began
 * carries that table's column headers, so values keep their meaning.
 */

const cellsOf = row => {
  const out = [];
  const re = /<t[hd][^>]*>([\s\S]*?)<\/t[hd]>/gi;
  let m;
  while ((m = re.exec(row))) out.push(m[1].replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim());
  return out;
};

/** pages: [{ n, text }] → [{ pages:[n…], text }] */
function chunkPages(pages, maxChars) {
  const chunks = [];
  let cur = null;
  let header = '';          // column headers of the most recent table
  let headerCount = 0;
  let inTable = false;
  let page = null;

  const context = () => (header ? `[Column headers of the preceding table, for any table below that continues it: ${header}]\n` : '');
  const open = () => {
    cur = { pages: [], text: '' };
    if (chunks.length || inTable) cur.text += context();
    if (page != null) cur.text += `=== Page ${page} ===\n`;
    if (inTable) cur.text += '<table>\n';
    cur.base = cur.text.length;
  };
  const close = () => {
    if (!cur) return;
    if (cur.text.length > cur.base) {
      if (inTable) cur.text += '</table>\n';
      chunks.push({ pages: cur.pages, text: cur.text.trim() });
    }
    cur = null;
  };
  const add = unit => {
    if (!cur) open();
    if (cur.text.length > cur.base && cur.text.length + unit.length > maxChars) { close(); open(); }
    // A single oversized unit is hard-split so no request exceeds the limit.
    while (unit.length > maxChars) {
      cur.text += unit.slice(0, maxChars) + '\n';
      if (page != null && !cur.pages.includes(page)) cur.pages.push(page);
      unit = unit.slice(maxChars);
      close(); open();
    }
    cur.text += unit;
    if (page != null && !cur.pages.includes(page)) cur.pages.push(page);
  };

  for (const p of pages) {
    page = p.n;
    inTable = false;
    const lines = String(p.text || '').split('\n');
    if (cur) add(`=== Page ${page} ===\n`); else open();   // open() writes the page marker itself
    let row = null;          // lines of the table row being collected
    let rowIndex = 0;
    for (const line of lines) {
      if (row) {
        row.push(line);
        if (/<\/tr>/i.test(line)) {
          const text = row.join('\n') + '\n';
          row = null;
          if (rowIndex === 0) {
            const cells = cellsOf(text);
            const isHeader = /<th[\s>]/i.test(text);
            // A header-less first row with the same width continues the previous table.
            if (isHeader || !header || cells.length !== headerCount) {
              header = cells.join(' | ').slice(0, 700);
              headerCount = cells.length;
            }
          }
          rowIndex++;
          add(text);
        }
        continue;
      }
      if (/<table[\s>]/i.test(line)) {
        add(line + '\n');
        inTable = true;
        rowIndex = 0;
        continue;
      }
      if (/<\/table>/i.test(line)) {
        add(line + '\n');
        inTable = false;
        continue;
      }
      if (inTable && /<tr[\s>]/i.test(line)) {
        row = [line];
        if (/<\/tr>/i.test(line)) {
          const text = line + '\n';
          row = null;
          if (rowIndex === 0) {
            const cells = cellsOf(text);
            if (/<th[\s>]/i.test(text) || !header || cells.length !== headerCount) {
              header = cells.join(' | ').slice(0, 700);
              headerCount = cells.length;
            }
          }
          rowIndex++;
          add(text);
        }
        continue;
      }
      add(line + '\n');
    }
    if (row) add(row.join('\n') + '\n');
    if (inTable) { add('</table>\n'); inTable = false; }
  }
  inTable = false;
  close();
  return chunks;
}

module.exports = { chunkPages };
