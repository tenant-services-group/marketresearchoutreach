'use strict';
/**
 * A small .xlsx writer for one formatted report sheet. No dependencies.
 *
 * It writes what a report needs and nothing more: a title block, a header row, body rows with
 * wrapped text and light banding, coloured status cells, web links, column widths, frozen
 * panes, a filter on the header, a logo, and a landscape print setup that repeats the header.
 *
 *   build({ sheetName, title, lines, columns, rows, logo, footer }) → Buffer
 *     title    the heading in the first row
 *     lines    up to a few lines of small text under it
 *     columns  [{ header, width }]                       width in characters
 *     rows     [[cell]]  a cell is a string, or { text, color } for a status cell (a filled
 *              cell with white text), or { text, link } for a web link
 *     logo     PNG bytes, placed at the top right (optional)
 *     footer   text printed at the bottom left of every page
 */
const zlib = require('zlib');

/* ── ZIP container ────────────────────────────────────────────────────────── */
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();
function crc32(buf) {
  let c = 0xFFFFFFFF;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}

/** files: [{ name, data: Buffer | string }] → a zip archive. */
function zip(files) {
  const parts = [], central = [];
  let offset = 0;
  for (const f of files) {
    const name = Buffer.from(f.name, 'utf8');
    const raw = Buffer.isBuffer(f.data) ? f.data : Buffer.from(String(f.data), 'utf8');
    const packed = zlib.deflateRawSync(raw, { level: 9 });
    const stored = packed.length < raw.length;
    const body = stored ? packed : raw;
    const crc = crc32(raw);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);                 // version needed
    local.writeUInt16LE(0x0800, 6);             // names are UTF-8
    local.writeUInt16LE(stored ? 8 : 0, 8);
    local.writeUInt16LE(0, 10);                 // time
    local.writeUInt16LE(0x21, 12);              // date: 1980-01-01
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(body.length, 18);
    local.writeUInt32LE(raw.length, 22);
    local.writeUInt16LE(name.length, 26);
    local.writeUInt16LE(0, 28);
    parts.push(local, name, body);

    const dir = Buffer.alloc(46);
    dir.writeUInt32LE(0x02014b50, 0);
    dir.writeUInt16LE(20, 4);
    dir.writeUInt16LE(20, 6);
    dir.writeUInt16LE(0x0800, 8);
    dir.writeUInt16LE(stored ? 8 : 0, 10);
    dir.writeUInt16LE(0, 12);
    dir.writeUInt16LE(0x21, 14);
    dir.writeUInt32LE(crc, 16);
    dir.writeUInt32LE(body.length, 20);
    dir.writeUInt32LE(raw.length, 24);
    dir.writeUInt16LE(name.length, 28);
    dir.writeUInt32LE(offset, 42);
    central.push(dir, name);
    offset += local.length + name.length + body.length;
  }
  const dirBytes = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(files.length, 8);
  end.writeUInt16LE(files.length, 10);
  end.writeUInt32LE(dirBytes.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat(parts.concat(dirBytes, end));
}

/* ── pieces of the workbook ───────────────────────────────────────────────── */
const esc = s => String(s == null ? '' : s)
  .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** 0 → A, 25 → Z, 26 → AA */
function colName(i) {
  let s = '';
  for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

const hex6 = c => { const m = /^#?([0-9a-f]{6})$/i.exec(String(c || '')); return m ? m[1].toUpperCase() : ''; };
/** White text on a dark fill, navy on a light one. */
function inkFor(hex) {
  const r = parseInt(hex.slice(0, 2), 16), g = parseInt(hex.slice(2, 4), 16), b = parseInt(hex.slice(4, 6), 16);
  return (0.299 * r + 0.587 * g + 0.114 * b) > 170 ? 'FF1D2F3A' : 'FFFFFFFF';
}

function pngSize(buf) {
  if (!buf || buf.length < 24 || buf.readUInt32BE(0) !== 0x89504E47) return null;
  return { w: buf.readUInt32BE(16), h: buf.readUInt32BE(20) };
}

const NAVY = 'FF074A75', ORANGE = 'FFF47D48', RULE = 'FFD5DCE1', BAND = 'FFF4F7F9', INK = 'FF1D2F3A', SOFT = 'FF5B6B75';
const HEAD_ROWS = 5;   // title, up to three lines, a gap; the header row follows

function build({ sheetName, title, lines, columns, rows, logo, footer }) {
  const cols = (columns || []).slice(0, 200);
  const body = rows || [];
  const headerRow = HEAD_ROWS + 1;
  const lastCol = colName(Math.max(0, cols.length - 1));
  const lastRow = headerRow + body.length;

  // Styles: the fixed ones first, then a pair (plain row, banded row is the same) per status colour.
  const colors = [];
  body.forEach(r => r.forEach(c => { const h = c && typeof c === 'object' ? hex6(c.color) : ''; if (h && !colors.includes(h)) colors.push(h); }));
  const FIXED_FONTS = 6, FIXED_FILLS = 4, FIXED_XFS = 8;
  const fonts = [
    `<font><sz val="10"/><color rgb="${INK}"/><name val="Calibri"/><family val="2"/></font>`,
    `<font><b/><sz val="18"/><color rgb="${NAVY}"/><name val="Calibri"/><family val="2"/></font>`,
    `<font><sz val="10"/><color rgb="${SOFT}"/><name val="Calibri"/><family val="2"/></font>`,
    `<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>`,
    `<font><u/><sz val="10"/><color rgb="${NAVY}"/><name val="Calibri"/><family val="2"/></font>`,
    `<font><b/><sz val="10"/><color rgb="${NAVY}"/><name val="Calibri"/><family val="2"/></font>`,
  ].concat(colors.map(h => `<font><b/><sz val="10"/><color rgb="${inkFor(h)}"/><name val="Calibri"/><family val="2"/></font>`));
  const fills = [
    '<fill><patternFill patternType="none"/></fill>',
    '<fill><patternFill patternType="gray125"/></fill>',
    `<fill><patternFill patternType="solid"><fgColor rgb="${NAVY}"/><bgColor indexed="64"/></patternFill></fill>`,
    `<fill><patternFill patternType="solid"><fgColor rgb="${BAND}"/><bgColor indexed="64"/></patternFill></fill>`,
  ].concat(colors.map(h => `<fill><patternFill patternType="solid"><fgColor rgb="FF${h}"/><bgColor indexed="64"/></patternFill></fill>`));
  const side = c => `<left style="thin"><color rgb="${c}"/></left><right style="thin"><color rgb="${c}"/></right><top style="thin"><color rgb="${c}"/></top><bottom style="thin"><color rgb="${c}"/></bottom><diagonal/>`;
  const borders = [
    '<border><left/><right/><top/><bottom/><diagonal/></border>',
    `<border>${side(RULE)}</border>`,
    `<border><left/><right/><top/><bottom style="medium"><color rgb="${ORANGE}"/></bottom><diagonal/></border>`,
    `<border><left style="thin"><color rgb="FFFFFFFF"/></left><right style="thin"><color rgb="FFFFFFFF"/></right><top/><bottom style="medium"><color rgb="${ORANGE}"/></bottom><diagonal/></border>`,
  ];
  const xf = (font, fill, border, align) => `<xf numFmtId="0" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">${align}</xf>`;
  const TOP = '<alignment vertical="top" wrapText="1"/>';
  const xfs = [
    xf(0, 0, 0, '<alignment vertical="top"/>'),                                   // 0 plain
    xf(1, 0, 0, '<alignment vertical="center"/>'),                                // 1 title
    xf(2, 0, 0, '<alignment vertical="center"/>'),                                // 2 small line
    xf(3, 2, 3, '<alignment horizontal="left" vertical="center" wrapText="1"/>'), // 3 header
    xf(0, 0, 1, TOP),                                                             // 4 body
    xf(0, 3, 1, TOP),                                                             // 5 body, banded
    xf(4, 0, 1, TOP),                                                             // 6 link
    xf(4, 3, 1, TOP),                                                             // 7 link, banded
  ].concat(colors.map((h, i) => xf(FIXED_FONTS + i, FIXED_FILLS + i, 1, '<alignment horizontal="center" vertical="center" wrapText="1"/>')));
  // The first column of the body (the address) is bold navy.
  xfs.push(xf(5, 0, 1, TOP), xf(5, 3, 1, TOP));
  const FIRST = FIXED_XFS + colors.length;

  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="${fonts.length}">${fonts.join('')}</fonts>
<fills count="${fills.length}">${fills.join('')}</fills>
<borders count="${borders.length}">${borders.join('')}</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

  // The sheet.
  const text = (ref, s, value) => (value === '' || value == null) ? `<c r="${ref}" s="${s}"/>` : `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${esc(value)}</t></is></c>`;
  const out = [];
  const small = (lines || []).slice(0, 3);
  out.push(`<row r="1" ht="30" customHeight="1">${text('A1', 1, title || '')}</row>`);
  for (let i = 0; i < 3; i++) out.push(`<row r="${i + 2}" ht="15" customHeight="1">${text('A' + (i + 2), 2, small[i] || '')}</row>`);
  out.push(`<row r="${HEAD_ROWS}" ht="8" customHeight="1"/>`);
  out.push(`<row r="${headerRow}" ht="30" customHeight="1">${cols.map((c, i) => text(colName(i) + headerRow, 3, c.header)).join('')}</row>`);

  const links = [];
  body.forEach((r, n) => {
    const row = headerRow + 1 + n, banded = n % 2 === 1;
    const cells = cols.map((c, i) => {
      const ref = colName(i) + row;
      const cell = r[i];
      if (cell && typeof cell === 'object') {
        const h = hex6(cell.color);
        if (h && cell.text) return text(ref, FIXED_XFS + colors.indexOf(h), cell.text);
        if (cell.link && /^https?:\/\//i.test(cell.link) && links.length < 2000) {
          links.push({ ref, url: cell.link });
          return text(ref, banded ? 7 : 6, cell.text || cell.link);
        }
        return text(ref, banded ? 5 : 4, cell.text || '');
      }
      return text(ref, i === 0 ? FIRST + (banded ? 1 : 0) : (banded ? 5 : 4), String(cell == null ? '' : cell).slice(0, 32000));
    });
    out.push(`<row r="${row}">${cells.join('')}</row>`);
  });

  const widths = cols.map((c, i) => `<col min="${i + 1}" max="${i + 1}" width="${Math.max(6, Math.min(80, Number(c.width) || 16))}" customWidth="1"/>`).join('');
  const size = pngSize(logo);
  const sheet = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
<dimension ref="A1:${lastCol}${lastRow}"/>
<sheetViews><sheetView showGridLines="0" workbookViewId="0"><pane xSplit="1" ySplit="${headerRow}" topLeftCell="B${headerRow + 1}" activePane="bottomRight" state="frozen"/><selection pane="bottomRight" activeCell="B${headerRow + 1}" sqref="B${headerRow + 1}"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<cols>${widths}</cols>
<sheetData>${out.join('')}</sheetData>
<autoFilter ref="A${headerRow}:${lastCol}${lastRow}"/>
${links.length ? `<hyperlinks>${links.map((l, i) => `<hyperlink ref="${l.ref}" r:id="rIdL${i + 1}"/>`).join('')}</hyperlinks>` : ''}
<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.6" header="0.3" footer="0.3"/>
<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>
<headerFooter><oddFooter>&amp;L&amp;8${esc(footer || '')}&amp;R&amp;8Page &amp;P of &amp;N</oddFooter></headerFooter>
${size ? '<drawing r:id="rIdD1"/>' : ''}
</worksheet>`;

  const sheetRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
${size ? '<Relationship Id="rIdD1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>' : ''}
${links.map((l, i) => `<Relationship Id="rIdL${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${esc(l.url)}" TargetMode="External"/>`).join('')}
</Relationships>`;

  const name = esc(String(sheetName || 'Report').replace(/[\[\]:*?\/\\]/g, ' ').slice(0, 31) || 'Report');
  const workbook = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="${name}" sheetId="1" r:id="rId1"/></sheets>
<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'${name.replace(/'/g, "''")}'!$A$${headerRow}:$${lastCol}$${lastRow}</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">'${name.replace(/'/g, "''")}'!$${headerRow}:$${headerRow}</definedName></definedNames>
</workbook>`;

  const files = [
    { name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
${size ? '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' : ''}
</Types>` },
    { name: '_rels/.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
    { name: 'xl/workbook.xml', data: workbook },
    { name: 'xl/_rels/workbook.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` },
    { name: 'xl/styles.xml', data: styles },
    { name: 'xl/worksheets/sheet1.xml', data: sheet },
    { name: 'xl/worksheets/_rels/sheet1.xml.rels', data: sheetRels },
  ];

  if (size) {
    // The logo sits in the top right corner, over the title rows, 40 points tall.
    const EMU = 12700, heightPt = 40;
    const cy = heightPt * EMU, cx = Math.round(cy * size.w / size.h);
    // Start far enough left of the last column's right edge for the picture to end there.
    let col = cols.length - 1, need = cx / EMU, off = 0;
    for (; col >= 0; col--) {
      const wPt = (Math.max(6, Math.min(80, Number(cols[col].width) || 16)) * 7 + 5) * 0.75;   // characters → points, near enough
      if (wPt >= need) { off = Math.round((wPt - need) * EMU); break; }
      need -= wPt;
    }
    if (col < 0) { col = 0; off = 0; }
    files.push({ name: 'xl/drawings/drawing1.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<xdr:oneCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>${off}</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>${4 * EMU}</xdr:rowOff></xdr:from><xdr:ext cx="${cx}" cy="${cy}"/>
<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo" descr="TENANT SERVICES GROUP"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>
<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>
</xdr:wsDr>` });
    files.push({ name: 'xl/drawings/_rels/drawing1.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>` });
    files.push({ name: 'xl/media/image1.png', data: logo });
  }
  return zip(files);
}

module.exports = { build, zip, crc32, colName };
