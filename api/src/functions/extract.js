'use strict';
/**
 * The report reader: any PDF, image or spreadsheet → outreach rows (signed-in TSG users only).
 *
 * This is the "Read any report with AI" source in step 1. The layout-based PDF reader and the
 * Excel upload beside it run in the browser and never call these routes.
 *
 * Documents — PDF and images, digital or scanned:
 *   POST /api/extract/start            raw file body → { opId, key? }  (starts OCR); with x-keep-text: 1,
 *                                      a file read before → { status: 'succeeded', sections[], kept }
 *   GET  /api/extract/result/{opId}?k= → running | failed | sections[] (the browser polls; k: the key)
 *   POST /api/extract/map              { text, fileName } → rows for one section
 *
 * Spreadsheets — .xlsx / .xlsm / .csv:
 *   POST /api/extract/sheet            { fileName, data(base64) } → rows
 *
 * A row is { row: the nine columns Outreach shows, data: everything else under the Market Survey
 * tool's field keys, extra: spreadsheet columns that matched no field, page }.
 *
 * Uploaded files are processed in memory and never written to storage. Each step is its own
 * short request because Static Web Apps API calls are capped at 45 seconds. The text read from a
 * reply's attachment (x-keep-text: 1) is kept by the file's fingerprint, so the same file is not
 * read twice (shared/doctext.js); a report's is not.
 *
 * The reading itself (docintel.js, openai.js, chunker.js, sheet.js, xlsx.js, mapping.js, costar.js)
 * is the Market Survey tool's code, unchanged, so both tools read a file the same way.
 */
const { app } = require('@azure/functions');
const config = require('../shared/config');
const docintel = require('../shared/docintel');
const openai = require('../shared/openai');
const usage = require('../shared/usage');
const doctext = require('../shared/doctext');
const sheet = require('../shared/sheet');
const mapping = require('../shared/mapping');
const costar = require('../shared/costar');
const extractmap = require('../shared/extractmap');
const { FIELDS } = require('../shared/fields');
const { chunkPages } = require('../shared/chunker');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle, readBody, readJson } = require('../shared/http');
const { sanitizeFilename, sanitizeText, fileExtension } = require('../shared/validate');

const headerFileName = request => {
  let raw = request.headers.get('x-file-name') || '';
  try { raw = decodeURIComponent(raw); } catch (e) { /* keep raw */ }
  return sanitizeFilename(raw);
};

/** Confirm the bytes are what the extension claims — never trust the name alone. */
function sniffDocument(buf, ext) {
  const head = buf.subarray(0, 12);
  const ascii = head.toString('latin1');
  switch (ext) {
    case 'pdf': return buf.subarray(0, 1024).includes('%PDF-');
    case 'jpg': case 'jpeg': return head[0] === 0xff && head[1] === 0xd8;
    case 'png': return head[0] === 0x89 && ascii.slice(1, 4) === 'PNG';
    case 'tif': case 'tiff': return ascii.startsWith('II*\u0000') || ascii.startsWith('MM\u0000*');
    case 'bmp': return ascii.startsWith('BM');
    case 'heif': return ascii.slice(4, 8) === 'ftyp';
    default: return false;
  }
}

/* ── Documents ────────────────────────────────────────────────────────────── */
app.http('extractStart', {
  route: 'extract/start',
  methods: ['POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const fileName = headerFileName(request);
    const ext = fileExtension(fileName);
    if (!config.limits.documentExtensions.includes(ext)) {
      throw new HttpError(415, `"${fileName}": attach a PDF, image, Excel, or CSV file.`);
    }
    if (!docintel.isConfigured()) throw new HttpError(503, 'The report reader is not set up yet.', 'DOCINTEL_* settings are missing.');
    if (!openai.isConfigured()) throw new HttpError(503, 'The report reader is not set up yet.', 'AZURE_OPENAI_* settings are missing.');
    const keep = request.headers.get('x-keep-text') === '1';
    const buf = await readBody(request, config.limits.maxUploadBytes);
    if (!sniffDocument(buf, ext)) throw new HttpError(415, `"${fileName}" is not a valid .${ext} file.`);
    // A reply's attachment read before: what was read then is the answer, and no page is counted.
    const kept = keep ? await doctext.get(buf) : null;
    if (kept) {
      const today = await usage.read(user.id);
      return json(200, {
        ok: true, status: 'succeeded', kept: true,
        sections: chunkPages(kept.filter(p => p.text), config.limits.maxMapChars),
        pageCount: kept.length, pageCap: config.limits.maxPagesPerFile,
        pagesUsedToday: today.pages, dailyLimit: config.limits.dailyPagesPerUser,
      });
    }
    const quota = await usage.assertWithinLimit(user.id);
    const opId = await docintel.start(buf, { multiPage: ext === 'pdf' || ext === 'tif' || ext === 'tiff' });
    return json(202, { ok: true, opId, key: keep ? doctext.token(buf, opId) : undefined, pagesUsedToday: quota.used, dailyLimit: quota.limit });
  }),
});

app.http('extractResult', {
  route: 'extract/result/{opId}',
  methods: ['GET'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const opId = String(request.params.opId || '').toLowerCase();
    const r = await docintel.result(opId);
    if (r.status === 'running') return json(200, { ok: true, status: 'running' });
    if (r.status === 'failed') {
      return json(200, { ok: true, status: 'failed', error: r.message, debug: config.debug ? r.detail : undefined });
    }
    const used = await usage.record(user.id, opId, r.pages.length);
    // A reply's attachment: what was read is kept by the file's fingerprint, for the next time.
    const fp = doctext.fromToken(opId, request.query && request.query.get ? request.query.get('k') : '');
    if (fp) await doctext.put(fp, r.pages);
    return json(200, {
      ok: true,
      status: 'succeeded',
      sections: chunkPages(r.pages.filter(p => p.text), config.limits.maxMapChars),
      pageCount: r.pages.length,
      pageCap: config.limits.maxPagesPerFile,
      pagesUsedToday: used,
    });
  }),
});

app.http('extractMap', {
  route: 'extract/map',
  methods: ['POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    await requireUser(request);
    const body = await readJson(request, 1024 * 1024);
    const text = String(body.text || '').replace(/\u0000/g, '').trim();
    if (!text) return json(200, { ok: true, rows: [] });
    if (text.length > config.limits.maxMapChars + 2000) throw new HttpError(413, 'This section is too long to map in one pass.');
    const fileName = sanitizeFilename(body.fileName);
    const prompt = extractmap.documentPrompt({ fileName, text });
    const raw = await openai.completeJson({
      system: prompt.system,
      user: prompt.user,
      schemaName: 'outreach_properties',
      schema: extractmap.documentSchema(),
    });
    return json(200, { ok: true, rows: extractmap.cleanDocument(raw) });
  }),
});

/* ── Spreadsheets ─────────────────────────────────────────────────────────── */
app.http('extractSheet', {
  route: 'extract/sheet',
  methods: ['POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    await requireUser(request);
    // base64 inflates by a third; keep the whole request under the 30 MB platform cap.
    const body = await readJson(request, Math.min(config.limits.maxUploadBytes * 1.4, 28 * 1024 * 1024));
    const fileName = sanitizeFilename(body.fileName);
    const ext = fileExtension(fileName);
    const buf = Buffer.from(String(body.data || ''), 'base64');
    if (!buf.length) throw new HttpError(400, 'The file is empty.');

    let sheets;
    if (ext === 'csv') sheets = sheet.readCsv(buf);
    else if (config.limits.sheetExtensions.includes(ext)) {
      if (buf[0] !== 0x50 || buf[1] !== 0x4b) throw new HttpError(415, `"${fileName}" is not a valid Excel workbook. Save it as .xlsx and try again.`);
      sheets = await sheet.readWorkbook(buf);
    } else if (ext === 'xls') {
      throw new HttpError(415, 'Legacy .xls files are not supported. Open it in Excel, save as .xlsx, and attach that.');
    } else {
      throw new HttpError(415, `"${fileName}": attach a PDF, image, Excel, or CSV file.`);
    }

    // The header row is the one whose titles look most like a property list, on whichever sheet holds it.
    const table = sheet.findTable(sheets, [
      { key: 'name', label: 'Property Name' }, { key: 'address', label: 'Address' },
    ].concat(FIELDS));
    if (!table || !table.rows.length) throw new HttpError(422, 'No table of properties was found in this spreadsheet.');
    const sheetName = sanitizeText(table.sheetName, 80);
    const titles = cols => cols.map(c => sanitizeText(c, 80));

    // A recognised CoStar export is mapped by column title with the survey tool's fixed rules — no AI involved.
    if (costar.isCoStarExport(table.headers)) {
      const r = extractmap.costarRows(table, config.survey.maxProps);
      return json(200, {
        ok: true, rows: r.rows, skipped: r.skipped, sheet: sheetName, method: 'costar',
        matched: r.matched.map(m => ({ key: m.key, label: m.label, columns: titles(m.columns) })),
      });
    }

    // Rules first; AI refines when it is set up. Rows are then copied as written — no value is generated.
    const byRule = extractmap.matchSheetByRule(table.headers);
    let columns = byRule;
    let method = 'rules';
    let aiError;
    if (openai.isConfigured()) {
      try {
        const prompt = mapping.columnPrompt({
          fields: extractmap.SHEET_FIELDS, industry: 'any', headers: table.headers, samples: table.rows.slice(0, 4),
        });
        const raw = await openai.completeJson({
          system: prompt.system,
          user: prompt.user,
          schemaName: 'column_mapping',
          schema: mapping.columnSchema(extractmap.SHEET_FIELDS),
        });
        const byAi = mapping.cleanColumnMapping(raw, extractmap.SHEET_FIELDS, table.headers.length);
        if (Object.keys(byAi).length) {
          // Fields the AI left open fall back to a rule match, unless that column is already taken.
          const taken = new Set(Object.values(byAi).flat());
          for (const [key, cols] of Object.entries(byRule)) {
            if (!byAi[key] && !cols.some(c => taken.has(c))) byAi[key] = cols;
          }
          columns = byAi;
          method = 'ai';
        }
      } catch (err) {
        aiError = String((err && (err.detail || err.message)) || err).slice(0, 300);
      }
    }

    const { rows, skipped } = extractmap.sheetRows(table, columns, config.survey.maxProps);
    return json(200, {
      ok: true, rows, skipped, sheet: sheetName, method,
      matched: extractmap.SHEET_FIELDS.filter(f => columns[f.key]).map(f => ({
        key: f.key, label: f.label, columns: titles(columns[f.key].map(i => table.headers[i])),
      })),
      debug: config.debug ? { aiError, headers: table.headers.slice(0, 60) } : undefined,
    });
  }),
});
