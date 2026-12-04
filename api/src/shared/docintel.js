'use strict';
/**
 * Azure AI Document Intelligence (OCR + layout). Reads PDFs and images —
 * digital or scanned — and returns page-by-page Markdown with tables intact.
 *
 * The analyze call is asynchronous: start() returns an operation ID and
 * result() is polled by the browser, so no single request outlives the
 * 45-second Static Web Apps API limit.
 */
const config = require('./config');
const { HttpError } = require('./http');

const RESULT_ID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

function requireConfigured() {
  const c = config.docintel;
  if (!c.endpoint || !c.key) {
    throw new HttpError(503, 'Document reading is not configured.', 'DOCINTEL_ENDPOINT / DOCINTEL_KEY are missing.');
  }
  return c;
}

const base = c => `${c.endpoint}/documentintelligence/documentModels/${encodeURIComponent(c.model)}`;

async function errorDetail(res) {
  try {
    const body = await res.json();
    const e = body.error || {};
    const inner = e.innererror || {};
    return { code: inner.code || e.code || '', message: inner.message || e.message || '' };
  } catch (e) {
    return { code: '', message: '' };
  }
}

/** Submit a document. Returns the operation (result) ID. */
async function start(buffer, { multiPage }) {
  const c = requireConfigured();
  // utf16CodeUnit makes page span offsets line up with JavaScript string indexes.
  const qs = new URLSearchParams({ 'api-version': c.apiVersion, outputContentFormat: 'markdown', stringIndexType: 'utf16CodeUnit' });
  if (multiPage) qs.set('pages', `1-${config.limits.maxPagesPerFile}`);
  const send = withFigures => fetch(`${base(c)}:analyze?${qs}${withFigures ? '&output=figures' : ''}`, {
    method: 'POST',
    headers: { 'Ocp-Apim-Subscription-Key': c.key, 'Content-Type': 'application/octet-stream' },
    body: buffer,
    signal: AbortSignal.timeout(40000),
  });
  // Pictures on each page are asked for too, so a building photo can come in with its property.
  // A service version that does not offer them refuses the request: it is then sent without.
  let res = await send(true);
  if (res.status === 400) res = await send(false);
  if (res.status !== 202) {
    const d = await errorDetail(res);
    const detail = `Document Intelligence ${res.status} ${d.code}: ${d.message}`;
    if (res.status === 400) {
      throw new HttpError(422, 'This file could not be read. It may be password-protected, corrupted, or an unsupported format.', detail);
    }
    if (res.status === 429) throw new HttpError(429, 'The document reader is busy. Try again in a minute.', detail);
    throw new HttpError(502, 'The document reader is unavailable.', detail);
  }
  const loc = res.headers.get('operation-location') || '';
  const m = /analyzeResults\/([^/?]+)/i.exec(loc);
  if (!m || !RESULT_ID_RE.test(m[1])) throw new HttpError(502, 'The document reader returned an unexpected response.', `Operation-Location: ${loc}`);
  return m[1].toLowerCase();
}

/**
 * Check an operation once.
 * → { status:'running' } | { status:'failed', message } | { status:'succeeded', pages:[{ n, text }] }
 */
async function result(opId) {
  const c = requireConfigured();
  if (!RESULT_ID_RE.test(opId)) throw new HttpError(400, 'Invalid operation ID.');
  const res = await fetch(`${base(c)}/analyzeResults/${opId}?api-version=${encodeURIComponent(c.apiVersion)}`, {
    headers: { 'Ocp-Apim-Subscription-Key': c.key },
    signal: AbortSignal.timeout(30000),
  });
  if (res.status === 404) throw new HttpError(404, 'This import has expired. Attach the file again.');
  if (!res.ok) {
    const d = await errorDetail(res);
    throw new HttpError(502, 'The document reader is unavailable.', `Document Intelligence ${res.status} ${d.code}: ${d.message}`);
  }
  const body = await res.json();
  const status = String(body.status || '').toLowerCase();
  if (status === 'notstarted' || status === 'running') return { status: 'running' };
  if (status !== 'succeeded') {
    const e = body.error || {};
    return { status: 'failed', message: 'This file could not be read.', detail: `${e.code || ''} ${e.message || ''}`.trim() };
  }
  return { status: 'succeeded', pages: splitPages(body.analyzeResult || {}), figures: pickFigures(body.analyzeResult || {}) };
}

/**
 * The picture most likely to be the building photo on each page: the largest one that is not a
 * logo, an icon or something in the footer. → [{ id, page }]
 */
function pickFigures(ar) {
  const pages = new Map((Array.isArray(ar.pages) ? ar.pages : []).map(p => [p.pageNumber, p]));
  const best = new Map();
  for (const f of Array.isArray(ar.figures) ? ar.figures : []) {
    const id = String((f && f.id) || '');
    const br = f && Array.isArray(f.boundingRegions) ? f.boundingRegions[0] : null;
    if (!FIGURE_ID_RE.test(id) || !br || !Array.isArray(br.polygon) || br.polygon.length < 8) continue;
    const pg = pages.get(br.pageNumber);
    if (!pg || !(pg.width > 0) || !(pg.height > 0)) continue;
    const xs = br.polygon.filter((_, i) => i % 2 === 0), ys = br.polygon.filter((_, i) => i % 2 === 1);
    const w = (Math.max(...xs) - Math.min(...xs)) / pg.width, h = (Math.max(...ys) - Math.min(...ys)) / pg.height;
    const middle = (Math.max(...ys) + Math.min(...ys)) / 2 / pg.height;
    if (w < 0.2 || h < 0.12 || middle > 0.85) continue;
    const have = best.get(br.pageNumber);
    if (!have || w * h > have.area) best.set(br.pageNumber, { id, page: br.pageNumber, area: w * h });
  }
  return Array.from(best.values()).map(({ id, page }) => ({ id, page }));
}

const FIGURE_ID_RE = /^\d{1,4}\.\d{1,4}$/;

/** One picture from a finished analysis, as image bytes; null when the service has none to give. */
async function figure(opId, figureId) {
  const c = requireConfigured();
  if (!RESULT_ID_RE.test(opId) || !FIGURE_ID_RE.test(figureId)) return null;
  const res = await fetch(`${base(c)}/analyzeResults/${opId}/figures/${figureId}?api-version=${encodeURIComponent(c.apiVersion)}`, {
    headers: { 'Ocp-Apim-Subscription-Key': c.key },
    signal: AbortSignal.timeout(20000),
  });
  if (!res.ok) return null;
  const buf = Buffer.from(await res.arrayBuffer());
  const png = buf.length > 8 && buf[0] === 0x89 && buf[1] === 0x50, jpg = buf.length > 2 && buf[0] === 0xff && buf[1] === 0xd8;
  return png || jpg ? { buffer: buf, contentType: png ? 'image/png' : 'image/jpeg' } : null;
}

/** Slice the top-level content into per-page text using each page's spans. */
function splitPages(ar) {
  const content = String(ar.content || '');
  const pages = Array.isArray(ar.pages) ? ar.pages : [];
  if (!pages.length) return content.trim() ? [{ n: 1, text: content.trim() }] : [];
  const out = pages.map((p, i) => {
    const text = (p.spans || []).map(s => content.substr(s.offset, s.length)).join('\n').trim();
    return { n: Number.isInteger(p.pageNumber) ? p.pageNumber : i + 1, text };
  });
  // Spans can be absent in some outputs; fall back to the whole content on page 1.
  if (out.every(p => !p.text) && content.trim()) return [{ n: 1, text: content.trim() }];
  return out;
}

module.exports = { start, result, figure, pickFigures, splitPages, isConfigured: () => !!(config.docintel.endpoint && config.docintel.key) };
