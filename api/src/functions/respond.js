'use strict';
/**
 * /api/respond — process broker reply emails into a Monday board.
 * /api/config  — public config the frontend needs (Entra sign-in ids, what is set up,
 *                and the names of the property fields a record can hold).
 *
 *   GET  /api/config → { ok, entra: { clientId, tenantId },
 *                        features: { reader, sheetAi, storage, files, pipedrive, monday },
 *                        fields: [{ key, label, type, cat }], categories: [[key, label]] }
 *
 * /api/respond needs a signed-in TSG user (shared/auth.js); /api/config is open, since the
 * page needs it in order to sign in.
 *
 *   POST /api/respond → body:
 *     { target: {type:'existing', boardId} | {type:'new', workspaceId, name},
 *       replies: [{ fromEmail, fromName, receivedAt, subject, bodyText, note, addresses:[..],
 *                   fields?: { address: { squareFootage, flyerLink } } }] }
 *     → { ok, boardId, boardUrl, updated, createdItems, unmatched:[..], claudeSkipped,
 *         results:[{address, notes, squareFootage, flyerLink, fromEmail, receivedAt}], failed:[..] }
 *
 * The Monday Notes column comes from `note` — text the user typed on the reply in
 * the response report. Claude no longer writes notes; it only extracts
 * { squareFootage, flyerLinks } from the reply body, and that extraction is
 * best-effort: with no ANTHROPIC_API_KEY the run still completes (claudeSkipped
 * is set and those two columns are simply left blank).
 * A reply that was read and confirmed on the page (the reply reader, /api/projects/{id}/replies)
 * carries `fields`: the Square footage and Flyer Link of EACH address. Those are written as
 * given, each to its own row, and Claude is not asked — so a reply about three buildings no
 * longer puts one building's square footage on all three rows.
 * Board updates per matched address:
 *   Email Status → "*Email Received", Elimination Reason → "Pending",
 *   Email Received Date → reply date, Notes → user note, Square footage /
 *   Flyer Link → extracted.
 * Data Status and Affirmatives are intentionally left for manual review.
 *
 * App Settings: ANTHROPIC_API_KEY (optional — enables square footage / flyer link
 * extraction), CLAUDE_MODEL (optional, default claude-haiku-4-5-20251001),
 * MONDAY_API_TOKEN, ENTRA_CLIENT_ID, ENTRA_TENANT_ID.
 */

const { app } = require('@azure/functions');
const { createBoard, ensureColumns, listItems, createItem, updateItem, addFileToItem } = require('../shared/monday-client');
const { requireUser } = require('../shared/auth');
const { HttpError, track } = require('../shared/http');
const docintel = require('../shared/docintel');
const openai = require('../shared/openai');
const store = require('../shared/store');
const pipedrive = require('../shared/pipedrive');
const config = require('../shared/config');
const { FIELDS, CATEGORIES } = require('../shared/fields');

const MAX_REPLIES = 50;
const MAX_BODY = 12000;
const MAX_FILES_PER_REPLY = 3;
const MAX_FILE_BYTES = 10 * 1024 * 1024; // 10 MB per attachment

const clean = (v, max) =>
  String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max);

const json = (status, body) => ({
  status,
  headers: { 'Content-Type': 'application/json' },
  body: JSON.stringify(body),
});

const debugInfo = (err) =>
  process.env.DEBUG_RESPONSE === 'true' ? String(err && err.message).slice(0, 600) : undefined;

app.http('config', {
  methods: ['GET'],
  authLevel: 'anonymous',
  route: 'config',
  handler: async () => json(200, {
    ok: true,
    entra: {
      clientId: process.env.ENTRA_CLIENT_ID || '',
      tenantId: process.env.ENTRA_TENANT_ID || '',
    },
    features: {
      reader: docintel.isConfigured() && openai.isConfigured(),   // PDFs and images
      sheetAi: openai.isConfigured(),                              // spreadsheets work without it, by rules
      storage: store.isConfigured(),
      files: store.isConfigured(),                                 // flyers and other files kept with a property
      pipedrive: pipedrive.isConfigured() && store.isConfigured(), // "Connect to Pipedrive" in step 1
      monday: !!process.env.MONDAY_API_TOKEN,                      // boards to sync to, and to keep a broker's choices on
    },
    // What the page needs to send a person to Pipedrive's approval page. The id is public; the secret never leaves the API.
    pipedrive: pipedrive.isConfigured()
      ? { clientId: config.pipedrive.clientId, authorizeUrl: config.pipedrive.oauthBase + '/oauth/authorize' }
      : null,
    fields: FIELDS,
    categories: CATEGORIES,
  }),
});

app.http('respond', {
  methods: ['POST'],
  authLevel: 'anonymous',
  route: 'respond',
  handler: async (request, context) => {
    try {
      await requireUser(request);
      return await processReplies(request, context);
    } catch (err) {
      if (err instanceof HttpError) return json(err.status, { ok: false, error: err.message, code: err.code, debug: debugInfo({ message: err.detail || err.message }) });
      context.error('respond API error:', err.message);
      const status = err.statusCode === 503 ? 503 : 500;
      const shown = status === 503 ? err.message : 'Response processing failed: ' + String(err.message).slice(0, 300);
      if (status >= 500) await track(request, status, '', err, shown);   // on the Errors list, with what went wrong underneath
      return json(status, {
        ok: false,
        error: shown,
        debug: debugInfo(err),
      });
    }
  },
});

// ---------- Claude extraction ----------

// Square footage + flyer links only — the Notes column is the user's own text.
async function extractWithClaude(reply) {
  const key = process.env.ANTHROPIC_API_KEY;
  if (!key) return { squareFootage: '', flyerLinks: [], skipped: true };
  const model = process.env.CLAUDE_MODEL || 'claude-haiku-4-5-20251001';
  const prompt =
    'You are processing a commercial real estate broker\'s email reply to a market-research inquiry.\n' +
    'Reply subject: ' + reply.subject + '\n' +
    'Reply body:\n---\n' + reply.bodyText.slice(0, MAX_BODY) + '\n---\n\n' +
    'Extract the property details. Respond with ONLY a JSON object, no markdown fences, no preamble:\n' +
    '{"squareFootage": "<the available square footage exactly as stated, e.g. \\"6,800-12,500 SF\\"; empty string if not mentioned>",\n' +
    ' "flyerLinks": ["<any URLs in the reply that point to flyers, brochures, listings, or marketing material>"]}';

  const res = await fetch('https://api.anthropic.com/v1/messages', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'x-api-key': key,
      'anthropic-version': '2023-06-01',
    },
    body: JSON.stringify({
      model,
      max_tokens: 500,
      messages: [{ role: 'user', content: prompt }],
    }),
  });
  const data = await res.json();
  if (data.error) throw new Error('Claude API: ' + (data.error.message || JSON.stringify(data.error)).slice(0, 200));
  const text = (data.content || []).filter(b => b.type === 'text').map(b => b.text).join('\n');
  try {
    const parsed = JSON.parse(text.replace(/```json|```/g, '').trim());
    return {
      squareFootage: clean(parsed.squareFootage, 200),
      flyerLinks: (Array.isArray(parsed.flyerLinks) ? parsed.flyerLinks : [])
        .map(u => clean(u, 500)).filter(u => /^https?:\/\//i.test(u)).slice(0, 5),
    };
  } catch (err) {
    // Extraction is best-effort
    return { squareFootage: '', flyerLinks: [] };
  }
}

// ---------- Main flow ----------

/** { address: { squareFootage, flyerLink } } as sent by the page for a reply read per property, or null. */
function perAddressFields(raw) {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null;
  const out = {};
  for (const [address, v] of Object.entries(raw).slice(0, 60)) {
    const key = clean(address, 255).toLowerCase();
    if (!key) continue;
    const link = clean(v && v.flyerLink, 500);
    out[key] = { squareFootage: clean(v && v.squareFootage, 500), flyerLink: /^https?:\/\/\S+$/i.test(link) ? link : '' };
  }
  return out;
}

async function processReplies(request, context) {
  let body = {};
  try { body = await request.json(); } catch (err) {}

  const target = body.target || {};
  const replies = (Array.isArray(body.replies) ? body.replies.slice(0, MAX_REPLIES) : [])
    .map(r => ({
      fromEmail: clean(r.fromEmail, 254).toLowerCase(),
      fromName: clean(r.fromName, 120),
      receivedAt: clean(r.receivedAt, 40),
      subject: clean(r.subject, 500),
      note: clean(r.note, 1000),
      bodyText: String(r.bodyText == null ? '' : r.bodyText).slice(0, MAX_BODY),
      addresses: (Array.isArray(r.addresses) ? r.addresses : []).map(a => clean(a, 255)).filter(Boolean),
      attachments: (Array.isArray(r.attachments) ? r.attachments : [])
        .map(a => ({ name: clean(a && a.name, 200) || 'attachment.pdf', contentBytes: String((a && a.contentBytes) || '') }))
        .filter(a => a.contentBytes && a.contentBytes.length <= Math.ceil(MAX_FILE_BYTES * 4 / 3) + 8)
        .slice(0, MAX_FILES_PER_REPLY),
      skippedAttachments: (Array.isArray(r.skippedAttachments) ? r.skippedAttachments : [])
        .map(n => clean(n, 200)).filter(Boolean).slice(0, 10),
      fields: perAddressFields(r.fields),
    }))
    .filter(r => r.fromEmail && r.bodyText);
  if (!replies.length) return json(400, { ok: false, error: 'No replies were provided.' });

  // Resolve target board
  let boardId, boardUrl;
  if (target.type === 'new') {
    const name = clean(target.name, 120);
    if (!name) return json(400, { ok: false, error: 'Board name is required for a new board.' });
    ({ boardId, boardUrl } = await createBoard(name, target.workspaceId));
  } else if (target.type === 'existing') {
    boardId = clean(target.boardId, 30);
    if (!boardId) return json(400, { ok: false, error: 'boardId is required for an existing board.' });
  } else {
    return json(400, { ok: false, error: 'target.type must be "new" or "existing".' });
  }
  const ensured = await ensureColumns(boardId, target.type === 'new');
  const colId = ensured.colId;
  const colType = ensured.colType || {};
  boardUrl = boardUrl || ensured.boardUrl;

  // Existing items on the board, matched by name (= property address)
  const items = await listItems(boardId);
  const itemByName = {};
  items.forEach(it => { itemByName[it.name.trim().toLowerCase()] = it.id; });

  let updated = 0, createdItems = 0, claudeSkipped = false;
  const results = [];
  const unmatched = [];
  const failed = [];

  for (const reply of replies) {
    // Extraction failures no longer drop the reply — the user's note, statuses,
    // and attachments still go to the board; SF / flyer just stay blank.
    let extract;
    try {
      // Already read and confirmed per property on the page: nothing to extract here.
      extract = reply.fields ? { squareFootage: '', flyerLinks: [] } : await extractWithClaude(reply);
    } catch (err) {
      context.error('extraction failed:', err.message);
      extract = { squareFootage: '', flyerLinks: [] };
    }
    if (extract.skipped) claudeSkipped = true;
    const receivedDate = (reply.receivedAt || '').slice(0, 10) || new Date().toISOString().slice(0, 10);
    const cv = {};
    // A column the board doesn't have is left unmapped by ensureColumns, so
    // skip it rather than writing to an "undefined" column id.
    const setCv = (key, value) => { if (colId[key]) cv[colId[key]] = value; };
    setCv('emailStatus',       { label: '*Email Received' });
    setCv('eliminationReason', { label: 'Pending' });
    setCv('emailReceivedDate', { date: receivedDate });
    // Link column: only when a URL was actually in the reply body.
    // Attached files go to the item's File column (uploaded below).
    const flyerUrl = extract.flyerLinks[0] || '';
    const attachmentNames = reply.attachments.map(a => a.name);
    let notes = reply.note;
    if (attachmentNames.length || reply.skippedAttachments.length) {
      notes = (notes ? notes + ' ' : '') + '*File Attached*';
    }
    if (notes)                 setCv('notes', { text: notes.slice(0, 2000) });
    // Flyer Link is a link column on boards we create and plain text on the
    // template-cloned boards — write whichever shape the column really is.
    const withData = (base, sf, url) => {
      const out = Object.assign({}, base);
      if (sf && colId.squareFootage) out[colId.squareFootage] = sf;
      if (url && colId.flyerLink) out[colId.flyerLink] = colType.flyerLink === 'link' ? { url, text: 'Flyer' } : url;
      return out;
    };

    const addresses = reply.addresses.length ? reply.addresses : ['(no address matched)'];
    for (const address of addresses) {
      // Each address gets its own values when the reply was read per property; otherwise the
      // one extraction of the reply, as before.
      const own = reply.fields ? (reply.fields[address.trim().toLowerCase()] || { squareFootage: '', flyerLink: '' }) : null;
      const sf = own ? own.squareFootage : extract.squareFootage;
      const url = own ? own.flyerLink : flyerUrl;
      const rowCv = withData(cv, sf, url);
      const rowResult = {
        address,
        fromEmail: reply.fromEmail,
        receivedAt: receivedDate,
        notes,
        squareFootage: sf,
        flyerLink: url,
        attachments: attachmentNames.join(', '),
      };
      if (address === '(no address matched)') {
        unmatched.push({ fromEmail: reply.fromEmail, subject: reply.subject });
        results.push(rowResult);
        continue;
      }
      try {
        let itemId = itemByName[address.trim().toLowerCase()];
        if (itemId) {
          await updateItem(boardId, itemId, rowCv);
          updated++;
        } else {
          const createCv = Object.assign({}, rowCv);
          if (reply.fromEmail && colId.contactEmail) createCv[colId.contactEmail] = { email: reply.fromEmail, text: reply.fromEmail };
          itemId = await createItem(boardId, address, createCv);
          itemByName[address.trim().toLowerCase()] = itemId;
          createdItems++;
        }
        for (const att of (colId.file ? reply.attachments : [])) {
          try {
            await addFileToItem(itemId, colId.file, att.name, Buffer.from(att.contentBytes, 'base64'));
          } catch (err) {
            failed.push({ address, error: 'File "' + att.name + '": ' + String(err.message).slice(0, 150) });
            context.error('file upload failed:', err.message);
          }
        }
        results.push(rowResult);
      } catch (err) {
        failed.push({ address, error: String(err.message).slice(0, 200) });
        context.error('board update failed:', err.message);
      }
    }
    await new Promise(res => setTimeout(res, 200));
  }

  return json(200, { ok: true, boardId, boardUrl, updated, createdItems, unmatched, results, failed, claudeSkipped });
}
