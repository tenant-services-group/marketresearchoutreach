'use strict';
/**
 * /api/respond — process broker reply emails into a Monday board.
 * /api/config  — public config the frontend needs (Entra sign-in ids, what is set up,
 *                and the names of the property fields a record can hold).
 *
 *   GET  /api/config → { ok, entra: { clientId, tenantId },
 *                        features: { reader, sheetAi, storage, files, pipedrive, monday },
 *                        fields: [{ key, label, type, cat }], categories: [[key, label]], eliminations: [label] }
 *
 * /api/respond needs a signed-in TSG user (shared/auth.js); /api/config is open, since the
 * page needs it in order to sign in.
 *
 *   POST /api/respond → body:
 *     { target: {type:'existing', boardId} | {type:'new', workspaceId, name},
 *       replies: [{ fromEmail, fromName, receivedAt, subject, bodyText, note, noteBy?: { address: notes }, addresses:[..],
 *                   fields?: { address: { squareFootage, flyerLink } } }] }
 *     → { ok, boardId, boardUrl, updated, createdItems, unmatched:[..], claudeSkipped, messages,
 *         results:[{address, notes, squareFootage, flyerLink, fromEmail, receivedAt, replaced?, kept?, added?}], failed:[..] }
 *     The body may carry `existing`, for a Notes, Square footage or Flyer Link that already holds
 *     something different on the board: 'keep' leaves it as it is (`kept` names the columns) and
 *     fills only what is blank; 'add' puts the reply's value with what is there (`added`): the
 *     note under the earlier ones, the size beside the earlier size. Without it the reply's
 *     values replace what is there (`replaced`). See shared/boardmerge.js.
 *
 *   POST /api/respond/check → body: { target: {boardId}, replies: [the same, without attachments; hasFiles?] }
 *     → { ok, matched, new, conflicts: [{ address, item, column, current, incoming, unread? }] }
 *     Reads the board and changes nothing: the rows that already hold something these replies
 *     would write over, so the page can ask "Replace existing data?" first.
 *
 * A row is found by its name (the property address), or by the same street written another way
 * ("123 Elm Street" for "123 Elm St."); every page of the board is read, so a row on a long board
 * is updated rather than added twice.
 *
 * The Monday Notes column of a property comes from that property's own Notes (`noteBy`, by address:
 * the one Notes box a property has, as it is on file), or, when it has none, from the broker's own
 * message (the reply without the thread quoted under it). A reply about no property on file has a
 * note of its own (`note`), which goes for every address it names. The whole message is also posted on the item's updates,
 * once per reply. Claude no longer writes notes; it only extracts
 * { squareFootage, flyerLinks } from the reply body, and that extraction is
 * best-effort: with no ANTHROPIC_API_KEY the run still completes (claudeSkipped
 * is set and those two columns are simply left blank).
 * A reply that was read and confirmed on the page (the reply reader, /api/projects/{id}/replies)
 * carries `fields`: the Square footage and Flyer Link of EACH address. Those are written as
 * given, each to its own row, and Claude is not asked — so a reply about three buildings no
 * longer puts one building's square footage on all three rows.
 * Board updates per matched address:
 *   Email Status → "*Email Received", Elimination Reason → "Pending" (only while the row has
 *   none: a reason chosen since is not put back), or the reason chosen on the reply for a
 *   property that is Non-affirmative (`fields[address].eliminationReason`), Email Received Date → reply date,
 *   Notes → user note or the message, Square footage / Flyer Link → extracted,
 *   attachments → the File column (a file of the same name already there is not added again).
 * Data Status and Affirmatives are intentionally left for manual review.
 *
 * App Settings: ANTHROPIC_API_KEY (optional — enables square footage / flyer link
 * extraction), CLAUDE_MODEL (optional, default claude-haiku-4-5-20251001),
 * MONDAY_API_TOKEN, ENTRA_CLIENT_ID, ENTRA_TENANT_ID.
 */

const { app } = require('@azure/functions');
const { createBoard, ensureColumns, listItems, itemUpdates, addUpdate, createItem, updateItem, addFileToItem } = require('../shared/monday-client');
const { looseStreet, messageOf, answerOf, askingSide } = require('../shared/replymap');
const { mergeRow, same, DATA_COLUMNS, FILE_NOTE, MAX_NOTES } = require('../shared/boardmerge');
const { requireUser } = require('../shared/auth');
const { HttpError, track } = require('../shared/http');
const docintel = require('../shared/docintel');
const openai = require('../shared/openai');
const store = require('../shared/store');
const pipedrive = require('../shared/pipedrive');
const surveylink = require('../shared/surveylink');
const config = require('../shared/config');
const records = require('../shared/records');
const { FIELDS, CATEGORIES } = require('../shared/fields');

const MAX_REPLIES = 50;
const MAX_BODY = 24000;                  // a thread of several messages, as the reply reader takes it
const MAX_FILES_PER_REPLY = 3;
const MAX_FILE_BYTES = 13.5 * 1024 * 1024; // per attachment: what the page sends for one reply (18 MB in base64) is the most one can be
const MAX_MESSAGE = 6000;                // the email as posted on the item's updates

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
      templateSave: surveylink.canWrite(),                         // an email pasted or uploaded can be saved as a client's template: the connection to that tool's storage may write
      surveyLink: surveylink.isConfigured(),                       // the Market Survey tool's client templates and Team Directory, for the Survey box at Generate
      followupAi: openai.isConfigured(),                           // follow-ups written by the AI; without it, in the standard wording
      followupExamples: !!String(process.env.FOLLOWUP_EXAMPLES || '').trim(),   // the team's own follow-ups, as examples of the wording
    },
    // What the page needs to send a person to Pipedrive's approval page. The id is public; the secret never leaves the API.
    pipedrive: pipedrive.isConfigured()
      ? { clientId: config.pipedrive.clientId, authorizeUrl: config.pipedrive.oauthBase + '/oauth/authorize' }
      : null,
    fields: FIELDS,
    categories: CATEGORIES,
    // Why a Non-affirmative property is out: the reasons that can be chosen on a reply and in the Project Report.
    eliminations: records.ELIMINATIONS,
  }),
});

const respondHandler = work => async (request, context) => {
    try {
      const user = await requireUser(request);
      return await work(request, context, user);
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
};

app.http('respond', { methods: ['POST'], authLevel: 'anonymous', route: 'respond', handler: respondHandler((request, context, user) => processReplies(request, context, user)) });
app.http('respondCheck', { methods: ['POST'], authLevel: 'anonymous', route: 'respond/check', handler: respondHandler((request, context, user) => checkReplies(request, user)) });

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
    // eliminationReason: why the property is out, as chosen on the reply (one of the board's own labels).
    out[key] = { squareFootage: clean(v && v.squareFootage, 500), flyerLink: /^https?:\/\/\S+$/i.test(link) ? link : '', eliminationReason: records.eliminationOf(v && v.eliminationReason) };
  }
  return out;
}

const escapeHtml = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
/** "2026-12-02 15:00 UTC" from an ISO time; the day alone when there is no time. */
const whenOf = iso => { const m = /^(\d{4}-\d{2}-\d{2})(?:T(\d{2}:\d{2}))?/.exec(String(iso || '')); return m ? m[1] + (m[2] ? ' ' + m[2] + ' UTC' : '') : ''; };
/** The line that names a reply on an item's updates; the same reply is not posted twice. */
const stampOf = reply => `(${reply.fromEmail}), received ${whenOf(reply.receivedAt) || 'date unknown'}`;
/**
 * The broker's words in a reply: the newest message, without the thread quoted under it. When a
 * colleague passed the reply on, the newest message is theirs and the answer is the one under it
 * (`answer`, set once the sender of the request is known: see answersOf).
 */
const wordsOf = reply => reply.answer || messageOf(reply.bodyText);
function answersOf(replies, user) {
  const asking = askingSide(user);
  for (const reply of replies) reply.answer = answerOf(reply, asking);
  return replies;
}
function updateHtml(reply) {
  const head = `Reply from ${reply.fromName || reply.fromEmail} ${stampOf(reply)}`;
  const files = reply.attachments.map(a => a.name).concat(reply.skippedAttachments);
  return '<p><strong>' + escapeHtml(head) + '</strong>' + (reply.subject ? '<br>Subject: ' + escapeHtml(reply.subject) : '') + '</p>'
    + '<p>' + escapeHtml(wordsOf(reply).slice(0, MAX_MESSAGE)).replace(/\n/g, '<br>') + '</p>'
    + (files.length ? '<p>Attachments: ' + escapeHtml(files.join(', ')) + '</p>' : '');
}

/* ── what the board already holds ─────────────────────────────────────────── */

/**
 * The Notes a reply sends for one of its properties: the property's own Notes (`noteBy`, by address, as they are
 * on file), or else the broker's message; and a mark when files came with it. A reply that is about no property
 * on file has a note of its own (`note`), which goes for each address it names.
 */
function notesOf(reply, address) {
  const own = (reply.noteBy || {})[String(address || '').trim().toLowerCase()] || '';
  const base = reply.note || own || wordsOf(reply).slice(0, MAX_NOTES - FILE_NOTE.length - 1);
  const filed = reply.attachments.length || reply.skippedAttachments.length || reply.hasFiles;
  return [base, filed ? FILE_NOTE : ''].filter(Boolean).join(' ');
}

/**
 * The board's items, found by address: by the item's name as written, and failing that by the
 * same street written another way ("123 Elm Street" for "123 Elm St."), when only one item is that.
 * Each item comes with what it holds in Notes, Square footage, Flyer Link, the File column and
 * Elimination Reason.
 */
async function boardIndex(boardId, colId) {
  const keys = ['notes', 'squareFootage', 'flyerLink', 'file', 'eliminationReason'].filter(k => colId[k]);
  const items = await listItems(boardId, keys.map(k => colId[k]));
  const byName = new Map(), byStreet = new Map();
  for (const it of items) {
    const held = {};
    for (const k of keys) held[k] = it.values[colId[k]] || '';
    const item = { id: it.id, name: it.name, held };
    const name = it.name.trim().toLowerCase();
    if (!byName.has(name)) byName.set(name, item);
    const street = looseStreet(it.name);
    if (street) byStreet.set(street, byStreet.has(street) ? null : item);     // null: more than one item is that street
  }
  const add = item => { byName.set(item.name.trim().toLowerCase(), item); };
  const find = address => byName.get(String(address).trim().toLowerCase()) || byStreet.get(looseStreet(address)) || null;
  return { find, add, count: items.length };
}

/** { address: notes } as the page sent it → the same, by the address in lower case, each within what a note holds. */
function noteByOf(raw) {
  const out = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out;
  Object.keys(raw).slice(0, 60).forEach(k => {
    const address = clean(k, 255).trim().toLowerCase(), text = clean(raw[k], 1000);
    if (address && text) out[address] = text;
  });
  return out;
}
function cleanReplies(raw, withFiles) {
  return (Array.isArray(raw) ? raw.slice(0, MAX_REPLIES) : [])
    .map(r => ({
      fromEmail: clean(r.fromEmail, 254).toLowerCase(),
      fromName: clean(r.fromName, 120),
      receivedAt: clean(r.receivedAt, 40),
      subject: clean(r.subject, 500),
      note: clean(r.note, 1000),
      noteBy: noteByOf(r.noteBy),
      bodyText: String(r.bodyText == null ? '' : r.bodyText).slice(0, MAX_BODY),
      addresses: (Array.isArray(r.addresses) ? r.addresses : []).map(a => clean(a, 255)).filter(Boolean),
      attachments: !withFiles ? [] : (Array.isArray(r.attachments) ? r.attachments : [])
        .map(a => ({ name: clean(a && a.name, 200) || 'attachment.pdf', contentBytes: String((a && a.contentBytes) || '') }))
        .filter(a => a.contentBytes && a.contentBytes.length <= Math.ceil(MAX_FILE_BYTES * 4 / 3) + 8)
        .slice(0, MAX_FILES_PER_REPLY),
      skippedAttachments: (Array.isArray(r.skippedAttachments) ? r.skippedAttachments : [])
        .map(n => clean(n, 200)).filter(Boolean).slice(0, 10),
      hasFiles: !!r.hasFiles,
      fields: perAddressFields(r.fields),
    }))
    .filter(r => r.fromEmail && r.bodyText);
}

/**
 * Before anything is written: which rows of the board already hold something these replies would
 * write over. Reads the board; changes nothing.
 */
async function checkReplies(request, user) {
  let body = {};
  try { body = await request.json(); } catch (err) {}
  const boardId = clean(body.target && body.target.boardId, 30);
  if (!boardId) return json(400, { ok: false, error: 'boardId is required.' });
  const replies = answersOf(cleanReplies(body.replies, false), user);
  if (!replies.length) return json(400, { ok: false, error: 'No replies were provided.' });
  const { colId } = await ensureColumns(boardId, false);
  const index = await boardIndex(boardId, colId);
  const conflicts = [];
  let matched = 0, fresh = 0;
  const seen = new Set();
  for (const reply of replies) {
    for (const address of reply.addresses) {
      const item = index.find(address);
      if (!item) { fresh++; continue; }
      matched++;
      const own = reply.fields ? (reply.fields[address.trim().toLowerCase()] || { squareFootage: '', flyerLink: '' }) : null;
      const incoming = { notes: notesOf(reply, address), squareFootage: own ? own.squareFootage : null, flyerLink: own ? own.flyerLink : null };
      for (const [key, title] of DATA_COLUMNS) {
        const current = item.held[key] || '';
        if (!colId[key] || !current || seen.has(item.id + key)) continue;
        // null: the reply was not read on the page, so what it says is only known once it is processed
        if (incoming[key] === null) { seen.add(item.id + key); conflicts.push({ address, item: item.name, column: title, current: current.slice(0, 400), incoming: '', unread: true }); continue; }
        const mine = key === 'notes' ? incoming.notes.replace(FILE_NOTE, '') : incoming[key];
        const theirs = key === 'notes' ? current.replace(FILE_NOTE, '') : current;
        if (!mine.trim() || same(theirs, mine, key)) continue;
        seen.add(item.id + key);
        conflicts.push({ address, item: item.name, column: title, current: current.slice(0, 400), incoming: incoming[key].slice(0, 400) });
      }
    }
  }
  return json(200, { ok: true, boardId, matched, new: fresh, conflicts: conflicts.slice(0, 200) });
}

async function processReplies(request, context, user) {
  let body = {};
  try { body = await request.json(); } catch (err) {}

  const target = body.target || {};
  // What happens to a column of the board that already holds something different (shared/boardmerge.js):
  // 'keep' leaves it and fills only what is blank; 'add' puts the reply's value with what is there;
  // anything else, the reply's value replaces it, as before.
  const mode = body.existing === 'keep' ? 'keep' : body.existing === 'add' ? 'add' : 'replace';
  const replies = answersOf(cleanReplies(body.replies, true), user);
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

  // The items on the board, found by address, each with what it already holds.
  const index = await boardIndex(boardId, colId);

  let updated = 0, createdItems = 0, claudeSkipped = false, messages = 0;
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
    // Link column: only when a URL was actually in the reply body.
    // Attached files go to the item's File column (uploaded below).
    const flyerUrl = extract.flyerLinks[0] || '';
    const attachmentNames = reply.attachments.map(a => a.name);
    // Notes: each property's own, or else the broker's own message (notesOf).
    const stamp = stampOf(reply);

    const addresses = reply.addresses.length ? reply.addresses : ['(no address matched)'];
    for (const address of addresses) {
      // Each address gets its own values when the reply was read per property; otherwise the
      // one extraction of the reply, as before.
      const own = reply.fields ? (reply.fields[address.trim().toLowerCase()] || { squareFootage: '', flyerLink: '' }) : null;
      const sf = own ? own.squareFootage : extract.squareFootage;
      const url = own ? own.flyerLink : flyerUrl;
      const notes = notesOf(reply, address).slice(0, MAX_NOTES);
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
        let item = index.find(address);
        const held = item ? item.held : {};
        // A column the board doesn't have is left unmapped by ensureColumns, so
        // skip it rather than writing to an "undefined" column id.
        const cv = {};
        const setCv = (key, value) => { if (colId[key]) cv[colId[key]] = value; };
        setCv('emailStatus',       { label: '*Email Received' });
        setCv('emailReceivedDate', { date: receivedDate });
        // "Pending" is where a row starts; a reason a broker has since chosen is not put back to it.
        // A reason chosen on the reply (for a property that is Non-affirmative) goes in its place.
        const reason = (own && own.eliminationReason) || '';
        if (!held.eliminationReason || (reason && held.eliminationReason === 'Pending')) setCv('eliminationReason', { label: reason || 'Pending' });
        // Flyer Link is a link column on boards we create and plain text on the
        // template-cloned boards — write whichever shape the column really is.
        const incoming = { notes, squareFootage: sf, flyerLink: url };
        const shape = { notes: v => ({ text: v }), squareFootage: v => v, flyerLink: v => (colType.flyerLink === 'link' ? { url: v, text: 'Flyer' } : v) };
        const has = {};
        for (const [key] of DATA_COLUMNS) has[key] = !!colId[key];
        const { write, replaced, kept, added } = mergeRow(held, incoming, { mode, types: colType, has, when: receivedDate });
        for (const [key] of DATA_COLUMNS) if (write[key] !== undefined) cv[colId[key]] = shape[key](write[key]);
        if (item) {
          await updateItem(boardId, item.id, cv);
          updated++;
        } else {
          const createCv = Object.assign({}, cv);
          if (reply.fromEmail && colId.contactEmail) createCv[colId.contactEmail] = { email: reply.fromEmail, text: reply.fromEmail };
          item = { id: await createItem(boardId, address, createCv), name: address, held: {}, isNew: true };
          index.add(item);
          createdItems++;
        }
        // What the row holds now, for a later reply about the same address in this run.
        for (const [key] of DATA_COLUMNS) if (write[key] !== undefined) item.held[key] = write[key];
        if (!item.held.eliminationReason || (reason && item.held.eliminationReason === 'Pending')) item.held.eliminationReason = reason || 'Pending';

        // The email itself, on the item's updates. A reply posted before is not posted again.
        try {
          const before = item.isNew && !item.posted ? [] : await itemUpdates(item.id);
          if (!(item.posted || []).includes(stamp) && !before.some(t => t.includes(stamp))) {
            await addUpdate(item.id, updateHtml(reply));
            messages++;
          }
          item.posted = (item.posted || []).concat(stamp);
          rowResult.message = true;
        } catch (err) {
          failed.push({ address, error: 'Email message: ' + String(err.message).slice(0, 150) });
          context.error('update post failed:', err.message);
        }

        // Attachments, to the File column. A file of the same name already on the row stays as it is.
        const onRow = (() => { let t = String(item.held.file || ''); try { t += ' ' + decodeURIComponent(t); } catch (e) { /* as written */ } return t.toLowerCase(); })();
        for (const att of (colId.file ? reply.attachments : [])) {
          const name = att.name.toLowerCase();
          if (onRow.includes(name) || onRow.includes(encodeURIComponent(att.name).toLowerCase()) || onRow.includes(name.replace(/\s+/g, '_'))) continue;
          try {
            await addFileToItem(item.id, colId.file, att.name, Buffer.from(att.contentBytes, 'base64'));
            item.held.file = (item.held.file || '') + ' ' + att.name;
          } catch (err) {
            failed.push({ address, error: 'File "' + att.name + '": ' + String(err.message).slice(0, 150) });
            context.error('file upload failed:', err.message);
          }
        }
        if (replaced.length) rowResult.replaced = replaced;
        if (kept.length) rowResult.kept = kept;
        if (added.length) rowResult.added = added;
        results.push(rowResult);
      } catch (err) {
        failed.push({ address, error: String(err.message).slice(0, 200) });
        context.error('board update failed:', err.message);
      }
    }
    await new Promise(res => setTimeout(res, 200));
  }

  return json(200, { ok: true, boardId, boardUrl, updated, createdItems, unmatched, results, failed, claudeSkipped, messages });
}
