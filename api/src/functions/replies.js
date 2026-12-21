'use strict';
/**
 * /api/projects/{id}/replies — reading a broker's reply into the project's property records
 * (signed-in TSG users only).
 *
 *   POST /api/projects/{id}/replies/read
 *     body: { reply: { key?, fromEmail, fromName, receivedAt, subject, bodyText, addresses: [..],
 *                      attachments?: [name], skipped?: [name] },
 *             attachments: [{ name, text }],       text of attached flyers, read with /api/extract
 *             notes?: [text] }                     what the page could not read (an attachment left out)
 *     → { ok, entries: [{ pid, isNew, row, status, statusQuote, storedStatus, statusProtected,
 *                         elimination, eliminationQuote, storedElimination,
 *                         contact: { first, last, email, phone, company, quote, phones: [{ number, kind }], referred } | undefined,
 *                         values: [{ key, label, value, quote, verified, stored, state, protected, storedBy }],
 *                         notesLeftOut }],       the minute notes are the value with key "notes" (and `added`: this reply's lines)
 *         unassigned: [{ what, quote }], listed, kept,
 *         reply: { ooo, question: { quote } | null, call: { quote, phone } | null, referral: { quote, name, email } | null,
 *                  contact: (as on an entry) | null } }
 *     One entry per property, each with its own values (shared/replymap.js). Nothing is written to
 *     a property record. `elimination` is why a property the reply rules out is out, as one of the
 *     boards' Elimination Reason labels: a suggestion, like `status`.
 *     `reply` is what the landlord's newest message does besides giving information: an
 *     out-of-office reply, a question, a request to talk, or a hand-off. The follow-ups use it.
 *     `contact` is who to reach about a property and to schedule a tour: the person who answered,
 *     with the phone number of their signature, or the person the reply names instead (`referred`).
 *     It is a suggestion too: a person confirms it once the property is Affirmative
 *     (PATCH …/properties/{pid} with `confirmContact`). `reply.contact` is the reply's own, for a
 *     property the reader gave no entry.
 *     With `reply.key` the email and its reading are kept with the project (`kept`), for the
 *     person who read it and for the team (shared/replyreads.js). → also { readId, files }: the
 *     reading's id, and the attachments already kept with it (the page sends the others).
 *
 *   GET /api/projects/{id}/replies
 *     → { ok, replies: [{ id, files: [{ id, name, size, by, at }], filesPending, key, fromEmail, fromName, subject, receivedAt, addresses, attachments: [name],
 *                         skippedAttachments: [name], bodyText, readAt, readBy, readByName,
 *                         entries, unassigned, listed, reply, notes }] }
 *     The readings kept for the project, the latest reply first, each set against the property
 *     records as they are now (a value added since shows as on file).
 *   GET /api/projects/{id}/replies?contacts=1
 *     → { ok, contacts: { pid: contact } }   who the newest reading of each property says to reach
 *
 *   POST /api/projects/{id}/replies/apply
 *     body: { source: { from, date, name? },
 *             items: [{ pid } | { create: { row }, likePid? }, each with data?, status?, force? ] }
 *     → { ok, results: [{ pid, created, applied, kept, property } | { pid, error }], propertyCount }
 *     Stores what the person confirmed (shared/records.js applyReply).
 *
 *   POST /api/projects/{id}/replies/{rid}/files
 *     the raw bytes as the body, the file's name in x-file-name → { ok, file, files, already }
 *     Keeps an attachment of a reply with its reading, for the team. `rid` is the reading's id.
 *   GET  /api/projects/{id}/replies/{rid}/files/{fid}      the file, as a download
 *
 *   GET  /api/replies/pending
 *     the readings the signed-in person made whose attachments are not all kept yet
 *     → { ok, replies: [{ projectId, rid, fromEmail, subject, receivedAt, attachments: [name], files }] }
 *     Their page looks each email up in their own mailbox and sends what is missing (POST …/files).
 *   POST /api/projects/{id}/replies/{rid}/files/checked
 *     that email was looked up (found or not): it is not listed as pending again → { ok }
 *
 * A reply read with AI is kept with the project, as text, with what was read from it. Its
 * attachments are kept with it too: the page of whoever has the email in their mailbox sends
 * them after the reply is read, so a colleague who cannot open that mailbox can open them. The
 * kinds of file and the size limit are those of a file kept with a property (shared/files.js).
 */
const { app } = require('@azure/functions');
const records = require('../shared/records');
const replymap = require('../shared/replymap');
const replyReads = require('../shared/replyreads');
const openai = require('../shared/openai');
const { projectOf } = require('../shared/project');
const { getClient, PARTITION } = require('../shared/store');
const { requireUser } = require('../shared/auth');
const files = require('../shared/files');
const { HttpError, json, handle, readJson, readBody } = require('../shared/http');
const { sanitizeText, sanitizeFilename, fileExtension } = require('../shared/validate');

const FID_RE = /^[A-Za-z0-9_-]{6,40}$/;

app.http('replyRead', {
  route: 'projects/{id}/replies/read',
  methods: ['POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    if (!openai.isConfigured()) throw new HttpError(503, 'The reply reader is not set up yet.', 'AZURE_OPENAI_* settings are missing.');
    const body = await readJson(request, 512 * 1024);
    const r = body.reply && typeof body.reply === 'object' ? body.reply : {};
    const reply = {
      fromEmail: sanitizeText(r.fromEmail, 254).toLowerCase(),
      fromName: sanitizeText(r.fromName, 120),
      receivedAt: sanitizeText(r.receivedAt, 40),
      subject: sanitizeText(r.subject, 500),
      bodyText: String(r.bodyText == null ? '' : r.bodyText).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').slice(0, replymap.MAX_BODY),
      addresses: (Array.isArray(r.addresses) ? r.addresses : []).map(a => sanitizeText(a, 255)).filter(Boolean).slice(0, 40),
    };
    const names = list => (Array.isArray(list) ? list : []).map(n => sanitizeText(n, 200)).filter(Boolean).slice(0, 20);
    if (!reply.bodyText.trim()) throw new HttpError(400, 'This reply has no text to read.');
    const attachments = (Array.isArray(body.attachments) ? body.attachments : []).slice(0, 5)
      .map(a => ({ name: sanitizeText(a && a.name, 200), text: String((a && a.text) || '').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '') }))
      .filter(a => a.text.trim());

    const all = await records.list(project.id);
    const known = replymap.knownFor(all, reply);
    const text = replymap.sourceText(reply, attachments);
    // The whole thread is read. Who wrote each message is worked out here, so that what the
    // asking side wrote (the inquiry) is not taken for an answer.
    const thread = replymap.threadOf(reply, replymap.askingSide(user));
    const sides = replymap.sidesOf(thread);
    if (sides.asked) sides.answered = replymap.sourceText(Object.assign({}, reply, { bodyText: sides.answered }), attachments);
    const prompt = replymap.replyPrompt({ reply, known, text, thread });
    const raw = await openai.completeJson({
      system: prompt.system,
      user: prompt.user,
      schemaName: 'reply_properties',
      schema: replymap.replySchema(),
    });
    const { entries, unassigned, reply: did } = replymap.cleanReply(raw, { records: all, known, text, sides, thread, reply });
    // `listed`: the project has a list of its own (anything that did not come from a reply).
    const listed = all.some(r => !r.source || r.source.kind !== 'reply');
    // Kept with the project, so the reading is there after the page is left, and for the team.
    // A reading that cannot be kept is still handed back: the person has it for this visit.
    let kept = null;
    try {
      kept = await replyReads.keep(project.id, Object.assign({}, reply, { key: sanitizeText(r.key, 800), attachments: names(r.attachments), skipped: names(r.skipped) }),
        { entries, unassigned, listed, reply: did, notes: names(body.notes) }, user);
    } catch (err) { kept = null; }
    return json(200, { ok: true, entries, unassigned, listed, reply: did, kept: !!kept, readId: kept ? kept.id : '', files: kept ? kept.files : [] });
  }),
});

app.http('replyList', {
  route: 'projects/{id}/replies',
  methods: ['GET'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    const kept = await replyReads.list(project.id);
    if (!kept.length) return json(200, { ok: true, replies: [] });
    const all = await records.list(project.id);
    const listed = all.some(r => !r.source || r.source.kind !== 'reply');
    // A reading kept before contacts were read is given the reply's own contact, from the email as kept.
    const asking = replymap.askingSide(user);
    // ?contacts=1: only who each property's newest reading says to reach, for the Property Report.
    if (request.query.get('contacts')) {
      const contacts = {};
      for (const k of kept) {
        replymap.withContacts(Object.assign(k, { entries: replymap.refreshEntries(k.entries, all) }), asking);
        for (const e of k.entries) if (e.pid && e.contact && !contacts[e.pid]) contacts[e.pid] = e.contact;
      }
      return json(200, { ok: true, contacts });
    }
    return json(200, { ok: true, replies: kept.map(k => replymap.withContacts(Object.assign(k, { entries: replymap.refreshEntries(k.entries, all), listed }), asking)) });
  }),
});

app.http('replyApply', {
  route: 'projects/{id}/replies/apply',
  methods: ['POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    const body = await readJson(request, 512 * 1024);
    if (!Array.isArray(body.items) || !body.items.length) throw new HttpError(400, 'Nothing was chosen to save.');
    const results = await records.applyReply(project.id, body.items, body.source, user);
    let propertyCount;
    if (results.some(r => r.created)) {
      propertyCount = await records.count(project.id);
      await getClient().updateEntity({ partitionKey: PARTITION, rowKey: project.id, propertyCount }, 'Merge');
    }
    return json(200, { ok: true, results, propertyCount });
  }),
});

app.http('replyFiles', {
  route: 'projects/{id}/replies/{rid}/files',
  methods: ['POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    const rid = request.params.rid;
    let raw = request.headers.get('x-file-name') || '';
    try { raw = decodeURIComponent(raw); } catch (e) { /* keep raw */ }
    const name = sanitizeFilename(raw);
    const ext = fileExtension(name);
    if (!files.TYPES[ext]) throw new HttpError(415, `"${name}" is not a kind of file that is kept. ${files.KINDS} are.`);
    const before = await replyReads.filesOf(project.id, rid);       // 404 when the reading is not kept
    const buf = await readBody(request, files.MAX_BYTES);
    if (!files.looksLike(buf, ext)) throw new HttpError(415, `"${name}" is not a valid .${ext} file.`);
    const hash = files.hashOf(buf);
    const same = before.find(f => f.hash === hash);
    if (same) return json(200, { ok: true, file: { id: same.id, name: same.name, size: same.size || 0 }, already: true });
    const file = { id: files.newId(), name, type: files.TYPES[ext], size: buf.length, hash, by: user.email, at: new Date().toISOString() };
    const out = await replyReads.addFile(project.id, rid, file, buf);
    return json(200, { ok: true, file: out.file, files: out.files, already: out.already });
  }),
});

app.http('repliesPending', {
  route: 'replies/pending',
  methods: ['GET'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    return json(200, { ok: true, replies: await replyReads.pendingFor(user.email) });
  }),
});

app.http('replyFilesChecked', {
  route: 'projects/{id}/replies/{rid}/files/checked',
  methods: ['POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    await requireUser(request);
    const project = await projectOf(request.params.id);
    if (!await replyReads.markChecked(project.id, request.params.rid)) throw new HttpError(404, 'That reply is not kept with the project.');
    return json(200, { ok: true });
  }),
});

app.http('replyFile', {
  route: 'projects/{id}/replies/{rid}/files/{fid}',
  methods: ['GET'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    await requireUser(request);
    const project = await projectOf(request.params.id);
    const { rid, fid } = request.params;
    const found = FID_RE.test(String(fid || '')) ? await replyReads.getFile(project.id, rid, fid) : null;
    if (!found) throw new HttpError(404, 'That file was not found.');
    return {
      status: 200,
      headers: {
        'Content-Type': files.TYPES[fileExtension(found.file.name)] || 'application/octet-stream',
        // Always a download: a stored file is never opened as a page of this site.
        'Content-Disposition': `attachment; filename="${found.file.name.replace(/[^\w.\-() ]/g, '_')}"`,
        'X-Content-Type-Options': 'nosniff',
        'Cache-Control': 'no-store',
      },
      body: found.buffer,
    };
  }),
});
