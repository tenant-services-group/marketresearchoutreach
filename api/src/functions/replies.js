'use strict';
/**
 * /api/projects/{id}/replies — reading a broker's reply into the project's property records
 * (signed-in TSG users only).
 *
 *   POST /api/projects/{id}/replies/read
 *     body: { reply: { fromEmail, fromName, receivedAt, subject, bodyText, addresses: [..] },
 *             attachments: [{ name, text }] }      text of attached flyers, read with /api/extract
 *     → { ok, entries: [{ pid, isNew, row, status, statusQuote, storedStatus, statusProtected,
 *                         values: [{ key, label, value, quote, verified, stored, state, protected, storedBy }],
 *                         notesLeftOut }],       the minute notes are the value with key "notes" (and `added`: this reply's lines)
 *         unassigned: [{ what, quote }], listed,
 *         reply: { ooo, question: { quote } | null, call: { quote, phone } | null, referral: { quote, name, email } | null } }
 *     Reads; stores nothing. One entry per property, each with its own values (shared/replymap.js).
 *     `reply` is what the landlord's newest message does besides giving information: an
 *     out-of-office reply, a question, a request to talk, or a hand-off. The follow-ups use it.
 *
 *   POST /api/projects/{id}/replies/apply
 *     body: { source: { from, date, name? },
 *             items: [{ pid } | { create: { row }, likePid? }, each with data?, status?, force? ] }
 *     → { ok, results: [{ pid, created, applied, kept, property } | { pid, error }], propertyCount }
 *     Stores what the person confirmed (shared/records.js applyReply).
 *
 * The email itself is not stored: only the values, with whose reply they came from and its date.
 */
const { app } = require('@azure/functions');
const records = require('../shared/records');
const replymap = require('../shared/replymap');
const openai = require('../shared/openai');
const { projectOf } = require('../shared/project');
const { getClient, PARTITION } = require('../shared/store');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle, readJson } = require('../shared/http');
const { sanitizeText } = require('../shared/validate');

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
    const { entries, unassigned, reply: did } = replymap.cleanReply(raw, { records: all, known, text, sides });
    // `listed`: the project has a list of its own (anything that did not come from a reply).
    const listed = all.some(r => !r.source || r.source.kind !== 'reply');
    return json(200, { ok: true, entries, unassigned, listed, reply: did });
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
