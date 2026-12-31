'use strict';
/**
 * /api/projects — outreach project store (phase 1 of response reporting).
 *
 *   GET    /api/projects        → list projects (newest first, summary fields)
 *                                 ?owner=email narrows it to one person's projects.
 *                                 &unclaimed=1 keeps, beside that person's, the projects that have no
 *                                 owner: those saved before sign-in was required. Each is marked
 *                                 `unclaimed: true`, and no summary is worked out for it there.
 *                                 ?summary=1 adds, to each project whose outreach is not marked
 *                                 completed, `summary`: what the Home page shows for it (landlords,
 *                                 replied, toReview, followupsDue, status, properties, latestReplyAt,
 *                                 replies), worked out from what is kept with the project
 *                                 (shared/dashboard.js); &tz= is the browser's getTimezoneOffset(),
 *                                 so "due today" is the person's own day.
 *   GET    /api/projects/{id}   → one project including its drafts
 *   POST   /api/projects        → save a project at generate time
 *                                 body: { name, subjects:[..], drafts:[{email,name,subject}],
 *                                         checklist?:[{text,keys,high}], survey?:{template,title,market,client,size,brokers},
 *                                         anonymous?:{names:[..], describe?} | null }
 *                                 checklist is what the email asked each landlord for, survey the survey the
 *                                 outreach is for, anonymous the names the emails must not contain when the
 *                                 client is not to be named (shared/plan.js). All optional.
 *                                 A project collected from a mailbox (the outreach was not sent
 *                                 from this tool) also sends collect: { since, until?, folder?, words? }.
 *                                 Its drafts are the email threads that were ticked: one per sender
 *                                 and subject. The emails themselves are not stored.
 *   PUT    /api/projects/{id}   → replace an existing project's name/subjects/drafts
 *                                 (used when drafts are regenerated, so a re-generate
 *                                 updates the same project instead of duplicating it).
 *                                 Opened flags and sent marks are carried forward by email address.
 *                                 A checklist, survey or anonymous sent replaces the one kept; one left
 *                                 out is kept. → also { drafts } (with what was sent before)
 *   PATCH  /api/projects/{id}   → incremental updates; body may combine:
 *                                 { openedEmails:["a@b.com", ...] }      mark drafts opened (kept for pages
 *                                     open since before setDrafts; the page now sends setDrafts)
 *                                 { setDrafts:[{ key, email?, name?, subject?, sent?: 'tool'|'outlook'|'manual'|false, at? }] }
 *                                     a draft of the project, found by its thread key ("email|normalized
 *                                     subject"), as it is worked in the draft list: who it goes to and its
 *                                     subject corrected where it shows, and the draft marked sent (from the
 *                                     tool, opened in Outlook, or marked by hand) or not sent. A sent draft holds sentAt (the
 *                                     server's time; `at` is taken for a mark carried over from an earlier
 *                                     generate), sentBy and via. An address or subject another draft of the
 *                                     project already has is refused (409).
 *                                     → also { drafts, draftsMissing:[key] } (the keys no draft was found for)
 *                                 { addCompleted:[key], removeCompleted:[key], completedAt?: {key: time} }
 *                                     reply keys ("email|normalized subject") the user
 *                                     marked completed in the response report. completedAt
 *                                     says which reply of the thread that was (when it was
 *                                     received), so a later reply in the same thread is
 *                                     pending again instead of hidden behind the mark
 *                                 { notes: {key: "text", ...} }          per-reply notes;
 *                                     merged in, an empty string removes the note
 *                                 { addThreads:[{email,name,subject}], since? }   more email threads
 *                                     for a project collected from a mailbox (only those)
 *                                 { removeThreads:[key] }   take email threads out of a project collected
 *                                     from a mailbox (only those): ticked by mistake. A key is the thread's
 *                                     "email|normalized subject". Its completed mark, note, follow-up log and
 *                                     kept reading go with it; the property records are not touched.
 *                                     → also { removed, threadCount }
 *                                 { removeReplies:[{key,fromEmail,fromName,subject,receivedAt}], restoreReplies:[key] }
 *                                     an email from one of the project's contacts that is not about this
 *                                     project (not for a project collected from a mailbox, which has
 *                                     removeThreads): the response report stops listing it, for everyone, and
 *                                     Home stops counting it. Kept as { key: {from,name,subject,at,by,on} } so
 *                                     it can be put back; its note, completed mark and kept reading stay.
 *                                     → also { removedReplies }
 *                                 { takeOff:[{key,address}], putBack:[{key,address}] }   a property a reply
 *                                     is not about after all (another broker handles it, or the reader placed
 *                                     it there by mistake): the reply stops listing it. Kept by reply key as
 *                                     { key: [address] }; the property records are not touched.
 *                                     → also { offReply }
 *                                 { addDrafts:[{email,name,subject}], subjects?:[..], dropDrafts?:[key] }
 *                                     more outreach for a project that is already saved: the drafts not
 *                                     in it yet are added and nothing in it is replaced. dropDrafts are
 *                                     the keys an earlier add returned: those never opened are taken out
 *                                     first, for when the same drafts are generated again.
 *                                     → also { draftsAdded, addedKeys, draftCount, drafts }
 *                                 { checklist:[..] } / { survey:{..} | null }   replace what the project
 *                                     is collecting, or the survey it is for (null clears the survey)
 *                                 { surveyFiles: { want, note } | null }   the files the client wants of each property
 *                                     ('flyer' | 'floorplan' | 'both' | 'photos', and a line of instructions): kept in the
 *                                     survey as `files`, the rest of it untouched; null clears it
 *                                 { notesMoved: [key] }   the notes of these replies were moved to their properties' Notes
 *                                 { anonymous:{names:[..], describe?} | null }   mark the outreach anonymous, or not
 *                                 { claim: true | false }   true puts a project that has no owner (saved before
 *                                     sign-in was required) on the signed-in person's list; a project that is
 *                                     someone else's is refused (409). false takes it off again: only for the
 *                                     person who added it that way. → also { owner, claimed }
 *                                 { outreachCompletedAt: true | null }   the outreach is finished (Home's
 *                                     "Outreach completed"): true stamps the time, null clears it (Move back
 *                                     to active). This is NOT `completed`, which is the list of reply keys
 *                                     marked completed on Review Emails. → also { outreachCompletedAt }
 *                                 { followups: { key: { sent:{n,kind,src,edited,v} } | { replied:{at} } | { call:{note}|null }
 *                                                      | { done:bool } | { read:{..}|null } } }
 *                                     the follow-up log by thread key (shared/followup.js applyLog);
 *                                     the answer carries the whole log as it now stands
 *   DELETE /api/projects/{id}   → delete a project
 *
 * Every route needs a signed-in TSG user (shared/auth.js). A project is saved under the
 * signed-in person's email; the list is the whole team's unless ?owner= narrows it.
 * Deleting a project also removes its property records (shared/records.js), the files kept
 * with them (shared/files.js) and its shares (shared/shares.js).
 *
 * Debug: set DEBUG_RESPONSE=true on the SWA to include error detail in responses.
 */

const { app } = require('@azure/functions');
const { getClient, ensureTable, newId, PARTITION } = require('../shared/store');
const records = require('../shared/records');
const files = require('../shared/files');
const shares = require('../shared/shares');
const { requireUser } = require('../shared/auth');
const { HttpError, track } = require('../shared/http');
const plan = require('../shared/plan');
const templateNotice = require('../shared/templatenotice');
const followup = require('../shared/followup');
const dashboard = require('../shared/dashboard');

const LIMITS = {
  name: 120,
  subject: 500,
  email: 254,
  contactName: 120,
  maxDrafts: 500,
  maxSubjects: 50,
  listTop: 200,
  replyKey: 800,     // "email|normalized subject" — subjects can be long address lists
  noteText: 1000,
  maxThreads: 100,   // email threads in a project collected from a mailbox
  threadsBudget: 30000, // one table text property holds about 32,000 characters
  // Azure Table caps a single string property at 64 KB; keep the serialized
  // completed/notes JSON safely under it rather than failing on the write.
  jsonBudget: 60000,
};

const clean = (v, max) =>
  String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max);

// "RE: FW: 100 Main St" and "100 Main St" are one thread (the page does the same).
const threadSubject = s => String(s || '').replace(/^\s*((re|fw|fwd)\s*:\s*)+/i, '').trim().toLowerCase();
const threadKey = d => `${d.email}|${threadSubject(d.subject)}`;
const isoDate = v => { const t = Date.parse(String(v || '')); return Number.isFinite(t) ? new Date(t).toISOString() : ''; };
const parseJson = (text, fallback) => { try { const v = JSON.parse(text || ''); return v && typeof v === 'object' ? v : fallback; } catch (err) { return fallback; } };
// A reply key can be a long list of addresses; the time a thread was completed at is kept under a short form of it.
// A property taken off a reply is kept by its address as it was shown. Two spellings are one.
const OFF_MAX = 40;
// Emails taken off a project's response report: enough for a busy contact, and well inside one table property.
const REMOVED_MAX = 150;
const offName = a => String(a || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
const keyHash = key => require('crypto').createHash('sha1').update(String(key)).digest('hex').slice(0, 14);
// The survey as the list shows it: its title, market and client, and the template's name.
const surveyHead = text => {
  const s = parseJson(text, null);
  if (!s) return null;
  const head = { title: s.title || '', market: s.market || '', client: s.client || '', size: s.size || '', template: s.template ? s.template.name || '' : '', industry: s.template ? s.template.industry || '' : '' };
  if (s.files) head.files = s.files;      // the files the client wants: said wherever a property's files are worked
  return head;
};
const parseList = text => { const v = parseJson(text, []); return Array.isArray(v) ? v : []; };

// A draft that was sent: from the tool (the person's own mailbox, through Microsoft Graph),
// opened in Outlook and sent there, or marked sent by hand. It is kept on the draft itself, as briefly as it can be, since
// every draft of a project shares one table property: the time to the second, who sent it only
// when that is not the project's owner, and `via` only when it did not go from the tool.
const DRAFTS_BUDGET = 32000;       // what one table text property holds
const TOO_MANY_DRAFTS = 'This project holds too many drafts to keep that with them.';
const EMAIL_SHAPE = /^[^\s@<>(),;:"]+@[^\s@<>(),;:"]+\.[^\s@<>(),;:"]+$/;
const wasSent = d => !!(d && (d.sentAt || d.opened));
function markSent(d, via, at, user, owner) {
  d.sentAt = String(at).replace(/\.\d+Z$/, 'Z');
  if (user && user.email && user.email !== String(owner || '').toLowerCase()) d.sentBy = user.email; else delete d.sentBy;
  if (via === 'outlook' || via === 'manual') d.via = via; else delete d.via;
}
function markUnsent(d) {
  delete d.sentAt; delete d.sentBy; delete d.via;
  d.opened = false; d.openedAt = '';
}
/** The drafts as they are handed out: a sent one says when, by whom and how. One only opened in Outlook, from before sends were kept, counts as sent then. */
function outDrafts(drafts, owner) {
  return (Array.isArray(drafts) ? drafts : []).map(d => {
    if (!d || typeof d !== 'object') return d;
    if (d.sentAt) return Object.assign({}, d, { sentBy: d.sentBy || owner || '', via: d.via || 'tool' });
    if (d.opened) return Object.assign({}, d, { sentAt: d.openedAt || '', sentBy: owner || '', via: 'outlook' });
    return d;
  });
}

const TOO_MUCH_SUBJECT = 'The subjects of these emails are too long to keep together — clear some.';

const json = (status, body) => ({
  status,
  headers: { 'Content-Type': 'application/json' },
  body: JSON.stringify(body),
});

const debugInfo = (err) =>
  process.env.DEBUG_RESPONSE === 'true' ? String(err && err.message).slice(0, 600) : undefined;

app.http('projects', {
  methods: ['GET', 'POST', 'PUT', 'PATCH', 'DELETE'],
  authLevel: 'anonymous',
  route: 'projects/{id?}',
  handler: async (request, context) => {
    try {
      const user = await requireUser(request);
      await ensureTable();
      const id = request.params.id || '';

      if (request.method === 'GET' && !id) return await listProjects(request);
      if (request.method === 'GET') return await getProject(id);
      if (request.method === 'POST') return await createProject(request, user);
      if (request.method === 'PUT') return await replaceProject(request, id, user);
      if (request.method === 'PATCH') return await patchProject(request, id, user);
      if (request.method === 'DELETE') return await deleteProject(id);
      return json(405, { ok: false, error: 'Method not allowed.' });
    } catch (err) {
      // Signed out, or sign-in not set up: say so plainly so the page can ask for it.
      if (err instanceof HttpError) return json(err.status, { ok: false, error: err.message, code: err.code, debug: debugInfo({ message: err.detail || err.message }) });
      context.error('projects API error:', err.message);
      const status = err.statusCode === 503 ? 503 : 500;
      const shown = status === 503
          ? 'Project storage is not configured yet. Add STORAGE_CONNECTION_STRING in the Static Web App settings.'
          : 'Something went wrong saving or loading projects.';
      if (status >= 500) await track(request, status, '', err, shown);   // on the Errors list, with what went wrong underneath
      return json(status, {
        ok: false,
        error: shown,
        debug: debugInfo(err),
      });
    }
  },
});

async function listProjects(request) {
  // ?owner=email narrows the list to projects saved while signed in as that user
  const owner = clean(request.query.get('owner') || '', LIMITS.email).toLowerCase();
  const withSummary = request.query.get('summary') === '1';
  // Saved before sign-in was required, a project has no owner, so it is on nobody's own list:
  // &unclaimed=1 keeps those beside the person's own, for them to find theirs among.
  const withUnclaimed = request.query.get('unclaimed') === '1';
  const client = getClient();
  const items = [];
  const active = [];      // the rows of the projects a summary is worked out for
  const iter = client.listEntities({ queryOptions: { filter: `PartitionKey eq '${PARTITION}'` } });
  for await (const e of iter) {
    const savedBy = String(e.owner || '').trim().toLowerCase();
    if (owner && savedBy !== owner && !(withUnclaimed && !savedBy)) continue;
    // Home's numbers are for the projects asked for: not for the unowned ones listed beside a person's own.
    if (withSummary && !e.outreachCompletedAt && !(owner && !savedBy)) active.push(e);
    let opened = 0;
    try { opened = JSON.parse(e.draftsJson || '[]').filter(wasSent).length; } catch (err) {}
    items.push({
      id: e.rowKey,
      name: e.name || '(unnamed)',
      owner: e.owner || '',
      // No owner: saved before sign-in was required. claimed: its owner took it from those.
      unclaimed: !savedBy,
      claimed: !!(savedBy && e.ownerClaimedAt),
      createdAt: e.createdAt || '',
      draftCount: e.draftCount || 0,
      openedCount: opened,
      sentCount: opened,       // the drafts sent from the tool, or opened in Outlook
      propertyCount: e.propertyCount || 0,
      collected: !!e.collected,
      // What the outreach is collecting for: the survey's name and market, and how many items it asks for.
      survey: surveyHead(e.surveyJson),
      checklistCount: parseJson(e.checklistJson, []).length || 0,
      anonymous: !!e.anonymousJson,
      // The outreach is finished (Home's "Outreach completed"); empty while it is active.
      outreachCompletedAt: e.outreachCompletedAt || '',
      // Shared with a broker: 'open' while they are choosing, 'finished' once they have marked it so.
      share: e.shareState ? { state: e.shareState, at: e.shareAt || '', by: e.shareBy || '', draftAt: e.shareDraftAt || '', draftBy: e.shareDraftBy || '' } : null,
    });
    if (items.length >= LIMITS.listTop) break;
  }
  // Home's numbers, from what is kept with each project. One that cannot be worked out is left
  // without them: the project is listed all the same.
  if (withSummary && active.length) {
    const tz = parseInt(request.query.get('tz') || '0', 10);
    const found = await dashboard.summaries(active, { now: Date.now(), offset: Number.isFinite(tz) && Math.abs(tz) <= 14 * 60 ? tz : 0 });
    for (const item of items) if (found.has(item.id)) item.summary = found.get(item.id);
  }
  // RowKeys are reverse-chronological, so iteration order is already newest first
  return json(200, { ok: true, projects: items });
}

async function getProject(id) {
  const client = getClient();
  try {
    const e = await client.getEntity(PARTITION, id);
    let drafts = [];
    try { drafts = JSON.parse(e.draftsJson || '[]'); } catch (err) {}
    let subjects = [];
    try { subjects = JSON.parse(e.subjectsJson || '[]'); } catch (err) {}
    let completed = [];
    try { completed = JSON.parse(e.completedJson || '[]'); } catch (err) {}
    let notes = {};
    try { notes = JSON.parse(e.notesJson || '{}') || {}; } catch (err) {}
    // When each completed thread was completed: the time its reply was received, by reply key.
    const at = parseJson(e.completedAtJson, {});
    const completedAt = {};
    for (const k of completed) if (typeof k === 'string' && at[keyHash(k)]) completedAt[k] = at[keyHash(k)];
    return json(200, {
      ok: true,
      project: {
        id: e.rowKey, name: e.name, owner: e.owner || '', createdAt: e.createdAt, subjects, drafts: outDrafts(drafts, e.owner), completed, completedAt, notes,
        collect: e.collected ? parseJson(e.collectJson, {}) : null,
        checklist: parseList(e.checklistJson),
        survey: parseJson(e.surveyJson, null),
        anonymous: parseJson(e.anonymousJson, null),
        template: parseJson(e.templateJson, null),
        profile: parseJson(e.profileJson, null),
        followups: parseJson(e.followupsJson, {}),
        offReply: parseJson(e.offReplyJson, {}),
        removedReplies: parseJson(e.removedRepliesJson, {}),
        outreachCompletedAt: e.outreachCompletedAt || '',
      },
    });
  } catch (err) {
    if (err.statusCode === 404) return json(404, { ok: false, error: 'Project not found.' });
    throw err;
  }
}

// Shared body parsing for POST (create) and PUT (replace).
// Returns { error } on a validation failure, otherwise { name, drafts, subjects }.
async function readProjectBody(request, user) {
  let body = {};
  try { body = await request.json(); } catch (err) {}

  const name = clean(body.name, LIMITS.name);
  if (!name) return { error: 'Project name is required.' };

  const rawDrafts = Array.isArray(body.drafts) ? body.drafts.slice(0, LIMITS.maxDrafts) : [];
  const drafts = rawDrafts
    .map(d => ({
      email: clean(d.email, LIMITS.email).toLowerCase(),
      name: clean(d.name, LIMITS.contactName),
      subject: clean(d.subject, LIMITS.subject),
      opened: false,
      openedAt: '',
    }))
    .filter(d => d.email);
  if (!drafts.length) return { error: 'No drafts with an email address were provided.' };

  const subjects = (Array.isArray(body.subjects) ? body.subjects : [])
    .slice(0, LIMITS.maxSubjects)
    .map(s => clean(s, LIMITS.subject))
    .filter(Boolean);

  // Whose project it is comes from the sign-in, never from the request.
  const owner = user.email;

  // What the outreach is collecting, and the survey it is for. Left out → not sent (kept as it is on a PUT).
  const planOf = {};
  if (Array.isArray(body.checklist)) planOf.checklist = plan.cleanChecklist(body.checklist);
  if ('survey' in body) planOf.survey = plan.cleanSurvey(body.survey);
  if ('anonymous' in body) planOf.anonymous = plan.cleanAnonymous(body.anonymous);
  if ('profile' in body) planOf.profile = plan.cleanProfileUse(body.profile);
  if ('template' in body) planOf.template = plan.cleanTemplateUse(body.template);

  // Collected from a mailbox: where and when the emails were found, and one draft per thread.
  let collect = null;
  if (body.collect && typeof body.collect === 'object' && !Array.isArray(body.collect)) {
    const since = isoDate(body.collect.since);
    if (!since) return { error: 'Choose the date to look from.' };
    collect = { since, until: isoDate(body.collect.until), folder: clean(body.collect.folder, 120), words: clean(body.collect.words, 300) };
    const seen = new Set();
    const threads = drafts.filter(d => !seen.has(threadKey(d)) && seen.add(threadKey(d)));
    if (threads.length > LIMITS.maxThreads) return { error: `A project holds up to ${LIMITS.maxThreads} email threads — clear some.` };
    if (JSON.stringify(threads).length > LIMITS.threadsBudget) return { error: TOO_MUCH_SUBJECT };
    return { name, drafts: threads, subjects, owner, collect, plan: planOf };
  }

  return { name, drafts, subjects, owner, plan: planOf };
}

// The checklist and survey columns of a project row, for what was sent.
function planColumns(p) {
  const out = {};
  if (p && p.checklist) out.checklistJson = JSON.stringify(p.checklist);
  if (p && 'survey' in p) out.surveyJson = p.survey ? JSON.stringify(p.survey) : '';
  if (p && 'anonymous' in p) out.anonymousJson = p.anonymous ? JSON.stringify(p.anonymous) : '';
  if (p && 'template' in p) out.templateJson = p.template ? JSON.stringify(p.template) : '';      // (this tool's own: the Market Survey tool does not read it)
  if (p && 'profile' in p) out.profileJson = p.profile ? JSON.stringify(p.profile) : '';         // what it took from its client's profile (this tool's own too)
  return out;
}

// One project to a name. A project is named from its details (client, market, type), so two under
// one name are the same outreach started twice: the second is refused, whoever saved the first.
const nameKey = s => String(s || '').toLowerCase().replace(/\s+/g, ' ').trim();
async function sameName(name) {
  const want = nameKey(name);
  const rows = getClient().listEntities({ queryOptions: { filter: `PartitionKey eq '${PARTITION}'`, select: ['RowKey', 'name', 'owner'] } });
  for await (const e of rows) if (nameKey(e.name) === want) return { id: String(e.rowKey), name: String(e.name || ''), owner: String(e.owner || '') };
  return null;
}

async function createProject(request, user) {
  const parsed = await readProjectBody(request, user);
  if (parsed.error) return json(400, { ok: false, error: parsed.error });
  const same = await sameName(parsed.name);
  if (same) {
    const whose = same.owner && same.owner !== user.email ? ` by ${same.owner}` : '';
    return json(409, { ok: false, error: `A project named “${same.name}” is already saved${whose}. Add to that project, or change the details.`, duplicate: same });
  }

  const id = newId();
  const entity = {
    partitionKey: PARTITION,
    rowKey: id,
    name: parsed.name,
    owner: parsed.owner,
    createdAt: new Date().toISOString(),
    draftCount: parsed.drafts.length,
    draftsJson: JSON.stringify(parsed.drafts),
    subjectsJson: JSON.stringify(parsed.subjects),
  };
  Object.assign(entity, planColumns(parsed.plan));
  if (parsed.collect) {
    entity.collected = true;
    entity.collectJson = JSON.stringify(parsed.collect);
  }
  await getClient().createEntity(entity);
  // A new project started with an email of the person's own, not a saved template: the admins who keep the templates are told.
  const notice = parsed.collect ? undefined : await templateNotice.send(request, { id, name: parsed.name, owner: parsed.owner }, parsed.plan && parsed.plan.template);
  return json(200, Object.assign({ ok: true, id, drafts: outDrafts(parsed.drafts, parsed.owner) }, notice ? { templateNotice: notice } : {}));
}

// Regenerating drafts updates the project in place instead of writing a second
// row for the same send. Contacts that already opened a draft, or were sent one,
// keep that as long as they are still on the regenerated list. createdAt is untouched.
async function replaceProject(request, id, user) {
  if (!id) return json(400, { ok: false, error: 'Project id is required.' });

  const parsed = await readProjectBody(request, user);
  if (parsed.error) return json(400, { ok: false, error: parsed.error });

  const client = getClient();
  let entity;
  try {
    entity = await client.getEntity(PARTITION, id);
  } catch (err) {
    if (err.statusCode === 404) return json(404, { ok: false, error: 'Project not found.' });
    throw err;
  }

  let previous = [];
  try { previous = JSON.parse(entity.draftsJson || '[]'); } catch (err) {}
  const openedBefore = new Map();
  const sentBefore = new Map();
  previous.forEach(d => {
    if (d && d.opened) openedBefore.set(d.email, d.openedAt || '');
    // (of two sends to one address, the later one is what the person is told)
    if (d && d.sentAt && !(sentBefore.has(d.email) && sentBefore.get(d.email).sentAt > d.sentAt)) sentBefore.set(d.email, d);
  });

  const drafts = parsed.drafts.map(d => {
    const out = openedBefore.has(d.email) ? Object.assign({}, d, { opened: true, openedAt: openedBefore.get(d.email) }) : Object.assign({}, d);
    const was = sentBefore.get(d.email);
    if (was) {
      out.sentAt = was.sentAt;
      if (was.sentBy) out.sentBy = was.sentBy;
      if (was.via) out.via = was.via;
    }
    return out;
  });

  // Merge update: completedJson / notesJson from the response report are untouched.
  const update = {
    partitionKey: PARTITION,
    rowKey: id,
    name: parsed.name,
    draftCount: drafts.length,
    draftsJson: JSON.stringify(drafts),
    subjectsJson: JSON.stringify(parsed.subjects),
  };
  Object.assign(update, planColumns(parsed.plan));
  if (!entity.owner) update.owner = parsed.owner; // a project saved before sign-in was required takes the first person to update it
  if (update.draftsJson.length > DRAFTS_BUDGET && update.draftsJson.length > String(entity.draftsJson || '').length) {
    // (a list that fitted before still fits without the marks carried over: the save is not refused for them)
    update.draftsJson = JSON.stringify(parsed.drafts);
  }
  await client.updateEntity(update, 'Merge');
  return json(200, { ok: true, id, drafts: outDrafts(JSON.parse(update.draftsJson), entity.owner || update.owner) });
}

async function deleteProject(id) {
  if (!id) return json(400, { ok: false, error: 'Project id is required.' });
  try {
    await getClient().deleteEntity(PARTITION, id);
  } catch (err) {
    if (err.statusCode === 404) return json(404, { ok: false, error: 'Project not found.' });
    throw err;
  }
  // The project's property records go with it. The project itself is already gone, so a
  // failure here is not reported as a failed delete.
  try { await records.removeAll(id); } catch (err) { /* left behind; harmless without the project */ }
  try { await files.removeProject(id); } catch (err) { /* likewise */ }
  try { await shares.removeAll(id); } catch (err) { /* likewise */ }
  try { await require('../shared/replyemails').removeAll(id); } catch (err) { /* likewise */ }
  try { await require('../shared/replyreads').removeAll(id); } catch (err) { /* likewise */ }
  return json(200, { ok: true, id });
}

// Incremental updates from the page: opened drafts (Generate Emails), and the
// response report's completed marks and per-reply notes. A body may combine them.
async function patchProject(request, id, user) {
  if (!id) return json(400, { ok: false, error: 'Project id is required.' });
  let body = {};
  try { body = await request.json(); } catch (err) {}

  const cleanKeys = (arr) => (Array.isArray(arr) ? arr : [])
    .map(k => clean(k, LIMITS.replyKey))
    .filter(Boolean);

  const openedEmails = (Array.isArray(body.openedEmails) ? body.openedEmails : [])
    .map(e => clean(e, LIMITS.email).toLowerCase())
    .filter(Boolean);
  const addCompleted = cleanKeys(body.addCompleted);
  const removeCompleted = cleanKeys(body.removeCompleted);
  const noteEntries = (body.notes && typeof body.notes === 'object' && !Array.isArray(body.notes))
    ? Object.keys(body.notes)
        .map(k => [clean(k, LIMITS.replyKey), clean(body.notes[k], LIMITS.noteText)])
        .filter(([k]) => k)
    : [];
  // Notes of replies that were moved to their properties' Notes (the one Notes box a property has): the reply's
  // own note is cleared, and the reply is still known to have been heard from.
  const notesMoved = cleanKeys(body.notesMoved);

  const addThreads = (Array.isArray(body.addThreads) ? body.addThreads : []).slice(0, LIMITS.maxThreads)
    .map(d => ({
      email: clean(d && d.email, LIMITS.email).toLowerCase(),
      name: clean(d && d.name, LIMITS.contactName),
      subject: clean(d && d.subject, LIMITS.subject),
      opened: false,
      openedAt: '',
    }))
    .filter(d => d.email);

  // Threads to take out of a collected project, by key. A key is lower case, as the page and threadKey build it.
  const removeThreads = Array.from(new Set(cleanKeys(body.removeThreads).slice(0, LIMITS.maxThreads)));

  // Emails that are not about this project, taken off its response report or put back: by reply key.
  const removeReplies = (Array.isArray(body.removeReplies) ? body.removeReplies : []).slice(0, REMOVED_MAX)
    .map(x => ({
      key: clean(x && x.key, LIMITS.replyKey),
      from: clean(x && x.fromEmail, LIMITS.email).toLowerCase(),
      name: clean(x && x.fromName, LIMITS.contactName),
      subject: clean(x && x.subject, 200),
      at: isoDate(x && x.receivedAt),
    }))
    .filter(x => x.key);
  const restoreReplies = cleanKeys(body.restoreReplies).slice(0, REMOVED_MAX);

  // Properties taken off a reply, or put back on it: [{ key, address }].
  const offPairs = list => (Array.isArray(list) ? list : []).slice(0, OFF_MAX)
    .map(x => [clean(x && x.key, LIMITS.replyKey), clean(x && x.address, 255)])
    .filter(([k, a]) => k && a);
  const takeOff = offPairs(body.takeOff), putBack = offPairs(body.putBack);

  const addDrafts = (Array.isArray(body.addDrafts) ? body.addDrafts : []).slice(0, LIMITS.maxDrafts)
    .map(d => ({
      email: clean(d && d.email, LIMITS.email).toLowerCase(),
      name: clean(d && d.name, LIMITS.contactName),
      subject: clean(d && d.subject, LIMITS.subject),
      opened: false,
      openedAt: '',
    }))
    .filter(d => d.email);
  const dropDrafts = new Set((Array.isArray(body.dropDrafts) ? body.dropDrafts : []).slice(0, LIMITS.maxDrafts)
    .map(k => clean(k, LIMITS.replyKey)).filter(Boolean));
  const addSubjects = (Array.isArray(body.subjects) ? body.subjects : []).slice(0, LIMITS.maxSubjects)
    .map(s => clean(s, LIMITS.subject)).filter(Boolean);

  // Drafts worked in the draft list: corrected (who it goes to, the subject), sent, or marked not sent.
  const setDrafts = (Array.isArray(body.setDrafts) ? body.setDrafts : []).slice(0, LIMITS.maxDrafts)
    .filter(x => x && typeof x === 'object')
    .map(x => {
      const item = { key: clean(x.key, LIMITS.replyKey).toLowerCase() };
      if ('email' in x) item.email = clean(x.email, LIMITS.email).toLowerCase();
      if ('name' in x) item.name = clean(x.name, LIMITS.contactName);
      if ('subject' in x) item.subject = clean(x.subject, LIMITS.subject);
      if (x.sent === 'tool' || x.sent === 'outlook' || x.sent === 'manual' || x.sent === false) item.sent = x.sent;
      if (item.sent) item.at = isoDate(x.at);
      return item;
    })
    .filter(x => x.key && ('email' in x || 'name' in x || 'subject' in x || 'sent' in x));

  const planOf = {};
  if (Array.isArray(body.checklist)) planOf.checklist = plan.cleanChecklist(body.checklist);
  if ('survey' in body) planOf.survey = plan.cleanSurvey(body.survey);
  if ('anonymous' in body) planOf.anonymous = plan.cleanAnonymous(body.anonymous);
  if ('profile' in body) planOf.profile = plan.cleanProfileUse(body.profile);
  // The files the client wants, changed on their own (from a property card or the Project Report): the rest of
  // the project's details stay as they are. null clears it.
  const filesWant = 'surveyFiles' in body && !('survey' in body) ? { files: plan.cleanFiles(body.surveyFiles) } : null;
  const planning = Object.keys(planOf).length > 0 || !!filesWant;
  const followupPatch = body.followups && typeof body.followups === 'object' && !Array.isArray(body.followups) && Object.keys(body.followups).length ? body.followups : null;
  // "Outreach completed" on Home. Its own field: `completed` (addCompleted / removeCompleted) is the
  // reply keys marked completed on Review Emails, and is not touched by this.
  const finishing = 'outreachCompletedAt' in body;
  // A project with no owner taken onto the signed-in person's list, or put back.
  const claiming = body.claim === true || body.claim === false;

  if (!claiming && !openedEmails.length && !setDrafts.length && !addCompleted.length && !removeCompleted.length && !noteEntries.length && !notesMoved.length && !addThreads.length && !removeThreads.length && !addDrafts.length && !planning && !followupPatch && !takeOff.length && !putBack.length && !removeReplies.length && !restoreReplies.length && !finishing) {
    return json(400, { ok: false, error: 'Nothing to update — provide openedEmails, setDrafts, addCompleted, removeCompleted, notes, addThreads, removeThreads, addDrafts, checklist, survey, surveyFiles, anonymous, followups, takeOff, putBack, removeReplies, restoreReplies, outreachCompletedAt or claim.' });
  }

  const client = getClient();
  let entity;
  try {
    entity = await client.getEntity(PARTITION, id);
  } catch (err) {
    if (err.statusCode === 404) return json(404, { ok: false, error: 'Project not found.' });
    throw err;
  }

  const update = Object.assign({ partitionKey: PARTITION, rowKey: id }, planColumns(planOf));
  if (filesWant) {
    const kept = parseJson(entity.surveyJson, null) || {};
    if (filesWant.files) kept.files = filesWant.files; else delete kept.files;
    const survey = plan.cleanSurvey(kept);
    update.surveyJson = survey ? JSON.stringify(survey) : '';
  }

  // Whose project it is. One saved before sign-in was required has no owner and is on nobody's
  // list: the person it belongs to takes it. Someone else's project is never taken, and only a
  // project that was taken this way can be put back, by the person who took it.
  let owned;
  if (claiming) {
    const savedBy = String(entity.owner || '').trim().toLowerCase();
    if (body.claim) {
      if (savedBy && savedBy !== user.email) return json(409, { ok: false, error: `This project is already on ${entity.owner}'s list.`, owner: entity.owner });
      if (!savedBy) { update.owner = user.email; update.ownerClaimedAt = new Date().toISOString(); }
      owned = { owner: user.email, claimed: !savedBy || !!entity.ownerClaimedAt };
    } else {
      if (savedBy && (savedBy !== user.email || !entity.ownerClaimedAt)) {
        return json(savedBy === user.email ? 400 : 409, { ok: false, error: savedBy === user.email
          ? 'This project was saved under your account, so it stays on your list.'
          : `This project is on ${entity.owner}'s list.` });
      }
      if (savedBy) { update.owner = ''; update.ownerClaimedAt = ''; }
      owned = { owner: '', claimed: false };
    }
  }

  // The time is the server's, and a project already marked keeps the time it was marked at.
  if (finishing) {
    const on = body.outreachCompletedAt !== null && body.outreachCompletedAt !== false && body.outreachCompletedAt !== '';
    update.outreachCompletedAt = on ? entity.outreachCompletedAt || new Date().toISOString() : '';
    update.outreachCompletedBy = on ? entity.outreachCompletedBy || user.email : '';
  }

  if (openedEmails.length) {
    let drafts = [];
    try { drafts = JSON.parse(entity.draftsJson || '[]'); } catch (err) {}
    const now = new Date().toISOString();
    const set = new Set(openedEmails);
    drafts.forEach(d => {
      if (set.has(d.email) && !d.opened) {
        d.opened = true;
        d.openedAt = now;
      }
    });
    update.draftsJson = JSON.stringify(drafts);
  }

  // A draft worked in the draft list. It is found by the key it was saved under; what is corrected
  // on it (who it goes to, its subject) is what the response report then looks for replies to.
  let draftsSet, draftsMissing;
  if (setDrafts.length) {
    let drafts = [];
    try { drafts = JSON.parse(update.draftsJson || entity.draftsJson || '[]'); } catch (err) {}
    const now = new Date().toISOString();
    const soon = Date.now() + 5 * 60 * 1000;
    let subjects = null;
    draftsMissing = [];
    for (const item of setDrafts) {
      const d = drafts.find(x => x && threadKey(x) === item.key);
      if (!d) { draftsMissing.push(item.key); continue; }
      if ('email' in item || 'subject' in item) {
        const email = 'email' in item ? item.email : d.email;
        const subject = 'subject' in item ? item.subject : d.subject;
        if (!EMAIL_SHAPE.test(email)) return json(400, { ok: false, error: `“${email || 'An empty To line'}” is not an email address.` });
        const key = threadKey({ email, subject });
        if (key !== item.key && drafts.some(x => x !== d && threadKey(x) === key)) {
          return json(409, { ok: false, error: `Another draft of this project already goes to ${email} with that subject.` });
        }
        if (subject && subject !== d.subject) {
          if (!subjects) subjects = parseList(entity.subjectsJson);
          if (subjects.indexOf(subject) === -1) subjects.push(subject);
        }
        d.email = email;
        d.subject = subject;
      }
      if ('name' in item) d.name = item.name;
      if (item.sent === false) markUnsent(d);
      else if (item.sent) {
        // The time is the server's. A mark carried over from an earlier generate keeps the time it was sent at.
        const at = item.at && Date.parse(item.at) <= soon ? item.at : now;
        markSent(d, item.sent, at, user, entity.owner);
      }
    }
    update.draftsJson = JSON.stringify(drafts);
    if (update.draftsJson.length > DRAFTS_BUDGET && update.draftsJson.length > String(entity.draftsJson || '').length) {
      return json(400, { ok: false, error: TOO_MANY_DRAFTS });
    }
    if (subjects) update.subjectsJson = JSON.stringify(subjects.slice(-LIMITS.maxSubjects));
    draftsSet = true;
  }

  // More outreach for a saved project: the drafts that are not in it yet are added to it.
  let draftsAdded, addedKeys;
  if (addDrafts.length) {
    let drafts = [];
    try { drafts = JSON.parse(update.draftsJson || entity.draftsJson || '[]'); } catch (err) {}
    // Generated again in the same sitting: what that sitting added before and never opened goes,
    // and is added afresh. A draft that was sent (or opened in Outlook) stays.
    if (dropDrafts.size) drafts = drafts.filter(d => wasSent(d) || !dropDrafts.has(threadKey(d)));
    const have = new Set(drafts.map(threadKey));
    const fresh = addDrafts.filter(d => !have.has(threadKey(d)) && have.add(threadKey(d)));
    const most = entity.collected ? LIMITS.maxThreads : LIMITS.maxDrafts;
    if (drafts.length + fresh.length > most) {
      return json(400, { ok: false, error: `A project holds up to ${most} ${entity.collected ? 'email threads' : 'drafts'} — this one has ${drafts.length}. Save these as a new project.` });
    }
    drafts = drafts.concat(fresh);
    update.draftsJson = JSON.stringify(drafts);
    if (update.draftsJson.length > DRAFTS_BUDGET) {
      return json(400, { ok: false, error: 'This project cannot hold that many more drafts. Save these as a new project.' });
    }
    update.draftCount = drafts.length;
    draftsAdded = fresh.length;
    addedKeys = fresh.map(threadKey);
    if (addSubjects.length) {
      let subjects = [];
      try { subjects = JSON.parse(update.subjectsJson || entity.subjectsJson || '[]'); } catch (err) {}
      update.subjectsJson = JSON.stringify(Array.from(new Set(subjects.concat(addSubjects))).slice(0, LIMITS.maxSubjects));
    }
  }

  let added;
  if (addThreads.length) {
    // Only a project that was collected from a mailbox takes more threads: a project sent from
    // this tool is the list it was sent to.
    if (!entity.collected) return json(400, { ok: false, error: 'Emails can only be added to a project that was collected from a mailbox.' });
    let drafts = [];
    try { drafts = JSON.parse(update.draftsJson || entity.draftsJson || '[]'); } catch (err) {}
    const have = new Set(drafts.map(threadKey));
    const fresh = addThreads.filter(d => !have.has(threadKey(d)) && have.add(threadKey(d)));
    if (drafts.length + fresh.length > LIMITS.maxThreads) {
      return json(400, { ok: false, error: `A project holds up to ${LIMITS.maxThreads} email threads — this one has ${drafts.length}.` });
    }
    drafts = drafts.concat(fresh);
    added = fresh.length;
    update.draftsJson = JSON.stringify(drafts);
    if (update.draftsJson.length > LIMITS.threadsBudget) return json(400, { ok: false, error: TOO_MUCH_SUBJECT });
    update.draftCount = drafts.length;
    // Looking further back than before: later checks start from the earlier date.
    const collect = parseJson(entity.collectJson, {});
    const since = isoDate(body.since);
    if (since && (!collect.since || since < collect.since)) {
      collect.since = since;
      update.collectJson = JSON.stringify(collect);
    }
  }

  if (addCompleted.length || removeCompleted.length) {
    let completed = [];
    try { completed = JSON.parse(entity.completedJson || '[]'); } catch (err) {}
    const set = new Set(completed.filter(k => typeof k === 'string'));
    addCompleted.forEach(k => set.add(k));
    removeCompleted.forEach(k => set.delete(k));
    const completedJson = JSON.stringify(Array.from(set));
    if (completedJson.length > LIMITS.jsonBudget) {
      return json(400, { ok: false, error: 'This project has too many completed marks to store.' });
    }
    update.completedJson = completedJson;
    const at = parseJson(entity.completedAtJson, {});
    const given = body.completedAt && typeof body.completedAt === 'object' && !Array.isArray(body.completedAt) ? body.completedAt : {};
    addCompleted.forEach(k => { const t = isoDate(given[k]); if (t) at[keyHash(k)] = t; else delete at[keyHash(k)]; });
    removeCompleted.forEach(k => { delete at[keyHash(k)]; });
    const kept = new Set(Array.from(set).map(keyHash));
    for (const h of Object.keys(at)) if (!kept.has(h)) delete at[h];
    update.completedAtJson = JSON.stringify(at);
  }

  if (noteEntries.length || notesMoved.length) {
    let notes = {};
    try { notes = JSON.parse(entity.notesJson || '{}') || {}; } catch (err) {}
    noteEntries.forEach(([k, text]) => {
      if (text) notes[k] = text;
      else delete notes[k]; // an emptied note is removed, keeping the map small
    });
    if (notesMoved.length) {
      const moved = new Set(parseList(entity.notesMovedJson).filter(k => typeof k === 'string'));
      notesMoved.forEach(k => { if (notes[k]) { delete notes[k]; moved.add(k); } });
      // (kept within what one column holds: the oldest give way)
      let list = Array.from(moved).slice(-400);
      while (list.length && JSON.stringify(list).length > 30000) list = list.slice(1);
      update.notesMovedJson = JSON.stringify(list);
    }
    const notesJson = JSON.stringify(notes);
    if (notesJson.length > LIMITS.jsonBudget) {
      return json(400, { ok: false, error: 'This project has too many notes to store — shorten or clear some.' });
    }
    update.notesJson = notesJson;
  }

  // The follow-up log: what was sent to each landlord, a call, a landlord marked done, what a reply was found to do.
  let followups;
  if (followupPatch) {
    const applied = followup.applyLog(parseJson(entity.followupsJson, {}), followupPatch, user, new Date().toISOString());
    if (applied.error) return json(400, { ok: false, error: applied.error });
    followups = applied.log;
    update.followupsJson = JSON.stringify(followups);
  }

  // A property taken off a reply, or put back on it. Two spellings of one address are one entry.
  let offReply;
  if (takeOff.length || putBack.length) {
    offReply = parseJson(entity.offReplyJson, {});
    if (!offReply || typeof offReply !== 'object' || Array.isArray(offReply)) offReply = {};
    const same = (a, b) => offName(a) === offName(b);
    for (const [k, a] of takeOff) {
      const have = Array.isArray(offReply[k]) ? offReply[k] : [];
      if (!have.some(x => same(x, a)) && have.length < OFF_MAX) have.push(a);
      offReply[k] = have;
    }
    for (const [k, a] of putBack) {
      const left = (Array.isArray(offReply[k]) ? offReply[k] : []).filter(x => !same(x, a));
      if (left.length) offReply[k] = left; else delete offReply[k];
    }
    const offReplyJson = JSON.stringify(offReply);
    if (offReplyJson.length > LIMITS.jsonBudget) return json(400, { ok: false, error: 'This project has too many properties taken off its replies to store — put some back.' });
    update.offReplyJson = offReplyJson;
  }

  // An email that is not about this project: one of its contacts wrote about something else. The
  // response report stops listing it and Home stops counting it. Only the mark is kept, with enough
  // to name the email in the list it is put back from; everything else on file for it stays.
  let removedReplies;
  if (removeReplies.length || restoreReplies.length) {
    if (entity.collected) return json(400, { ok: false, error: 'In a project collected from a mailbox, an email is taken out with Remove from project (removeThreads).' });
    removedReplies = parseJson(entity.removedRepliesJson, {});
    if (!removedReplies || typeof removedReplies !== 'object' || Array.isArray(removedReplies)) removedReplies = {};
    const now = new Date().toISOString();
    removeReplies.forEach(x => {
      if (!removedReplies[x.key]) removedReplies[x.key] = { from: x.from, name: x.name, subject: x.subject, at: x.at, by: (user && user.email) || '', on: now };
    });
    restoreReplies.forEach(k => { delete removedReplies[k]; });
    if (Object.keys(removedReplies).length > REMOVED_MAX) return json(400, { ok: false, error: `A project holds up to ${REMOVED_MAX} removed emails — put some back first.` });
    const removedRepliesJson = JSON.stringify(removedReplies);
    if (removedRepliesJson.length > LIMITS.jsonBudget) return json(400, { ok: false, error: 'This project has too many removed emails to store — put some back first.' });
    update.removedRepliesJson = removedRepliesJson;
  }

  // Email threads taken out of a collected project: ticked by mistake when it was collected. What
  // the project keeps by the thread's key goes with it, so nothing of it comes back if the same
  // thread is collected again: its completed mark, its note, its follow-up log. The property
  // records are left as they are (a property is removed in the Project Report).
  let removed;
  if (removeThreads.length) {
    if (!entity.collected) return json(400, { ok: false, error: 'Emails can only be removed from a project that was collected from a mailbox.' });
    const gone = new Set(removeThreads);
    let drafts = [];
    try { drafts = JSON.parse(update.draftsJson || entity.draftsJson || '[]'); } catch (err) {}
    const kept = drafts.filter(d => !gone.has(threadKey(d)));
    removed = drafts.length - kept.length;
    update.draftsJson = JSON.stringify(kept);
    update.draftCount = kept.length;

    const completed = parseList(update.completedJson || entity.completedJson).filter(k => typeof k === 'string' && !gone.has(k));
    update.completedJson = JSON.stringify(completed);
    const at = parseJson(update.completedAtJson || entity.completedAtJson, {});
    const notes = parseJson(update.notesJson || entity.notesJson, {});
    const log = parseJson(update.followupsJson || entity.followupsJson, {});
    const off = parseJson(update.offReplyJson || entity.offReplyJson, {});
    for (const k of gone) { delete at[keyHash(k)]; delete notes[k]; delete log[k]; delete off[k]; }
    update.notesMovedJson = JSON.stringify(parseList(update.notesMovedJson || entity.notesMovedJson).filter(k => typeof k === 'string' && !gone.has(k)));
    update.offReplyJson = JSON.stringify(off);
    if (offReply) offReply = off;
    update.completedAtJson = JSON.stringify(at);
    update.notesJson = JSON.stringify(notes);
    update.followupsJson = JSON.stringify(log);
    if (followups) followups = log;
  }

  // Taking a project is first come, first kept: if the row changed since it was read (a colleague
  // took it in the same moment), nothing is written and the page is told to look again.
  try {
    await client.updateEntity(update, 'Merge', claiming ? { etag: entity.etag } : undefined);
  } catch (err) {
    if (claiming && err.statusCode === 412) return json(409, { ok: false, error: 'This project was changed by someone else just now. Refresh the list and try again.' });
    throw err;
  }
  // The readings kept for those threads (read with AI, for the team) go too. The threads are
  // already out of the project, so a failure here is not reported as a failed removal.
  for (const k of removeThreads) { try { await require('../shared/replyreads').remove(id, k); } catch (err) { /* left behind; removed with the project */ } }
  const out = { ok: true };
  if (removed !== undefined) Object.assign(out, { removed, threadCount: update.draftCount });
  if (added !== undefined) Object.assign(out, { added, threadCount: update.draftCount });
  if (draftsAdded !== undefined) Object.assign(out, { draftsAdded, addedKeys, draftCount: update.draftCount });
  if (draftsSet || draftsAdded !== undefined) out.drafts = outDrafts(parseList(update.draftsJson), entity.owner);
  if (draftsMissing) out.draftsMissing = draftsMissing;
  if (followups) out.followups = followups;
  if (offReply) out.offReply = offReply;
  if (removedReplies) out.removedReplies = removedReplies;
  if (finishing) out.outreachCompletedAt = update.outreachCompletedAt;
  if (owned) Object.assign(out, owned);
  return json(200, out);
}
