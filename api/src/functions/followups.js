'use strict';
/**
 * /api/projects/{id}/followups — what each landlord of a project has still not given, and the
 * follow-up that asks for it (signed-in TSG users only). See shared/followup.js for the rules.
 *
 *   POST /api/projects/{id}/followups
 *     body: { threads: [{ key, firstName, replied, replyText, n, draft,
 *                         props: [{ pid, address, heard: [field keys], answered, status }] }] }
 *       key        the thread ("email|normalized subject"), handed back as given
 *       replied    the landlord has replied in this thread since the last follow-up
 *       replyText  their latest message (only for a draft; never stored)
 *       threadText the earlier emails of the thread, as the page read them from the mailbox: who
 *                  wrote each and what they typed, oldest first (only for a draft; never stored).
 *                  Context for the wording; what is asked for is still worked out by the rules
 *       n          which follow-up this would be: 1 or 2
 *       draft      true to have the email written (at most DRAFTS_PER_CALL threads a call)
 *       confidential  with draft: write the answer to a landlord who asked who the client is, when it
 *                  cannot be said (fixed wording, with the description of the client the project
 *                  keeps: anonymous.describe), instead of a follow-up
 *       props      the properties of the thread: pid of the record on file ('' for none), the
 *                  address, the fields the latest reply gave, whether the landlord has answered
 *                  at all, and 'non-affirmative' when the reply reader found the space is not
 *                  available (used only while the record on file has no status)
 *     → { ok, ai, threads: [{ key, complete, unavailable,
 *                             props: [{ pid, address, status, answered, missing: [{ text, high, parts }], ask }],
 *                             text?, by?, why?, kind?, v? }] }
 *       complete     every property has everything the checklist asks for (or is not available)
 *       unavailable  every property is marked Non-affirmative
 *       text, by     the draft and who wrote it: 'ai', or 'rules' (the standard wording); why says
 *                    why the standard wording was used when the AI was asked
 *       kind, v      the kind of email (noreply-1, noreply-2, replied, confidential) and the wording
 *                    it was written with: sent back with { sent } when it goes, for the reply rates
 *
 * Reads; stores nothing. What was sent is kept with PATCH /api/projects/{id} { followups }.
 *
 *   GET /api/followups/rates[?project={id}]
 *     → { ok, settleDays, all: [row], project?: [row] }   row: { kind, src, v, sent, replied, waiting, edited, rate }
 *     How often landlords replied to each kind and wording of email sent from Follow-ups, across every
 *     project, and for one project when asked (shared/followup.js replyRates).
 */
const { app } = require('@azure/functions');
const records = require('../shared/records');
const followup = require('../shared/followup');
const openai = require('../shared/openai');
const { projectOf } = require('../shared/project');
const { getClient, PARTITION } = require('../shared/store');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle, readJson } = require('../shared/http');
const { sanitizeText } = require('../shared/validate');
const { BY_KEY } = require('../shared/fields');

const MAX_THREADS = 300;
const DRAFTS_PER_CALL = 3;          // each is a call to the model: a few at a time stay well inside the 45 seconds a request has
const parseJson = (text, fallback) => { try { const v = JSON.parse(text || ''); return v && typeof v === 'object' ? v : fallback; } catch (e) { return fallback; } };

function cleanThread(raw) {
  const t = raw && typeof raw === 'object' ? raw : {};
  const props = (Array.isArray(t.props) ? t.props : []).slice(0, 40).map(p => ({
    pid: /^[A-Za-z0-9_-]{6,40}$/.test(String(p && p.pid || '')) ? String(p.pid) : '',
    address: sanitizeText(p && p.address, 255),
    heard: (Array.isArray(p && p.heard) ? p.heard : []).map(String).filter(k => BY_KEY.has(k)).slice(0, 40),
    answered: p && p.answered !== undefined ? p.answered === true : null,
    status: p && p.status === 'non-affirmative' ? 'non-affirmative' : '',
  })).filter(p => p.pid || p.address);
  return {
    key: sanitizeText(t.key, 800),
    firstName: sanitizeText(t.firstName, 60).replace(/[^\p{L}' .-]/gu, ''),
    replied: t.replied === true,
    replyText: String(t.replyText == null ? '' : t.replyText).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').slice(0, followup.LIMITS.reply),
    threadText: String(t.threadText == null ? '' : t.threadText).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').slice(-followup.LIMITS.thread),
    n: Math.max(1, Math.min(2, parseInt(t.n, 10) || 1)),
    draft: t.draft === true,
    confidential: t.confidential === true,
    props,
  };
}

app.http('projectFollowups', {
  route: 'projects/{id}/followups',
  methods: ['POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    await requireUser(request);
    const project = await projectOf(request.params.id);
    const body = await readJson(request, 512 * 1024);
    const threads = (Array.isArray(body.threads) ? body.threads : []).slice(0, MAX_THREADS).map(cleanThread).filter(t => t.key);
    if (!threads.length) throw new HttpError(400, 'No landlords were given to check.');
    if (threads.filter(t => t.draft).length > DRAFTS_PER_CALL) throw new HttpError(400, `Up to ${DRAFTS_PER_CALL} follow-ups are written at a time.`);

    const entity = await getClient().getEntity(PARTITION, project.id);
    const checklist = parseJson(entity.checklistJson, []);
    const survey = parseJson(entity.surveyJson, null);
    // The client's name is never in a follow-up: the draft is checked for it, and for every name an
    // anonymous outreach keeps out.
    const anonymous = parseJson(entity.anonymousJson, null);
    const avoid = (survey ? [survey.client, survey.template && survey.template.client] : []).concat(anonymous && Array.isArray(anonymous.names) ? anonymous.names : []).filter(Boolean);
    const all = await records.list(project.id);
    const byPid = new Map(all.map(r => [r.pid, r]));

    const out = [];
    for (const t of threads) {
      const props = t.props.map(p => {
        const rec = p.pid ? byPid.get(p.pid) || null : null;
        const answered = p.answered === null ? t.replied : p.answered;
        const status = (rec && rec.status) || p.status;
        return {
          pid: rec ? rec.pid : '',
          address: p.address || (rec ? rec.row.address : ''),
          status,
          answered: !!answered,
          missing: status === 'non-affirmative' ? [] : followup.missingFor(checklist, rec, p.heard, answered),
        };
      });
      const asked = followup.askFor(props, t.n);
      const result = {
        key: t.key,
        complete: props.length > 0 && props.every(p => !p.missing.length),
        unavailable: props.length > 0 && props.every(p => p.status === 'non-affirmative'),
        props: asked,
      };
      if (t.draft && t.confidential) Object.assign(result, followup.confidential({ firstName: t.firstName, describe: anonymous && anonymous.describe, props: asked }, avoid));
      else if (t.draft) Object.assign(result, await followup.draft({ firstName: t.firstName, replied: t.replied, n: t.n, props: asked, replyText: t.replyText, threadText: t.threadText }, avoid));
      out.push(result);
    }
    return json(200, { ok: true, ai: openai.isConfigured(), threads: out });
  }),
});

app.http('followupRates', {
  route: 'followups/rates',
  methods: ['GET'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    await requireUser(request);
    const one = String(request.query.get('project') || '');
    const logs = [];
    let mine = null;
    const iter = getClient().listEntities({ queryOptions: { filter: `PartitionKey eq '${PARTITION}'` } });
    for await (const e of iter) {
      if (!e.followupsJson) continue;
      const log = parseJson(e.followupsJson, {});
      logs.push(log);
      if (one && e.rowKey === one) mine = log;
    }
    const now = new Date().toISOString();
    const out = { ok: true, settleDays: followup.SETTLE_DAYS, all: followup.replyRates(logs, now) };
    if (one) out.project = followup.replyRates(mine ? [mine] : [], now);
    return json(200, out);
  }),
});
