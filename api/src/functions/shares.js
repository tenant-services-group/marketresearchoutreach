'use strict';
/**
 * Share with Team: a project's Property Report, reviewed by the team at the report's shared link.
 * Every route needs a signed-in TSG user (shared/auth.js).
 *
 * A Property Report has ONE shared link (#/share/<project>) and one view, the same for everyone.
 * `{sid}` below is 'report'. The id of a share made before there was one link per report is
 * taken as well and answers with the report's view, so a link already sent keeps working.
 *
 *   GET   /api/me                                → { ok, me: { email, name, title, phone } }   the signature details
 *   PUT   /api/me                                body: { title?, phone?, name? } → the same
 *
 *   GET   /api/projects/{id}/shares              → { ok, shares: [share], report, columns: [{ key, label, group }], properties }
 *                                                  the share history of a project, newest first (each line:
 *                                                  to, createdBy, createdByName, createdAt, method 'email' | 'monday',
 *                                                  email, boardName), the report's view if it has one yet (else null),
 *                                                  and the columns that hold something
 *   POST  /api/projects/{id}/shares              body: { to: [email], subject, message, columns: [key] | 'all', boardId?, boardName? }
 *                                                → { ok, share, report }   recipients must be TSG addresses. A line is
 *                                                added to the history; the report's view takes these columns and
 *                                                message, and this board when one is given ('' takes it off)
 *                                                body: { view: true } → { ok, share: report, report }
 *                                                the view without sharing it: it goes to no one, no email is sent
 *                                                and nothing is added to the history
 *                                                body: { method: 'monday', boardId?, boardName } → { ok, share }
 *                                                a Monday.com board was updated with the project's replies: a line
 *                                                of the history. Needs no properties on file.
 *   GET   /api/projects/{id}/shares/{sid}        → what the shared link shows: { ok, project, share, sharedBy,
 *                                                  columns, choices, board, properties }   (`share` is the report's view)
 *                                                  a property with a reply email kept has `email` (who, when);
 *                                                  its text is GET /api/projects/{id}/emails/{pid}
 *   PATCH /api/projects/{id}/shares/{sid}        body: { email: 'sent' | 'draft' | 'failed' }  how the email of the history
 *                                                      line {sid} went, or
 *                                                      { state: 'finished' | 'open', note? }   Finished Making Selections, or
 *                                                      { draft: true }                          Save Draft: who stopped part-way, and when
 *                                                → { ok, share, summary, line? }   (`share` is the report's view;
 *                                                  `line` the history line whose email was noted)
 *   PATCH /api/projects/{id}/shares/{sid}/properties/{pid}
 *                                                body: any of { affirmatives, brokerChoice, eliminationReason, comment }
 *                                                → { ok, broker, monday: { state, detail? } }
 *   GET   /api/projects/{id}/shares/{sid}/report → the Excel report (.xlsx)
 *
 * The email itself is sent by the page, from the signed-in person's own mailbox (Microsoft Graph,
 * with their own sign-in), so nothing here holds a mail credential.
 *
 * The view lays the columns out for reading: the property's comments beside the broker's
 * own, then what was collected, and at the end the contact and the city, state and zip. Where a
 * broker has not set Affirmatives, the status the property was given from its reply is shown.
 *
 * A broker's choices are kept on the property record. When the report names a Monday.com board,
 * Affirmatives, Broker Choice and Elimination Reason are also written to the item of the same
 * address, in the columns of those names; a column or an item the board does not have is skipped
 * and said so. The labels offered are the board's own; without a board, the template board's.
 */
const fs = require('fs');
const path = require('path');
const { app } = require('@azure/functions');
const shares = require('../shared/shares');
const records = require('../shared/records');
const replyEmails = require('../shared/replyemails');
const mondayClient = require('../shared/monday-client');
const xlsxwrite = require('../shared/xlsxwrite');
const { getClient, PARTITION } = require('../shared/store');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle, readJson } = require('../shared/http');
const { projectOf } = require('../shared/project');

const CHOICE_KEYS = records.BROKER_KEYS;
const itemKey = s => String(s || '').trim().toLowerCase();

/* ── the board, asked at most once a minute per board ─────────────────────── */
const boardCache = new Map();
async function boardOf(share) {
  if (!share.boardId) return { state: 'none' };
  if (!mondayClient.isConfigured()) return { state: 'not-set-up' };
  const hit = boardCache.get(share.boardId);
  if (hit && Date.now() - hit.at < 60000) return hit.board;
  try {
    const data = await mondayClient.boardChoices(share.boardId);
    const board = { state: 'ok', url: data.boardUrl, columns: data.columns, items: new Map(data.items.map(it => [itemKey(it.name), it])) };
    boardCache.set(share.boardId, { at: Date.now(), board });
    if (boardCache.size > 50) boardCache.delete(boardCache.keys().next().value);
    return board;
  } catch (err) {
    return { state: 'unreachable', detail: String(err && err.message).slice(0, 300) };
  }
}

/** The three choices and their labels: the board's own where it has the column, the template's otherwise. */
function choicesFor(board) {
  return mondayClient.defaultChoices().map(c => {
    const col = board.state === 'ok' && board.columns[c.key];
    return col && col.labels.length ? { key: c.key, title: c.title, labels: col.labels, onBoard: true } : Object.assign(c, { onBoard: false });
  });
}

// The status a reply gave a property, as the Affirmatives label that says the same.
const letters = s => String(s || '').toLowerCase().replace(/[^a-z]+/g, ' ').trim();
const STATUS_LABEL = {
  'affirmative': l => l === 'affirmative',
  'possible': l => /^possible\b/.test(l),
  'pending': l => l === 'pending',
  'non-affirmative': l => l === 'non affirmative' || l === 'nonaffirmative',
};
function labelForStatus(status, choices) {
  const is = STATUS_LABEL[status];
  const c = is && choices.find(x => x.key === 'affirmatives');
  const hit = c && c.labels.find(l => is(letters(l.label)));
  return hit ? hit.label : '';
}

/**
 * What a property shows as chosen: what a broker saved here, else what the board holds, else for
 * Affirmatives the status the property was given when its reply was read, and for Elimination
 * Reason the reason chosen then for a property that is Non-affirmative (`suggested` says so;
 * it is shown, and stored as the broker's only once a broker changes it).
 */
function effective(rec, board, choices) {
  const out = Object.assign({}, rec.broker);
  const item = board.state === 'ok' ? board.items.get(itemKey(rec.row.address)) : null;
  if (item) for (const k of CHOICE_KEYS) if (!out[k] && item.values[k]) out[k] = item.values[k];
  if (!out.affirmatives && rec.status) {
    const label = labelForStatus(rec.status, choices || choicesFor(board));
    if (label) { out.affirmatives = label; out.suggested = ['affirmatives']; }
  }
  // Why a Non-affirmative property is out, as chosen when its reply was worked: shown the same way.
  if (!out.eliminationReason && rec.elimination) {
    const c = (choices || choicesFor(board)).find(x => x.key === 'eliminationReason');
    const hit = c && c.labels.find(l => letters(l.label) === letters(rec.elimination));
    if (hit) { out.eliminationReason = hit.label; out.suggested = (out.suggested || []).concat('eliminationReason'); }
  }
  return out;
}

function summaryOf(props) {
  const count = {};
  props.forEach(p => { const v = p.broker.brokerChoice || ''; if (v) count[v] = (count[v] || 0) + 1; });
  return { properties: props.length, brokerChoice: count, comments: props.filter(p => p.broker.comment).length };
}

async function viewOf(project, share) {
  const recs = await records.list(project.id);
  const board = await boardOf(share);
  const choices = choicesFor(board);
  const columns = shares.inViewOrder(shares.columnsFor(share, recs));
  // The reply email kept for a property when the project was shared: who wrote it and when. Its
  // text is asked for when it is opened. Without the list, the properties still show.
  let mail = new Map();
  try { mail = await replyEmails.heads(project.id); } catch (err) { /* no Email button, nothing else lost */ }
  const properties = recs.map(rec => {
    const cells = {};
    for (const c of columns) { const v = c.kind === 'files' ? '' : shares.cellOf(rec, c); if (v) cells[c.key] = v; }
    const p = { pid: rec.pid, address: rec.row.address || rec.row.propertyName, place: [rec.row.city, [rec.row.state, rec.row.zip].filter(Boolean).join(' ')].filter(Boolean).join(', '), cells, broker: effective(rec, board, choices) };
    const m = mail.get(rec.pid);
    if (m) p.email = { fromName: m.fromName, fromEmail: m.fromEmail, subject: m.subject, receivedAt: m.receivedAt };
    if (columns.some(c => c.kind === 'files')) p.files = (rec.files || []).map(f => ({ id: f.id, name: f.name, label: f.label || '', size: f.size, type: f.type }));
    return p;
  });
  return {
    columns: columns.map(c => ({ key: c.key, label: c.label, kind: c.kind })),
    choices,
    board: { state: board.state, url: board.url || '', name: share.boardName, detail: board.detail },
    properties,
  };
}

/** Keep on the project what the Saved projects list says about its report being shared (`share` is the report's view). */
async function markProject(projectId, share) {
  if (!share.createdAt) return;      // a report opened without sharing has not been shared with the team
  try {
    await getClient().updateEntity({
      partitionKey: PARTITION, rowKey: projectId, shareState: share.state, shareAt: share.finishedAt || share.createdAt, shareBy: share.finishedByName || share.finishedBy || '',
      shareDraftAt: share.state === 'finished' ? '' : share.draftAt || '', shareDraftBy: share.state === 'finished' ? '' : share.draftByName || share.draftBy || '',
    }, 'Merge');
  } catch (err) { /* the share itself is saved; the list only loses its marker */ }
}

app.http('me', {
  route: 'me',
  methods: ['GET', 'PUT'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    if (request.method === 'GET') return json(200, { ok: true, me: await shares.person(user) });
    return json(200, { ok: true, me: await shares.savePerson(user, await readJson(request, 16 * 1024)) });
  }),
});

app.http('projectShares', {
  route: 'projects/{id}/shares',
  methods: ['GET', 'POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    if (request.method === 'GET') {
      const recs = await records.list(project.id);
      const history = await shares.history(project.id);
      // A project with a Property Report has its one shared view; a project with nothing on file has none.
      const report = recs.length ? await shares.report(project.id) : null;
      return json(200, { ok: true, project, shares: history, report, columns: shares.columnsWithData(recs), properties: recs.length });
    }
    const body = await readJson(request, 64 * 1024);
    // A project without a Property Report can only be updated in Monday.com.
    if (body.method !== 'monday' && !(await records.count(project.id))) throw new HttpError(400, 'This project has no properties on file to share.');
    const made = await shares.create(project.id, body, user);
    if (made.share && made.report) await markProject(project.id, made.report);
    // A view opened without sharing answers with the report's view as `share`, as a share always did.
    return json(200, { ok: true, share: made.share || made.report, report: made.report });
  }),
});

app.http('projectShare', {
  route: 'projects/{id}/shares/{sid}',
  methods: ['GET', 'PATCH'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    if (!shares.isShareId(request.params.sid)) throw new HttpError(404, 'That share was not found.');
    // Whatever share the link was made for, it opens the report's one view.
    let share = await shares.report(project.id);
    if (request.method === 'GET') {
      const view = await viewOf(project, share);
      const sharedBy = share.createdBy ? await shares.personByEmail(share.createdBy, share.createdByName) : null;
      return json(200, Object.assign({ ok: true, project, share, sharedBy, summary: summaryOf(view.properties) }, view));
    }
    const body = await readJson(request, 16 * 1024);
    const before = share.state, draftBefore = share.draftAt;
    const line = body.email ? await shares.setEmail(project.id, request.params.sid, body.email) : null;
    share = await shares.update(project.id, body, user);
    if (share.state !== before || share.draftAt !== draftBefore) await markProject(project.id, share);
    const out = { ok: true, share };
    if (line) out.line = line;      // the line of the history whose email this was
    if (share.state !== before) out.summary = summaryOf((await viewOf(project, share)).properties);
    return json(200, out);
  }),
});

app.http('shareProperty', {
  route: 'projects/{id}/shares/{sid}/properties/{pid}',
  methods: ['PATCH'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    if (!shares.isShareId(request.params.sid)) throw new HttpError(404, 'That share was not found.');
    const share = await shares.report(project.id);
    if (share.state === 'finished') throw new HttpError(409, 'These selections are marked finished. Reopen them to make a change.');
    const body = await readJson(request, 16 * 1024);
    const board = await boardOf(share);
    const choices = choicesFor(board);
    const change = {};
    for (const c of choices) {
      if (typeof body[c.key] !== 'string') continue;
      const label = body[c.key].trim();
      if (label && !c.labels.some(l => l.label === label)) throw new HttpError(400, `“${label.slice(0, 60)}” is not one of the choices for ${c.title}.`);
      change[c.key] = label;
    }
    if (typeof body.comment === 'string') change.comment = body.comment;
    if (!Object.keys(change).length) throw new HttpError(400, 'Nothing to save.');

    const rec = (await records.list(project.id)).find(r => r.pid === request.params.pid);
    if (!rec) throw new HttpError(404, 'That property was not found.');
    const saved = await records.setBroker(project.id, rec.pid, change, user);

    // The board, when the report names one: the three choices go to the item of the same address.
    const labels = CHOICE_KEYS.filter(k => k in change);
    let monday = { state: board.state === 'ok' ? 'unchanged' : board.state, detail: board.detail };
    if (board.state === 'ok' && labels.length) {
      const item = board.items.get(itemKey(rec.row.address));
      const values = {}, missing = [];
      for (const k of labels) { if (board.columns[k]) values[board.columns[k].id] = change[k]; else missing.push(mondayClient.columnTitle(k)); }
      if (!item) monday = { state: 'no-item', detail: 'The board has no item named for this address.' };
      else if (!Object.keys(values).length) monday = { state: 'no-column', detail: `The board has no ${missing.join(' or ')} column.` };
      else {
        try {
          await mondayClient.setLabels(share.boardId, item.id, values);
          for (const k of labels) if (board.columns[k]) { if (change[k]) item.values[k] = change[k]; else delete item.values[k]; }
          monday = missing.length ? { state: 'partly', detail: `The board has no ${missing.join(' or ')} column.` } : { state: 'updated' };
        } catch (err) {
          monday = { state: 'failed', detail: String(err && err.message).slice(0, 300) };
        }
      }
    }
    return json(200, { ok: true, broker: effective(Object.assign({}, rec, { broker: saved.broker }), board, choices), monday });
  }),
});

/* ── the Excel report ─────────────────────────────────────────────────────── */
let logoBytes;
function logo() {
  if (logoBytes === undefined) {
    try { logoBytes = fs.readFileSync(path.join(__dirname, '..', 'assets', 'tsg-logo-color.png')); } catch (err) { logoBytes = null; }
  }
  return logoBytes;
}
const day = iso => { const t = Date.parse(iso || ''); return Number.isFinite(t) ? new Date(t).toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric', timeZone: 'America/Chicago' }) : ''; };

// A file as the report lists it: what it is listed as, then its file name.
const fileLine = f => (f.label && f.label !== f.name ? `${f.label}: ${f.name}` : f.name);

function reportOf(project, share, view) {
  const widthOf = (label, values, min, max) => Math.max(min, Math.min(max, Math.max(label.length + 4, ...values.map(v => Math.max(...String(v || '').split('\n').map(l => l.length)) + 2))));
  const colorOf = (key, label) => { const c = view.choices.find(x => x.key === key); const l = c && c.labels.find(x => x.label === label); return l ? l.color : '#c4c4c4'; };
  const props = view.properties;
  const columns = [{ header: 'Property Address', width: widthOf('Property Address', props.map(p => p.address), 26, 44) }]
    .concat(view.choices.map(c => ({ header: c.title, width: 22 })))
    .concat([{ header: 'Team Comments', width: 44 }])
    .concat(view.columns.map(c => ({ header: c.label, width: c.kind === 'url' ? 34 : widthOf(c.label, props.map(p => c.kind === 'files' ? (p.files || []).map(fileLine).join('\n') : p.cells[c.key]), 12, 46) })));
  const rows = props.map(p => [p.address]
    .concat(view.choices.map(c => (p.broker[c.key] ? { text: p.broker[c.key], color: colorOf(c.key, p.broker[c.key]) } : '')))
    .concat([p.broker.comment || ''])
    .concat(view.columns.map(c => {
      if (c.kind === 'files') return (p.files || []).map(fileLine).join('\n');
      const v = p.cells[c.key] || '';
      return c.kind === 'url' && /^https?:\/\/\S+$/i.test(v) ? { text: v, link: v } : v;
    })));
  const s = summaryOf(props);
  const counts = Object.keys(s.brokerChoice).map(k => `${s.brokerChoice[k]} ${k}`).join(', ');
  const lines = [
    `Team selections  ·  ${s.properties} propert${s.properties === 1 ? 'y' : 'ies'}${counts ? `  ·  Team Choice: ${counts}` : ''}`,
    share.createdAt ? `Shared by ${share.createdByName || share.createdBy} on ${day(share.createdAt)}` : 'Not shared by email',
    share.state === 'finished' ? `Finished making selections: ${share.finishedByName || share.finishedBy}, ${day(share.finishedAt)}`
      : share.draftAt ? `Selections in progress: draft saved by ${share.draftByName || share.draftBy}, ${day(share.draftAt)}` : 'Selections in progress',
  ];
  return xlsxwrite.build({ sheetName: 'Team selections', title: project.name, lines, columns, rows, logo: logo(), footer: `${project.name}  ·  Built for the Tenant.` });
}

app.http('shareReport', {
  route: 'projects/{id}/shares/{sid}/report',
  methods: ['GET'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    await requireUser(request);
    const project = await projectOf(request.params.id);
    if (!shares.isShareId(request.params.sid)) throw new HttpError(404, 'That share was not found.');
    const share = await shares.report(project.id);
    const bytes = reportOf(project, share, await viewOf(project, share));
    const name = project.name.replace(/[^\w.\- ()]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80) || 'Outreach';
    return {
      status: 200,
      headers: {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': `attachment; filename="${name} - Team selections.xlsx"`,
        'Cache-Control': 'no-store',
      },
      body: bytes,
    };
  }),
});

module.exports = { _resetBoards: () => boardCache.clear() };
