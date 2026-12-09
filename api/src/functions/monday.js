'use strict';
/**
 * /api/monday — Monday.com board listing + property sync.
 *
 *   GET  /api/monday/boards → { ok, workspaces:[{id,name}], boards:[{id,name,workspaceId,url,groups:[{id,title}]}] }
 *   POST /api/monday/sync   → body:
 *        { target: {type:'new', workspaceId, name} | {type:'existing', boardId, groupId?},
 *          rows: [{address, propertyName, leasingCompany, firstName, lastName, email, city}] }
 *        → { ok, boardId, boardUrl, created, failed:[{address, error}] }
 *
 * Both routes need a signed-in TSG user (shared/auth.js).
 * Boards use the canonical Research Outreach schema (see shared/monday-client.js).
 * Synced items get Email Status "*Email Sent" and Emails Sent = today.
 */

const { app } = require('@azure/functions');
const { monday, createBoard, ensureColumns, createItem } = require('../shared/monday-client');
const { requireUser } = require('../shared/auth');
const { HttpError, track } = require('../shared/http');

const MAX_ROWS = 500;

const clean = (v, max) =>
  String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max);

const json = (status, body) => ({
  status,
  headers: { 'Content-Type': 'application/json' },
  body: JSON.stringify(body),
});

const debugInfo = (err) =>
  process.env.DEBUG_RESPONSE === 'true' ? String(err && err.message).slice(0, 600) : undefined;

app.http('monday', {
  methods: ['GET', 'POST'],
  authLevel: 'anonymous',
  route: 'monday/{action}',
  handler: async (request, context) => {
    try {
      await requireUser(request);
      const action = (request.params.action || '').toLowerCase();
      if (request.method === 'GET' && action === 'boards') return await listBoards();
      if (request.method === 'POST' && action === 'sync') return await syncRows(request, context);
      return json(404, { ok: false, error: 'Unknown action.' });
    } catch (err) {
      if (err instanceof HttpError) return json(err.status, { ok: false, error: err.message, code: err.code, debug: debugInfo({ message: err.detail || err.message }) });
      context.error('monday API error:', err.message);
      const status = err.statusCode === 503 ? 503 : (err.statusCode === 404 ? 404 : 500);
      const shown = status === 503
          ? 'Monday.com is not connected yet. Add MONDAY_API_TOKEN in the Static Web App settings.'
          : 'Monday.com request failed: ' + String(err.message).slice(0, 300);
      if (status >= 500) await track(request, status, '', err, shown);   // on the Errors list, with what went wrong underneath
      return json(status, {
        ok: false,
        error: shown,
        debug: debugInfo(err),
      });
    }
  },
});

// Monday hands its list over a page at a time, and what it calls a board includes every
// sub-item board, doc and custom object. One page of 200 was therefore well under 100 real
// boards, newest first, and a board older than those could not be found or its groups chosen.
// Every page is read, a few at a time, until Monday has no more.
const BOARDS_PER_PAGE = 200;
const WORKSPACES_PER_PAGE = 100;
const PAGES_AT_ONCE = 4;
const MAX_PAGES = 100;        // a stop for a list that never ends: 20,000 objects

const LIST_PAGE = `
  query ($page: Int!) {
    workspaces (limit: ${WORKSPACES_PER_PAGE}, page: $page) { id name }
    boards (limit: ${BOARDS_PER_PAGE}, page: $page, order_by: created_at) {
      id name url board_kind type
      workspace { id }
      groups { id title }
    }
  }`;

async function listBoards() {
  const workspaces = [], boards = [];
  const seenWs = new Set(), seenBoard = new Set();   // something made mid-read can show on two pages
  for (let first = 1, more = true; more && first <= MAX_PAGES; first += PAGES_AT_ONCE) {
    const pages = await Promise.all(
      Array.from({ length: PAGES_AT_ONCE }, (_, i) => monday(LIST_PAGE, { page: first + i })));
    for (const data of pages) {
      const ws = ((data && data.workspaces) || []).filter(Boolean);
      const bs = ((data && data.boards) || []).filter(Boolean);
      if (!ws.length && !bs.length) more = false;      // past the end of both lists
      for (const w of ws) {
        const id = String(w.id);
        if (seenWs.has(id)) continue;
        seenWs.add(id);
        workspaces.push({ id, name: w.name });
      }
      for (const b of bs) {
        const id = String(b.id);
        if (b.type !== 'board' || b.board_kind === 'private_template' || seenBoard.has(id)) continue;
        seenBoard.add(id);
        boards.push({
          id,
          name: b.name,
          url: b.url,
          workspaceId: b.workspace ? String(b.workspace.id) : null,
          groups: (b.groups || []).filter(Boolean).map(g => ({ id: String(g.id), title: g.title })),
        });
      }
    }
  }
  return json(200, { ok: true, workspaces, boards });
}

async function syncRows(request, context) {
  let body = {};
  try { body = await request.json(); } catch (err) {}

  const target = body.target || {};
  const rawRows = Array.isArray(body.rows) ? body.rows.slice(0, MAX_ROWS) : [];
  const rows = rawRows.map(r => ({
    address:        clean(r.address, 255),
    propertyName:   clean(r.propertyName, 255),
    leasingCompany: clean(r.leasingCompany, 255),
    firstName:      clean(r.firstName, 100),
    lastName:       clean(r.lastName, 100),
    email:          clean(r.email, 254),
    city:           clean(r.city, 100),
  })).filter(r => r.address || r.propertyName);
  if (!rows.length) return json(400, { ok: false, error: 'No rows with a property address were provided.' });

  let boardId, boardUrl, groupId = null;
  if (target.type === 'new') {
    const name = clean(target.name, 120);
    if (!name) return json(400, { ok: false, error: 'Board name is required for a new board.' });
    ({ boardId, boardUrl } = await createBoard(name, target.workspaceId));
  } else if (target.type === 'existing') {
    boardId = clean(target.boardId, 30);
    if (!boardId) return json(400, { ok: false, error: 'boardId is required for an existing board.' });
    groupId = clean(target.groupId, 64) || null;
  } else {
    return json(400, { ok: false, error: 'target.type must be "new" or "existing".' });
  }

  const ensured = await ensureColumns(boardId, target.type === 'new');
  const colId = ensured.colId;
  boardUrl = boardUrl || ensured.boardUrl;

  const today = new Date().toISOString().slice(0, 10);
  let created = 0;
  const failed = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const cv = {};
    // A column the board doesn't have is left unmapped by ensureColumns, so
    // skip it rather than writing to an "undefined" column id.
    const setCv = (key, value) => { if (colId[key]) cv[colId[key]] = value; };
    setCv('propertyName',   r.propertyName);
    if (r.email) setCv('contactEmail', { email: r.email, text: r.email });
    setCv('emailStatus',    { label: '*Email Sent' });
    setCv('emailsSent',     { date: today });
    setCv('leasingCompany', r.leasingCompany);
    setCv('firstName',      r.firstName);
    setCv('lastName',       r.lastName);
    setCv('city',           r.city);
    try {
      await createItem(boardId, r.address || r.propertyName || ('Property ' + (i + 1)), cv, groupId);
      created++;
    } catch (err) {
      failed.push({ address: r.address || r.propertyName, error: String(err.message).slice(0, 200) });
      context.error('item create failed:', err.message);
    }
    if ((i + 1) % 10 === 0) await new Promise(res => setTimeout(res, 300));
  }

  return json(200, { ok: true, boardId, boardUrl, created, failed });
}
