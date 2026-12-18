'use strict';
/**
 * Shared Monday.com client + the canonical outreach board schema
 * (matches the Market Research Emails Board template, Name = property address).
 *
 * Requires App Setting: MONDAY_API_TOKEN.
 */

// Only ever changed by the local checks, which stand in for Monday.
const MONDAY_URL = (process.env.MONDAY_API_URL || 'https://api.monday.com/v2').trim();

async function monday(query, variables) {
  const token = process.env.MONDAY_API_TOKEN;
  if (!token) {
    const err = new Error('MONDAY_API_TOKEN is not configured on the Static Web App.');
    err.statusCode = 503;
    throw err;
  }
  const res = await fetch(MONDAY_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': token,
      'API-Version': '2024-10',
    },
    body: JSON.stringify({ query, variables }),
  });
  const data = await res.json();
  if (data.errors && data.errors.length) {
    throw new Error(data.errors.map(e => e.message).join('; '));
  }
  if (data.error_message) throw new Error(data.error_message);
  return data.data;
}

// Canonical board schema. Item name = property address ("Name" in the example export).
const COLUMNS = [
  { key: 'propertyName',      title: 'Property Name',        type: 'text' },
  { key: 'contactEmail',      title: 'Contact Email',        type: 'email' },
  { key: 'emailStatus',       title: 'Email Status',         type: 'status' },
  { key: 'dataStatus',        title: 'Data Status',          type: 'status' },
  { key: 'affirmatives',      title: 'Affirmatives',         type: 'status' },
  { key: 'brokerChoice',      title: 'Broker Choice',        type: 'status' },
  { key: 'eliminationReason', title: 'Elimination Reason',   type: 'status' },
  { key: 'notes',             title: 'Notes',                type: 'long_text' },
  { key: 'squareFootage',     title: 'Square footage',       type: 'text' },
  { key: 'flyerLink',         title: 'Flyer Link',           type: 'link' },
  { key: 'file',              title: 'File',                 type: 'file', aliases: ['files', 'flyer attachment'], matchType: 'file' },
  { key: 'emailsSent',        title: 'Emails Sent',          type: 'date' },
  { key: 'followUpDate',      title: 'Follow Up Date',       type: 'date' },
  { key: 'emailReceivedDate', title: 'Email Received Date',  type: 'date' },
  { key: 'leasingCompany',    title: 'Leasing Company Name', type: 'text' },
  { key: 'firstName',         title: 'First Name',           type: 'text' },
  { key: 'lastName',          title: 'Last Name',            type: 'text' },
  { key: 'city',              title: 'City',                 type: 'text' },
];

/** Create a board (optionally in a workspace) and return { boardId, boardUrl }. */
async function createBoard(name, workspaceId) {
  const vars = { name };
  let q = 'mutation ($name: String!) { create_board (board_name: $name, board_kind: public) { id url } }';
  if (workspaceId) {
    vars.ws = String(workspaceId);
    q = 'mutation ($name: String!, $ws: ID!) { create_board (board_name: $name, board_kind: public, workspace_id: $ws) { id url } }';
  }
  const data = await monday(q, vars);
  return { boardId: String(data.create_board.id), boardUrl: data.create_board.url };
}

/**
 * Map the schema onto a board's existing columns (matched by title, then by type).
 *
 * Columns are created only when `allowCreate` is true — i.e. on a board this tool
 * just created. Updating an existing board never alters its structure: create_column
 * needs board-owner rights, so requiring it to add rows made every run fail with
 * "User unauthorized to perform action" on boards whose edit permission is "owners".
 * A column the board does not have is simply left unmapped and its value skipped.
 *
 * Returns { colId: {key -> column id}, colType: {key -> column type}, boardUrl }.
 */
async function ensureColumns(boardId, allowCreate) {
  const boardData = await monday(
    'query ($id: [ID!]) { boards (ids: $id) { id url columns { id title type } } }',
    { id: [boardId] }
  );
  const board = boardData.boards && boardData.boards[0];
  if (!board) {
    const err = new Error('Board not found or the token has no access to it.');
    err.statusCode = 404;
    throw err;
  }
  const columns = board.columns || [];
  const byTitle = {};
  columns.forEach(c => { byTitle[c.title.trim().toLowerCase()] = c; });

  const taken = new Set();
  const colId = {};
  const colType = {};
  for (const col of COLUMNS) {
    const titles = [col.title.toLowerCase()].concat(col.aliases || []);
    let existing = titles.map(t => byTitle[t]).find(Boolean);
    // No title match: reuse the board's own column of this type rather than
    // adding a duplicate under our name.
    if (!existing && col.matchType) {
      existing = columns.find(c => c.type === col.matchType && !taken.has(c.id));
    }
    if (existing) {
      taken.add(existing.id);
      colId[col.key] = existing.id;
      colType[col.key] = existing.type;
      continue;
    }
    if (!allowCreate) continue;
    const created = await monday(
      'mutation ($board: ID!, $title: String!, $type: ColumnType!) { create_column (board_id: $board, title: $title, column_type: $type) { id } }',
      { board: boardId, title: col.title, type: col.type }
    );
    colId[col.key] = created.create_column.id;
    colType[col.key] = col.type;
  }
  return { colId, colType, boardUrl: board.url };
}

/**
 * Every item on a board: [{ id, name, values: { column id: text } }], with what each holds in the
 * columns asked for (`columnIds`; none asked for, none read). Monday hands a board over 500 items
 * at a time: every page is read, up to 5,000 items, so a row on a long board is found and
 * updated instead of being added a second time.
 */
const ITEMS_PER_PAGE = 500;
const MAX_ITEM_PAGES = 10;
async function listItems(boardId, columnIds) {
  const cols = (columnIds || []).filter(Boolean).map(String);
  const fields = cols.length ? 'id name column_values (ids: $cols) { id text }' : 'id name';
  const colVar = cols.length ? ', $cols: [String!]' : '';
  const vars = extra => Object.assign(cols.length ? { cols } : {}, extra);
  const shape = it => {
    const values = {};
    for (const cv of it.column_values || []) if (cv && cv.text) values[cv.id] = String(cv.text);
    return { id: String(it.id), name: it.name || '', values };
  };
  const first = await monday(
    `query ($id: [ID!]${colVar}) { boards (ids: $id) { items_page (limit: ${ITEMS_PER_PAGE}) { cursor items { ${fields} } } } }`,
    vars({ id: [String(boardId)] })
  );
  const board = first.boards && first.boards[0];
  let page = board && board.items_page;
  const out = ((page && page.items) || []).map(shape);
  for (let n = 1; page && page.cursor && n < MAX_ITEM_PAGES; n++) {
    const next = await monday(
      `query ($cursor: String!${colVar}) { next_items_page (limit: ${ITEMS_PER_PAGE}, cursor: $cursor) { cursor items { ${fields} } } }`,
      vars({ cursor: page.cursor })
    );
    page = next.next_items_page;
    for (const it of (page && page.items) || []) out.push(shape(it));
  }
  return out;
}

/* ── the email itself, on the item ─────────────────────────────────────────── */
/** The text of an item's latest updates, newest first (what was posted on it before). */
async function itemUpdates(itemId) {
  const data = await monday(
    'query ($id: [ID!]) { items (ids: $id) { updates (limit: 25) { text_body } } }',
    { id: [String(itemId)] }
  );
  const item = data.items && data.items[0];
  return ((item && item.updates) || []).map(u => String((u && u.text_body) || ''));
}

/** Post an update on an item (its conversation, where Monday keeps an item's emails and notes). */
async function addUpdate(itemId, html) {
  const data = await monday(
    'mutation ($item: ID!, $body: String!) { create_update (item_id: $item, body: $body) { id } }',
    { item: String(itemId), body: html }
  );
  return String(data.create_update.id);
}

/** Create an item; groupId is optional — Monday's first group is used without it. */
async function createItem(boardId, name, columnValues, groupId) {
  const vars = { board: boardId, name, cv: JSON.stringify(columnValues) };
  let q = 'mutation ($board: ID!, $name: String!, $cv: JSON!) { create_item (board_id: $board, item_name: $name, column_values: $cv, create_labels_if_missing: true) { id } }';
  if (groupId) {
    vars.group = String(groupId);
    q = 'mutation ($board: ID!, $group: String!, $name: String!, $cv: JSON!) { create_item (board_id: $board, group_id: $group, item_name: $name, column_values: $cv, create_labels_if_missing: true) { id } }';
  }
  const data = await monday(q, vars);
  return String(data.create_item.id);
}

async function updateItem(boardId, itemId, columnValues) {
  await monday(
    'mutation ($board: ID!, $item: ID!, $cv: JSON!) { change_multiple_column_values (board_id: $board, item_id: $item, column_values: $cv, create_labels_if_missing: true) { id } }',
    { board: boardId, item: itemId, cv: JSON.stringify(columnValues) }
  );
}

/** Upload a file to an item's file column (Monday multipart endpoint). */
async function addFileToItem(itemId, columnId, filename, buffer) {
  const token = process.env.MONDAY_API_TOKEN;
  if (!token) {
    const err = new Error('MONDAY_API_TOKEN is not configured on the Static Web App.');
    err.statusCode = 503;
    throw err;
  }
  const fd = new FormData();
  fd.append('query',
    'mutation ($file: File!) { add_file_to_column (item_id: ' + Number(itemId) +
    ', column_id: ' + JSON.stringify(String(columnId)) + ', file: $file) { id } }');
  fd.append('variables[file]', new Blob([buffer]), filename || 'attachment.pdf');
  const res = await fetch(MONDAY_URL.replace(/\/+$/, '') + '/file', {
    method: 'POST',
    headers: { 'Authorization': token, 'API-Version': '2024-10' },
    body: fd,
  });
  const data = await res.json();
  if (data.errors && data.errors.length) {
    throw new Error(data.errors.map(e => e.message).join('; '));
  }
  return data.data;
}

/* ── the three columns the team sets in the Team View ─────────────────────── */
// `title` is what the Team View and its report call a choice. `column` is the board column it is
// read from and written to, where that goes by another name: Team Choice is kept in the boards'
// "Broker Choice" column, and a board whose column is titled "Team Choice" is understood as well.
const CHOICES = [
  { key: 'affirmatives',      title: 'Affirmatives',
    labels: ['*Affirmative', 'Possible Affirmative', '* Non-Affirmative', 'No Response', '*NEW', '*Tour Schedule', '*Not Touring', 'Need Information', '? Confirm', 'Circle Back', 'Pending'] },
  { key: 'brokerChoice',      title: 'Team Choice',        column: 'Broker Choice', labels: ['Yes', 'Maybe', 'No', 'Pending'] },
  { key: 'eliminationReason', title: 'Elimination Reason',
    labels: ['Landlord Constraints', 'Physical Constraints', 'Market Mismatch', 'Availability Issues', 'Use Restrictions', 'Parking Issues', 'Pending', 'Broker Removed', 'N/A'] },
];
// The colours the template board gives its labels, for a board that cannot be asked.
const LABEL_COLORS = {
  '*Affirmative': '#00c875', 'Possible Affirmative': '#fdab3d', '* Non-Affirmative': '#df2f4a', 'No Response': '#bb3354', '*NEW': '#037f4c',
  '*Tour Schedule': '#579bfc', '*Not Touring': '#333333', 'Need Information': '#7f5347', '? Confirm': '#9aadbd', 'Circle Back': '#ff5ac4',
  'Yes': '#00c875', 'Maybe': '#fdab3d', 'No': '#df2f4a', 'Pending': '#c4c4c4',
  'Landlord Constraints': '#fdab3d', 'Physical Constraints': '#bb3354', 'Market Mismatch': '#df2f4a', 'Availability Issues': '#007eb5',
  'Use Restrictions': '#9d50dd', 'Parking Issues': '#037f4c', 'Broker Removed': '#225091', 'N/A': '#c4c4c4',
};
/** The title of the board column a choice is kept in. */
const columnTitle = key => { const c = CHOICES.find(x => x.key === key); return c ? c.column || c.title : ''; };
const defaultChoices = () => CHOICES.map(c => ({ key: c.key, title: c.title, labels: c.labels.map(label => ({ label, color: LABEL_COLORS[label] || '#c4c4c4' })) }));

/** The labels of a status column, in the board's own order, from its settings. */
function labelsOf(settingsStr) {
  let s = {};
  try { s = JSON.parse(settingsStr || '{}') || {}; } catch (e) { s = {}; }
  const labels = s.labels && typeof s.labels === 'object' ? s.labels : {};
  const pos = s.labels_positions_v2 && typeof s.labels_positions_v2 === 'object' ? s.labels_positions_v2 : {};
  const colors = s.labels_colors && typeof s.labels_colors === 'object' ? s.labels_colors : {};
  return Object.keys(labels)
    .filter(id => typeof labels[id] === 'string' && labels[id].trim())
    .sort((a, b) => (pos[a] === undefined ? 999 : Number(pos[a])) - (pos[b] === undefined ? 999 : Number(pos[b])) || Number(a) - Number(b))
    .map(id => ({ label: labels[id].trim(), color: (colors[id] && colors[id].color) || LABEL_COLORS[labels[id].trim()] || '#c4c4c4' }));
}

/**
 * What a board holds for the three choices: for each column found, its id and labels; and for
 * each item, its name and the label set in each. A column the board does not have is left out.
 * → { boardUrl, columns: { key: { id, labels: [{ label, color }] } }, items: [{ id, name, values: { key: label } }] }
 */
async function boardChoices(boardId) {
  const data = await monday(
    'query ($id: [ID!]) { boards (ids: $id) { id url columns { id title type settings_str } items_page (limit: 500) { items { id name column_values { id text } } } } }',
    { id: [String(boardId)] }
  );
  const board = data.boards && data.boards[0];
  if (!board) {
    const err = new Error('Board not found or the token has no access to it.');
    err.statusCode = 404;
    throw err;
  }
  const columns = {};
  for (const c of CHOICES) {
    const titles = [c.column, c.title].filter(Boolean).map(t => t.toLowerCase());
    const col = titles.map(t => (board.columns || []).find(x => String(x.title || '').trim().toLowerCase() === t && x.type === 'status')).find(Boolean);
    if (col) columns[c.key] = { id: col.id, labels: labelsOf(col.settings_str) };
  }
  const items = ((board.items_page && board.items_page.items) || []).map(it => {
    const values = {};
    for (const key of Object.keys(columns)) {
      const cv = (it.column_values || []).find(v => v.id === columns[key].id);
      if (cv && cv.text) values[key] = cv.text;
    }
    return { id: String(it.id), name: it.name || '', values };
  });
  return { boardUrl: board.url || '', columns, items };
}

/** Set (or, with an empty label, clear) status columns on one item. `values`: { column id: label }. */
async function setLabels(boardId, itemId, values) {
  const cv = {};
  for (const [id, label] of Object.entries(values)) cv[id] = label ? { label } : null;
  await monday(
    'mutation ($board: ID!, $item: ID!, $cv: JSON!) { change_multiple_column_values (board_id: $board, item_id: $item, column_values: $cv) { id } }',
    { board: String(boardId), item: String(itemId), cv: JSON.stringify(cv) }
  );
}

const isConfigured = () => !!process.env.MONDAY_API_TOKEN;

module.exports = { monday, COLUMNS, CHOICES, defaultChoices, columnTitle, boardChoices, setLabels, isConfigured, createBoard, ensureColumns, listItems, itemUpdates, addUpdate, createItem, updateItem, addFileToItem };
