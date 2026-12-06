'use strict';
/** Looks a saved project up by its id: { id, name, owner }, or a 404. */
const { getClient, ensureTable, PARTITION } = require('./store');
const { HttpError } = require('./http');

const ID_RE = /^[0-9]{13}-[a-z0-9]{1,12}$/;      // a project's id, as store.newId() makes it

async function projectOf(id) {
  if (!ID_RE.test(String(id || ''))) throw new HttpError(404, 'Project not found.');
  await ensureTable();
  try {
    const e = await getClient().getEntity(PARTITION, id);
    return { id: e.rowKey, name: e.name || '(unnamed)', owner: e.owner || '' };
  } catch (err) {
    if (err.statusCode === 404) throw new HttpError(404, 'Project not found.');
    throw err;
  }
}

module.exports = { projectOf, ID_RE };
