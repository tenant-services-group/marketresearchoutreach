'use strict';
/**
 * Table Storage access.
 *
 * Requires one App Setting on the Static Web App:
 *   STORAGE_CONNECTION_STRING — connection string of any Azure Storage account
 *
 * Tables are created on first use; no manual setup beyond the setting.
 *
 *   OutreachProjects     one row per saved send                      (getClient / ensureTable, as before)
 *   OutreachProperties   one row per property of a project           (records.js)
 *   OutreachUsage        pages read per person per day               (usage.js)
 *   OutreachErrors       the errors people ran into                  (errorlog.js)
 */

const { TableClient } = require('@azure/data-tables');

const TABLE_NAME = process.env.PROJECTS_TABLE || 'OutreachProjects';
const PARTITION = 'project';

const clients = new Map();   // table name → { client, ready }

function connection() {
  const conn = process.env.STORAGE_CONNECTION_STRING;
  if (!conn) {
    const err = new Error('STORAGE_CONNECTION_STRING is not configured on the Static Web App.');
    err.statusCode = 503;
    throw err;
  }
  return conn;
}

/** A table by name, created the first time it is asked for. */
async function table(name) {
  let entry = clients.get(name);
  if (!entry) {
    entry = { client: TableClient.fromConnectionString(connection(), name), ready: false };
    clients.set(name, entry);
  }
  if (!entry.ready) {
    try {
      await entry.client.createTable();
    } catch (err) {
      // 409 TableAlreadyExists is the normal case after first run
      if (err.statusCode !== 409) throw err;
    }
    entry.ready = true;
  }
  return entry.client;
}

function getClient() {
  let entry = clients.get(TABLE_NAME);
  if (!entry) {
    entry = { client: TableClient.fromConnectionString(connection(), TABLE_NAME), ready: false };
    clients.set(TABLE_NAME, entry);
  }
  return entry.client;
}

async function ensureTable() {
  await table(TABLE_NAME);
}

function newId() {
  // Reverse-chronological RowKey so lexical order = newest first
  const rev = (9999999999999 - Date.now()).toString().padStart(13, '0');
  return rev + '-' + Math.random().toString(36).slice(2, 8);
}

const isConfigured = () => !!process.env.STORAGE_CONNECTION_STRING;

module.exports = { getClient, ensureTable, newId, PARTITION, table, isConfigured };
