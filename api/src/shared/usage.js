'use strict';
/**
 * Daily count of pages read per person: the cost guard for the report reader.
 * One small row per person per day (UTC) in the OutreachUsage table.
 */
const config = require('./config');
const store = require('./store');
const { HttpError } = require('./http');

const TABLE = process.env.USAGE_TABLE || 'OutreachUsage';
const today = () => new Date().toISOString().slice(0, 10);

async function read(userId) {
  const client = await store.table(TABLE);
  try {
    const e = await client.getEntity(today(), userId);
    let ops = [];
    try { ops = JSON.parse(e.opsJson || '[]'); } catch (err) { /* start again */ }
    return { pages: Number(e.pages) || 0, ops: Array.isArray(ops) ? ops : [] };
  } catch (err) {
    if (err.statusCode === 404) return { pages: 0, ops: [] };
    throw err;
  }
}

/** Throw 429 once the person has reached the daily page limit. */
async function assertWithinLimit(userId) {
  const usage = await read(userId);
  const limit = config.limits.dailyPagesPerUser;
  if (usage.pages >= limit) {
    throw new HttpError(429, `Daily limit for the report reader reached (${limit} pages). It resets at midnight UTC.`);
  }
  return { used: usage.pages, limit };
}

/** Add a document's pages once; a repeat for the same document is ignored. */
async function record(userId, opId, pages) {
  const usage = await read(userId);
  if (usage.ops.includes(opId)) return usage.pages;
  usage.pages += pages;
  usage.ops = usage.ops.concat(opId).slice(-200);
  const client = await store.table(TABLE);
  await client.upsertEntity({ partitionKey: today(), rowKey: userId, pages: usage.pages, opsJson: JSON.stringify(usage.ops) }, 'Replace');
  return usage.pages;
}

module.exports = { read, assertWithinLimit, record };
