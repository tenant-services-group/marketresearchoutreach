'use strict';
/**
 * Azure OpenAI chat completion constrained to a JSON schema (structured
 * outputs). Used only to map already-extracted text onto survey fields.
 */
const config = require('./config');
const { HttpError } = require('./http');

const isConfigured = () => !!(config.openai.endpoint && config.openai.key && config.openai.deployment);

async function completeJson({ system, user, schemaName, schema }) {
  const c = config.openai;
  if (!isConfigured()) {
    throw new HttpError(503, 'AI field mapping is not configured.', 'AZURE_OPENAI_ENDPOINT / AZURE_OPENAI_KEY / AZURE_OPENAI_DEPLOYMENT are missing.');
  }
  const url = c.apiVersion
    ? `${c.endpoint}/openai/deployments/${encodeURIComponent(c.deployment)}/chat/completions?api-version=${encodeURIComponent(c.apiVersion)}`
    : `${c.endpoint}/openai/v1/chat/completions`;
  const payload = {
    messages: [
      { role: 'system', content: system },
      { role: 'user', content: user },
    ],
    response_format: { type: 'json_schema', json_schema: { name: schemaName, strict: true, schema } },
  };
  if (!c.apiVersion) payload.model = c.deployment;

  let res;
  try {
    res = await fetch(url, {
      method: 'POST',
      headers: { 'api-key': c.key, 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
      signal: AbortSignal.timeout(c.timeoutMs),
    });
  } catch (err) {
    if (err && (err.name === 'TimeoutError' || err.name === 'AbortError')) {
      throw new HttpError(504, 'Field mapping took too long for this section.', 'Azure OpenAI request timed out.');
    }
    throw new HttpError(502, 'AI field mapping is unavailable.', String(err && err.message));
  }

  if (!res.ok) {
    let detail = '';
    try { const b = await res.json(); detail = `${(b.error && b.error.code) || ''}: ${(b.error && b.error.message) || ''}`; } catch (e) { /* ignore */ }
    if (res.status === 429) throw new HttpError(429, 'AI field mapping is busy. Try again in a minute.', `Azure OpenAI 429 ${detail}`);
    throw new HttpError(502, 'AI field mapping is unavailable.', `Azure OpenAI ${res.status} ${detail}`);
  }

  const body = await res.json();
  const choice = body.choices && body.choices[0];
  const msg = choice && choice.message;
  if (!msg || msg.refusal || typeof msg.content !== 'string') {
    throw new HttpError(502, 'AI field mapping returned no result for this section.', `finish_reason=${choice && choice.finish_reason} refusal=${msg && msg.refusal}`);
  }
  if (choice.finish_reason === 'length') {
    throw new HttpError(502, 'This section holds too much data to map in one pass.', 'finish_reason=length');
  }
  try {
    return JSON.parse(msg.content);
  } catch (e) {
    throw new HttpError(502, 'AI field mapping returned an unreadable result.', msg.content.slice(0, 300));
  }
}

module.exports = { completeJson, isConfigured };
