'use strict';
/**
 * Server-side sanitising. Never trust the client: everything here runs
 * regardless of what the browser already checked.
 */
const path = require('path');

/** Strip control characters and trim; hard-cap length. */
function sanitizeText(value, maxLen = 500) {
  if (value == null) return '';
  if (typeof value !== 'string') value = String(value);
  return value
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '')
    .trim()
    .slice(0, maxLen);
}

/** Sanitize a filename: basename only, safe charset, bounded length. */
function sanitizeFilename(name) {
  const base = path.basename(String(name || 'file').replace(/\\/g, '/'));
  const cleaned = base.replace(/[^\w.\-() ]/g, '_').replace(/\.{2,}/g, '.').slice(0, 150);
  return cleaned || 'file';
}

const fileExtension = name => path.extname(String(name || '')).slice(1).toLowerCase();

module.exports = { sanitizeText, sanitizeFilename, fileExtension };
