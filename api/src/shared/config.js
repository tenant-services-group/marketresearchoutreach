'use strict';
/**
 * Settings for the report reader, sign-in and the property records.
 *
 * Everything lives in environment variables (Static Web App → Settings →
 * Environment variables), so limits, models and endpoints change without a deploy.
 * The reader's settings carry the same names as the Market Survey tool's, so the
 * same values can be pasted into both.
 */

const int = (val, fallback) => {
  const n = parseInt(val, 10);
  return Number.isFinite(n) && n > 0 ? n : fallback;
};
const csv = val => String(val || '').split(',').map(s => s.trim().toLowerCase()).filter(Boolean);
// Accept a full "Target URI" pasted from the portal: drop the query string and
// anything from the service's own path onward, keeping just the base address.
const baseUrl = (s, servicePath) => String(s || '').trim()
  .replace(/[?#].*$/, '')
  .replace(servicePath, '')
  .replace(/\/+$/, '');

module.exports = {
  // ── Sign-in: the same Entra app registration the page signs in with ───────
  entra: {
    clientId: (process.env.ENTRA_CLIENT_ID || '').trim(),
    tenantId: (process.env.ENTRA_TENANT_ID || '').trim(),
    // Where the tenant's signing keys are read from. Only ever changed by the local checks.
    authority: (process.env.ENTRA_AUTHORITY || 'https://login.microsoftonline.com').replace(/\/+$/, ''),
    // An optional second check on the signed-in email's domain, comma-separated ("tsgnational.com").
    allowedEmailDomains: csv(process.env.ALLOWED_EMAIL_DOMAINS),
  },

  // ── OCR: Azure AI Document Intelligence ──────────────────────────────────
  docintel: {
    endpoint: baseUrl(process.env.DOCINTEL_ENDPOINT, /\/(documentintelligence|formrecognizer)(\/.*)?$/i),
    key: process.env.DOCINTEL_KEY || '',
    model: process.env.DOCINTEL_MODEL || 'prebuilt-layout',
    apiVersion: process.env.DOCINTEL_API_VERSION || '2024-11-30',
  },

  // ── AI field mapping: Azure OpenAI ───────────────────────────────────────
  openai: {
    endpoint: baseUrl(process.env.AZURE_OPENAI_ENDPOINT, /\/openai(\/.*)?$/i),
    key: process.env.AZURE_OPENAI_KEY || '',
    deployment: process.env.AZURE_OPENAI_DEPLOYMENT || '',
    // Blank = v1 endpoint (/openai/v1/chat/completions). Set a dated version
    // (e.g. 2024-10-21) only if the resource requires the legacy route.
    apiVersion: process.env.AZURE_OPENAI_API_VERSION || '',
    timeoutMs: int(process.env.AZURE_OPENAI_TIMEOUT_MS, 38000),
  },

  // ── Import limits (cost controls) ────────────────────────────────────────
  // An outreach report runs to a page a property, so the page limits are higher than the survey tool's.
  limits: {
    maxUploadBytes: int(process.env.MAX_UPLOAD_MB, 20) * 1024 * 1024,   // managed functions cap requests at 30 MB
    maxPagesPerFile: int(process.env.MAX_PAGES_PER_FILE, 150),
    dailyPagesPerUser: int(process.env.DAILY_PAGE_LIMIT_PER_USER, 600),
    maxMapChars: int(process.env.MAX_MAP_CHARS, 6000),                  // text per AI mapping call; small keeps each call fast
    maxSheetRows: int(process.env.MAX_SHEET_ROWS, 2000),
    maxSheetCols: 400,                                                  // a full CoStar export has ~290 columns
    documentExtensions: ['pdf', 'jpg', 'jpeg', 'png', 'tif', 'tiff', 'bmp', 'heif'],
    sheetExtensions: ['xlsx', 'xlsm'],
  },

  // ── Property records ─────────────────────────────────────────────────────
  // `survey` is the name the reader's shared code looks under; the figures are the survey tool's.
  survey: {
    maxProps: 500,                    // one outreach project
    maxValueLen: 6000,
  },
  records: {
    maxExtra: 40,                     // spreadsheet columns kept with a property beyond the named fields
    maxExtraLen: 200,
  },

  // ── Pipedrive: the app each person connects their own account through ────
  // The id and secret come from the app registered in Pipedrive's Developer Hub. The two
  // addresses are only ever changed by the local checks.
  pipedrive: {
    clientId: (process.env.PIPEDRIVE_CLIENT_ID || '').trim(),
    clientSecret: (process.env.PIPEDRIVE_CLIENT_SECRET || '').trim(),
    oauthBase: (process.env.PIPEDRIVE_OAUTH_BASE || 'https://oauth.pipedrive.com').trim().replace(/\/+$/, ''),
    apiBase: (process.env.PIPEDRIVE_API_BASE || '').trim().replace(/\/+$/, ''),   // blank = the address Pipedrive gives for the account
    pageSize: Math.min(int(process.env.PIPEDRIVE_PAGE_SIZE, 500), 500),            // people per call; 500 is Pipedrive's most
    timeoutMs: int(process.env.PIPEDRIVE_TIMEOUT_MS, 20000),
  },

  debug: process.env.DEBUG_RESPONSE === 'true',
};
