// ============================================================
// src/utils/googleDocs.js
// Publishes bot documents as real Google Docs / Google Sheets and returns a link.
//
// How: the bot builds a designed HTML page (see docTemplates.js) and uploads it
// to Google Drive asking Drive to CONVERT it into a Google Doc — tables, colours,
// headings and links all carry over. Then it sets "anyone with the link can view".
//
// TWO WAYS TO CONNECT (the bot picks automatically):
//
//  A) YOUR OWN GOOGLE ACCOUNT  (recommended — works with any free Gmail)
//     The bot creates documents AS YOU, in a folder it makes for itself called
//     "PW Defence Bot Documents" in your Google Drive, using your storage.
//        GOOGLE_OAUTH_CLIENT_ID
//        GOOGLE_OAUTH_CLIENT_SECRET
//        GOOGLE_OAUTH_REFRESH_TOKEN
//     It only ever touches files it created itself (scope drive.file).
//
//  B) SERVICE ACCOUNT  (only useful with a Google Workspace Shared Drive)
//     A "robot account" has NO storage of its own, so on a normal Drive Google
//     answers "storage quota exceeded". Variables:
//        GOOGLE_SERVICE_ACCOUNT_B64 (or _JSON), GOOGLE_DRIVE_FOLDER_ID
//
//  Both:  GOOGLE_DOC_SHARING = 'anyone' (default: link works for whoever has it) | 'private'
//  Check it with /googledocs test (admin).
//
// No extra npm packages: uses Node's built-in crypto and fetch.
// If Google is not configured, or a call fails, every caller falls back to the
// old CSV attachment — nothing breaks.
// ============================================================

const crypto = require('crypto');
const logger = require('./logger');

const SCOPE = 'https://www.googleapis.com/auth/drive';
const DEFAULT_TOKEN_URI = 'https://oauth2.googleapis.com/token';
const FOLDER_NAME = 'PW Defence Bot Documents';

let tokenCache = { token: null, expiresAt: 0, key: null };
let folderCache = null;                      // folder id for OAuth mode (the bot's own folder)

// ── Configuration ────────────────────────────────────────────
function loadConfig() {
  const sharing = (process.env.GOOGLE_DOC_SHARING || 'anyone').toLowerCase() === 'private' ? 'private' : 'anyone';

  // A) the bot's owner's own Google account (preferred when all three are present)
  // People paste these with quotes / spaces / line breaks; strip all of that
  const clean = v => String(v || '').replace(/[\s"'`]+/g, '');
  const id = clean(process.env.GOOGLE_OAUTH_CLIENT_ID);
  const secret = clean(process.env.GOOGLE_OAUTH_CLIENT_SECRET);
  const refresh = clean(process.env.GOOGLE_OAUTH_REFRESH_TOKEN);
  if (id || secret || refresh) {
    if (!(id && secret && refresh)) {
      const missing = [!id && 'GOOGLE_OAUTH_CLIENT_ID', !secret && 'GOOGLE_OAUTH_CLIENT_SECRET', !refresh && 'GOOGLE_OAUTH_REFRESH_TOKEN'].filter(Boolean).join(', ');
      return { configured: false, reason: `the Google account connection is incomplete — missing ${missing}` };
    }
    return { configured: true, mode: 'oauth', clientId: id, clientSecret: secret, refreshToken: refresh, tokenUri: DEFAULT_TOKEN_URI, sharing, key: `oauth:${id}` };
  }

  // B) service account
  const b64 = process.env.GOOGLE_SERVICE_ACCOUNT_B64;
  const raw = process.env.GOOGLE_SERVICE_ACCOUNT_JSON;
  if (!b64 && !raw) return { configured: false, reason: 'Google is not connected yet (no GOOGLE_OAUTH_* variables and no service-account key)' };

  let creds;
  try {
    creds = JSON.parse(b64 ? Buffer.from(b64.trim(), 'base64').toString('utf8') : raw);
  } catch {
    return { configured: false, reason: `${b64 ? 'GOOGLE_SERVICE_ACCOUNT_B64' : 'GOOGLE_SERVICE_ACCOUNT_JSON'} is not valid (could not read the JSON key)` };
  }
  if (!creds.client_email || !creds.private_key) {
    return { configured: false, reason: 'the key is missing client_email / private_key — use a SERVICE ACCOUNT JSON key' };
  }
  return {
    configured: true, mode: 'service',
    email: creds.client_email,
    privateKey: String(creds.private_key).replace(/\\n/g, '\n'),
    tokenUri: creds.token_uri || DEFAULT_TOKEN_URI,
    folderId: (process.env.GOOGLE_DRIVE_FOLDER_ID || '').trim() || null,
    sharing, key: `sa:${creds.client_email}`,
  };
}

const isConfigured = () => loadConfig().configured;

function describe() {
  const c = loadConfig();
  if (!c.configured) return { configured: false, reason: c.reason };
  return c.mode === 'oauth'
    ? { configured: true, mode: 'oauth', folderName: FOLDER_NAME, sharing: c.sharing }
    : { configured: true, mode: 'service', email: c.email, folderId: c.folderId, sharing: c.sharing };
}

// ── Auth (service account -> access token) ───────────────────
const b64url = v => Buffer.from(v).toString('base64url');

async function getAccessToken(cfg) {
  if (tokenCache.token && tokenCache.key === cfg.key && Date.now() < tokenCache.expiresAt - 60000) return tokenCache.token;

  let params;
  if (cfg.mode === 'oauth') {
    params = new URLSearchParams({ grant_type: 'refresh_token', client_id: cfg.clientId, client_secret: cfg.clientSecret, refresh_token: cfg.refreshToken });
  } else {
    const now = Math.floor(Date.now() / 1000);
    const unsigned = `${b64url(JSON.stringify({ alg: 'RS256', typ: 'JWT' }))}.${b64url(JSON.stringify({
      iss: cfg.email, scope: SCOPE, aud: cfg.tokenUri, iat: now, exp: now + 3600 }))}`;
    const signature = crypto.createSign('RSA-SHA256').update(unsigned).sign(cfg.privateKey).toString('base64url');
    params = new URLSearchParams({ grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: `${unsigned}.${signature}` });
  }

  const res = await fetch(cfg.tokenUri, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: params.toString() });
  const body = await res.json().catch(() => ({}));
  if (!res.ok || !body.access_token) {
    const err = new Error(body.error_description || body.error || `token request failed (${res.status})`);
    err.status = res.status; err.code = body.error;
    throw err;
  }
  tokenCache = { token: body.access_token, expiresAt: Date.now() + (body.expires_in || 3600) * 1000, key: cfg.key };
  return body.access_token;
}

// One retry for rate limits / temporary Google errors
async function call(url, options, tries = 2) {
  for (let i = 1; ; i++) {
    const res = await fetch(url, options);
    if (res.ok) return res;
    if ((res.status === 429 || res.status >= 500) && i < tries) { await new Promise(r => setTimeout(r, 800)); continue; }
    const body = await res.json().catch(() => ({}));
    const err = new Error(body.error?.message || `Google returned ${res.status}`);
    err.status = res.status; err.reason = body.error?.errors?.[0]?.reason || body.error?.status;
    throw err;
  }
}

// Turns Google's errors into something an admin can act on
function explain(err, mode) {
  const msg = String(err.message || '');
  const oauth = mode === 'oauth';
  const code = err.code ? ` _(Google's code: ${err.code})_` : '';
  if (oauth && err.code === 'invalid_client') {
    return `Google does not recognise the **Client ID or Client secret**. Copy them again from Google Cloud → Credentials (the OAuth client you made), with no spaces or quote marks, and check you did not mix up the ID and the secret.${code}`;
  }
  if (oauth && err.code === 'unauthorized_client') {
    return `This sign-in was created for a **different Client ID**. Redo the token step in the OAuth Playground and make sure **"Use your own OAuth credentials" is ticked and your own Client ID + secret are pasted BEFORE you click Authorize APIs**.${code}`;
  }
  if (oauth && (err.code === 'invalid_grant' || /Bad Request|invalid_grant/i.test(msg))) {
    return 'Google refused the saved sign-in (**refresh token**). The usual causes: (1) the token was made without ticking **"Use your own OAuth credentials"** in the OAuth Playground, so it belongs to a different app; (2) the token was copied wrongly — use the **Refresh token**, not the "Authorization code" or "Access token"; (3) the app is on **Testing** instead of **In production**, or the token was made before you published. Fix: publish the app, then redo the Playground step and paste the new Refresh token.' + code;
  }
  if (err.code === 'invalid_grant' || err.code === 'invalid_client' || /Invalid JWT|invalid_grant/i.test(msg)) {
    return 'Google rejected the service-account key — re-create the JSON key and update the variable.';
  }
  if (/has not been used|is disabled|accessNotConfigured/i.test(msg) || err.reason === 'accessNotConfigured') return 'The Google Drive API is not enabled for the project — enable "Google Drive API" in Google Cloud.';
  if (/storage quota|quotaExceeded|storageQuotaExceeded/i.test(msg) || err.reason === 'storageQuotaExceeded') {
    return oauth
      ? 'Your Google Drive storage is full — free some space in Google Drive (the documents use YOUR storage).'
      : 'A service account has no Drive storage of its own, so it cannot create documents on a normal Drive. Switch to "your own Google account" (run /googledocs status for the steps).';
  }
  if (err.status === 404) return oauth ? 'Google could not find the document folder — it may have been deleted; the bot will create a new one next time.' : 'The Drive folder was not found — check GOOGLE_DRIVE_FOLDER_ID and share the folder with the service account email as Editor.';
  if (err.status === 403) return oauth ? 'Google refused the request — check that the sign-in was approved with access to Google Drive.' : 'Permission denied — share the Drive folder with the service account email as Editor.';
  if (err.status === 401) return 'Google did not accept the credentials — check the key / token.';
  return msg;
}

// OAuth mode: the bot keeps its own folder "PW Defence Bot Documents" in the owner's Drive
// (found by name, or created). Only files this app made are visible to it (scope drive.file).
async function ensureFolder(token) {
  if (folderCache) return folderCache;
  const q = encodeURIComponent(`mimeType='application/vnd.google-apps.folder' and name='${FOLDER_NAME}' and trashed=false`);
  const found = await call(`https://www.googleapis.com/drive/v3/files?q=${q}&fields=files(id,name)&pageSize=1&spaces=drive`,
    { method: 'GET', headers: { Authorization: `Bearer ${token}` } });
  const list = (await found.json()).files || [];
  if (list[0]?.id) return (folderCache = list[0].id);
  const made = await call('https://www.googleapis.com/drive/v3/files?fields=id',
    { method: 'POST', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' }, body: JSON.stringify({ name: FOLDER_NAME, mimeType: 'application/vnd.google-apps.folder' }) });
  return (folderCache = (await made.json()).id);
}

// ── Create a Google file by uploading something Drive CONVERTS ──
//   Doc   : designed HTML            -> Google Doc
//   Sheet : an .xlsx workbook        -> Google Sheet (formatting, merges, filters, links kept)
// Returns { ok:true, id, url, kind, shared } or { ok:false, error }
const KINDS = {
  doc:   { mime: 'application/vnd.google-apps.document',    path: 'document',     media: 'text/html; charset=UTF-8' },
  sheet: { mime: 'application/vnd.google-apps.spreadsheet', path: 'spreadsheets', media: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
};

async function createGoogleFile(kind, title, content) {
  const cfg = loadConfig();
  if (!cfg.configured) return { ok: false, notConfigured: true, error: cfg.reason };
  const K = KINDS[kind];

  try {
    const token = await getAccessToken(cfg);
    const folderId = cfg.mode === 'oauth' ? await ensureFolder(token) : cfg.folderId;
    const boundary = `pwbot${crypto.randomBytes(8).toString('hex')}`;
    const metadata = { name: String(title).slice(0, 200), mimeType: K.mime, ...(folderId ? { parents: [folderId] } : {}) };
    const body = Buffer.concat([
      Buffer.from(`--${boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(metadata)}\r\n--${boundary}\r\nContent-Type: ${K.media}\r\n\r\n`, 'utf8'),
      Buffer.isBuffer(content) ? content : Buffer.from(String(content), 'utf8'),
      Buffer.from(`\r\n--${boundary}--`, 'utf8'),
    ]);

    const res = await call('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&supportsAllDrives=true&fields=id',
      { method: 'POST', headers: { Authorization: `Bearer ${token}`, 'Content-Type': `multipart/related; boundary=${boundary}` }, body });
    const { id } = await res.json();
    if (!id) return { ok: false, error: 'Google did not return a document ID' };

    let shared = false;
    if (cfg.sharing === 'anyone') {
      try {
        await call(`https://www.googleapis.com/drive/v3/files/${id}/permissions?supportsAllDrives=true`,
          { method: 'POST', headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' }, body: JSON.stringify({ role: 'reader', type: 'anyone' }) });
        shared = true;
      } catch (err) { logger.warn(`Google Drive: created ${id} but could not share it: ${err.message}`); }
    }
    return { ok: true, id, kind, shared, sharing: cfg.sharing, url: `https://docs.google.com/${K.path}/d/${id}/edit?usp=sharing` };
  } catch (err) {
    if (err.status === 404) folderCache = null;           // our folder vanished: look it up / recreate next time
    logger.error(`Google Drive error: ${err.message}`);
    return { ok: false, error: explain(err, cfg.mode) };
  }
}

const createDocFromHtml = (title, html) => createGoogleFile('doc', title, html);
const createSheetFromXlsx = (title, buffer) => createGoogleFile('sheet', title, buffer);

module.exports = { isConfigured, describe, createDocFromHtml, createSheetFromXlsx, FOLDER_NAME, _resetForTests: () => { tokenCache = { token: null, expiresAt: 0, key: null }; folderCache = null; } };
