/**
 * tweet-gas: X (Twitter) posting backend on Google Apps Script.
 *
 * - Posts to POST https://api.twitter.com/2/tweets with OAuth 1.0a user context.
 * - The four API keys live in Script Properties (never in code):
 *     X_CONSUMER_KEY, X_CONSUMER_SECRET, X_ACCESS_TOKEN, X_ACCESS_TOKEN_SECRET
 * - The web app (doPost) only accepts requests carrying a Google ID token
 *   whose verified email is in ALLOWED_EMAIL. The token is verified
 *   locally (RS256 against Google's published keys, no tokeninfo call);
 *   the required GOOGLE_CLIENT_ID Script Property pins the audience.
 * - A comment inbox: "list_comments" collects comments on the
 *   owner's posts into an "inbox" sheet tab, and "reply_comment"
 *   answers one of them. Both use the normal user auth path below.
 * - A DM inbox: "list_dms" collects direct-message events into a
 *   "dm" sheet tab (with a separate "dm_state" tab for the
 *   read/replied markers), "mark_dm_read" advances the read
 *   marker, and "reply_dm" answers a conversation. Same user
 *   auth path as the comment inbox.
 * - One machine-to-machine exception: social-gas reads the X numbers
 *   (followers + recent post metrics, plus the pay-per-use credit
 *   balance and daily post consumption) through the "sns_snapshot"
 *   action, authorized by the SYNC_TOKEN script property — the same
 *   sync-token pattern alarm-gas uses for the time-table sync. The
 *   X keys stay in this project; social-gas never holds them.
 * - One more read-only exception: the UrlFetch daily consumption
 *   counts ("urlfetch_stats") can be read with the dedicated
 *   URLFETCH_STATS_TOKEN script property (same pattern as
 *   statusboard-gas / ai-gas), so a collector can poll them without
 *   a live owner session. It fails closed while unset and opens
 *   nothing else.
 */

export const API_BASE = 'https://api.twitter.com/2';
export const MEDIA_UPLOAD_URL = 'https://api.x.com/2/media/upload';
export const MAX_MEDIA_PER_POST = 4;
export const MAX_MEDIA_BYTES = 5 * 1024 * 1024;
export const MEDIA_TYPES = ['image/jpeg', 'image/png', 'image/gif', 'image/webp'];
export const SCREEN_NAME = 'freddiefujiwara';
export const LOG_SHEET_NAME = 'log';
export const LOG_DETAIL_MAX = 40000;

// --- Temporary share sessions (temporary access links) ---
// A logged-in owner can issue a URL token that grants the same access
// as the owner for SHARE_TTL_SECONDS without a Google account (for
// tweet, that means posting). Sessions are stored in a dedicated
// sheet (token hashes only, never raw tokens), which doubles as an
// audit log. The sheet is never exposed through the API.

export const SHARE_SHEET_NAME = 'share_sessions';
// One month, so the owner can hand the link over well in advance.
export const SHARE_TTL_SECONDS = 30 * 24 * 60 * 60;
export const SHARE_HEADERS = [
  'token_hash',
  'issued_at',
  'expires_at',
  'revoked_at',
  'access_count',
  'last_accessed_at',
];

// --- Environment separation (staging) ---
// Optional Script Properties; when unset, behavior is identical to the
// original production setup:
// - SPREADSHEET_ID: open this spreadsheet by ID instead of the container
//   spreadsheet, so a standalone staging project can use its own file.
// - DRY_RUN ('1' / 'true'): never call the X API. Posting returns a
//   synthetic result so the whole flow can be exercised safely.

function spreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function isDryRun_() {
  const value = PropertiesService.getScriptProperties().getProperty('DRY_RUN');
  return value === '1' || value === 'true';
}

function getOrCreateSheet_(sheetName, headers) {
  const ss = spreadsheet_();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(headers);
  }
  return sheet;
}

function getSessionSheet(sheetName) {
  return getOrCreateSheet_(sheetName, SHARE_HEADERS);
}

function hashShareToken(token) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(token))
    .map((byte) => ((byte % 256) + 256) % 256)
    .map((byte) => byte.toString(16).padStart(2, '0'))
    .join('');
}

function readSessionRows(sheetName) {
  const sheet = getSessionSheet(sheetName);
  const values = sheet.getDataRange().getValues();
  return { sheet, values };
}

function shareCellIso(value) {
  if (!value) {
    return '';
  }
  if (value instanceof Date) {
    return value.toISOString();
  }
  return String(value);
}

function revokeActiveSessions(sheetName, nowIso) {
  const { sheet, values } = readSessionRows(sheetName);
  values.forEach((row, index) => {
    if (index === 0) {
      return;
    }
    const revokedAt = shareCellIso(row[3]);
    const expiresAt = shareCellIso(row[2]);
    if (!revokedAt && expiresAt && expiresAt > nowIso) {
      sheet.getRange(index + 1, 4).setValue(nowIso);
    }
  });
}

function revokeActiveShareSessions(nowIso) {
  revokeActiveSessions(SHARE_SHEET_NAME, nowIso);
}

function issueSession(sheetName, tokenKey, { revokePrevious = true } = {}) {
  const now = new Date();
  const nowIso = now.toISOString();
  const expiresIso = new Date(now.getTime() + SHARE_TTL_SECONDS * 1000).toISOString();
  if (revokePrevious) {
    revokeActiveSessions(sheetName, nowIso);
  }
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  getSessionSheet(sheetName).appendRow([hashShareToken(token), nowIso, expiresIso, '', 0, '']);
  return {
    [tokenKey]: token,
    issued_at: nowIso,
    expires_at: expiresIso,
    ttl_seconds: SHARE_TTL_SECONDS,
  };
}

function issueShareSession() {
  return issueSession(SHARE_SHEET_NAME, 'share_token');
}

function revokeShareSession() {
  revokeActiveShareSessions(new Date().toISOString());
  return { revoked: true };
}

function validateSessionToken(sheetName, token) {
  if (!token) {
    return null;
  }
  const hash = hashShareToken(token);
  const { sheet, values } = readSessionRows(sheetName);
  const nowIso = new Date().toISOString();
  for (let index = 1; index < values.length; index += 1) {
    const row = values[index];
    if (row[0] !== hash) {
      continue;
    }
    if (shareCellIso(row[3])) {
      return null;
    }
    const expiresAt = shareCellIso(row[2]);
    if (!expiresAt || expiresAt <= nowIso) {
      return null;
    }
    sheet.getRange(index + 1, 5).setValue(Number(row[4] || 0) + 1);
    sheet.getRange(index + 1, 6).setValue(nowIso);
    return { expires_at: expiresAt };
  }
  return null;
}

function validateShareToken(token) {
  return validateSessionToken(SHARE_SHEET_NAME, token);
}

// --- Owner sessions (long-lived sign-in) ---
// Google ID tokens expire after about an hour, which used to drop the
// owner back at the sign-in gate. After a Google sign-in the frontend
// exchanges the ID token for one of these 30-day owner sessions (same
// storage scheme as share sessions, separate sheet) and uses it for all
// later calls. Owner sessions coexist across devices: issuing a new one
// does NOT revoke the others (unlike share links, where reissuing must
// invalidate the old link). The frontend revokes its own session on
// logout.

export const OWNER_SHEET_NAME = 'owner_sessions';

function issueOwnerSession() {
  return issueSession(OWNER_SHEET_NAME, 'session_token', { revokePrevious: false });
}

function validateOwnerToken(token) {
  return validateSessionToken(OWNER_SHEET_NAME, token);
}

function revokeOwnerSession(token) {
  if (token) {
    const hash = hashShareToken(token);
    const { sheet, values } = readSessionRows(OWNER_SHEET_NAME);
    const nowIso = new Date().toISOString();
    values.forEach((row, index) => {
      if (index > 0 && row[0] === hash && !shareCellIso(row[3])) {
        sheet.getRange(index + 1, 4).setValue(nowIso);
      }
    });
  }
  return { revoked: true };
}

/**
 * Appends one row to the "log" sheet of the bound spreadsheet.
 * Logging must never break the main flow, so errors are swallowed.
 * detail is stored as a JSON string in a single cell.
 */
export function logToSheet(action, detail) {
  try {
    const sheet = getOrCreateSheet_(LOG_SHEET_NAME, ['time', 'action', 'detail']);
    sheet.appendRow([new Date().toISOString(), action, JSON.stringify(detail)]);
  } catch (e) {
    // ignore logging failures
  }
}

/**
 * RFC 3986 percent-encoding as required by OAuth 1.0a.
 */
export function percentEncode(value) {
  return encodeURIComponent(String(value)).replace(/[!'()*]/g, (c) =>
    '%' + c.charCodeAt(0).toString(16).toUpperCase()
  );
}

/**
 * Builds the OAuth 1.0a signature base string.
 * params: array of [key, value] pairs (oauth_* plus query/form parameters).
 */
export function signatureBaseString(method, baseUrl, params) {
  const normalized = params
    .map(([k, v]) => [percentEncode(k), percentEncode(v)])
    .sort((a, b) => (a[0] === b[0] ? (a[1] < b[1] ? -1 : 1) : a[0] < b[0] ? -1 : 1))
    .map(([k, v]) => `${k}=${v}`)
    .join('&');
  return [
    method.toUpperCase(),
    percentEncode(baseUrl),
    percentEncode(normalized),
  ].join('&');
}

/**
 * HMAC-SHA1 signature via Apps Script Utilities.
 */
export function hmacSha1Base64(baseString, consumerSecret, tokenSecret) {
  const key = `${percentEncode(consumerSecret)}&${percentEncode(tokenSecret || '')}`;
  // There is no computeHmacSha1Signature in Apps Script; use the generic API.
  const bytes = Utilities.computeHmacSignature(
    Utilities.MacAlgorithm.HMAC_SHA_1,
    baseString,
    key
  );
  return Utilities.base64Encode(bytes);
}

/**
 * Signs a request and returns the OAuth Authorization header value.
 * request: { method, baseUrl, query: {}, form: {} }
 * credentials: { consumerKey, consumerSecret, accessToken, accessTokenSecret }
 * overrides: { nonce, timestamp } for tests.
 */
export function buildAuthorizationHeader(request, credentials, overrides = {}) {
  const nonce =
    overrides.nonce || Utilities.getUuid().replace(/-/g, '');
  const timestamp =
    overrides.timestamp || Math.floor(Date.now() / 1000).toString();

  const oauthParams = [
    ['oauth_consumer_key', credentials.consumerKey],
    ['oauth_nonce', nonce],
    ['oauth_signature_method', 'HMAC-SHA1'],
    ['oauth_timestamp', timestamp],
    ['oauth_token', credentials.accessToken],
    ['oauth_version', '1.0'],
  ];

  const collected = [...oauthParams];
  Object.entries(request.query || {}).forEach(([k, v]) => collected.push([k, String(v)]));
  Object.entries(request.form || {}).forEach(([k, v]) => collected.push([k, String(v)]));

  const baseString = signatureBaseString(request.method, request.baseUrl, collected);
  const signature = hmacSha1Base64(
    baseString,
    credentials.consumerSecret,
    credentials.accessTokenSecret
  );

  const headerParams = [...oauthParams, ['oauth_signature', signature]];
  return (
    'OAuth ' +
    headerParams
      .map(([k, v]) => `${percentEncode(k)}="${percentEncode(v)}"`)
      .join(', ')
  );
}

/**
 * Reads the four X API keys from Script Properties.
 */
export function getCredentials() {
  const props = PropertiesService.getScriptProperties();
  const credentials = {
    consumerKey: props.getProperty('X_CONSUMER_KEY'),
    consumerSecret: props.getProperty('X_CONSUMER_SECRET'),
    accessToken: props.getProperty('X_ACCESS_TOKEN'),
    accessTokenSecret: props.getProperty('X_ACCESS_TOKEN_SECRET'),
  };
  const missing = Object.entries(credentials)
    .filter(([, v]) => !v)
    .map(([k]) => k);
  if (missing.length > 0) {
    throw new Error('Missing Script Properties: ' + missing.join(', '));
  }
  return credentials;
}

function fetchJson(url, options) {
  const response = meteredFetch_(url, { ...options, muteHttpExceptions: true });
  const code = response.getResponseCode();
  const text = response.getContentText();
  let json = null;
  try {
    json = JSON.parse(text);
  } catch (e) {
    // keep json as null; handled by caller via status code
  }
  // Log everything the API returned. The query string is stripped so a
  // credential can never ride into the log in a URL. Two exceptions where
  // only the status is logged: DM endpoints, whose response body must
  // never be stored anywhere (the same rule probeDmAccess follows), and
  // the OAuth2 token endpoint, whose response body IS a credential
  // (the app-only bearer token the usage endpoints are read with).
  const bareUrl = url.split('?')[0];
  const isDmEndpoint = /\/(dm_events|dm_conversations)(\/|$)/.test(bareUrl);
  const isTokenEndpoint = bareUrl.endsWith('/oauth2/token');
  const loggedResponse = isDmEndpoint
    ? '(not logged: DM endpoint)'
    : isTokenEndpoint
      ? '(not logged: credential endpoint)'
      : text.length > LOG_DETAIL_MAX
        ? text.slice(0, LOG_DETAIL_MAX) + '…(truncated)'
        : text;
  logToSheet('fetch', {
    method: (options.method || 'get').toUpperCase(),
    url: bareUrl,
    status: code,
    response: loggedResponse,
  });
  return { code, json, text };
}

// --- Weighted text length (the X 280-character rule) -------------------
// NOTE: up to afa8b79 this project only checked for empty text; the
// weighted-length validation the comment inbox needs did not exist
// here yet. It is implemented once in validateTweetText() below and
// shared by postTweet() and postReply(), so both posting paths apply
// exactly the same rule. Weights follow the X counting rules: most
// Latin / kana code points weigh 1, CJK and emoji weigh 2, and a URL
// weighs 23 regardless of its raw length.

export const MAX_WEIGHTED_LENGTH = 280;
export const URL_WEIGHTED_LENGTH = 23;

function codePointWeight_(codePoint) {
  if (
    codePoint <= 0x10ff ||
    (codePoint >= 0x2000 && codePoint <= 0x200d) ||
    (codePoint >= 0x2010 && codePoint <= 0x201f) ||
    (codePoint >= 0x2032 && codePoint <= 0x2037)
  ) {
    return 1;
  }
  return 2;
}

/**
 * The X weighted length of a text: URLs count as
 * URL_WEIGHTED_LENGTH each, every other code point as 1 or 2.
 */
export function weightedTweetLength(text) {
  const raw = String(text == null ? '' : text);
  let length = 0;
  let rest = raw;
  const urlPattern = /https?:\/\/[^\s]+/g;
  let match = urlPattern.exec(raw);
  while (match) {
    length += URL_WEIGHTED_LENGTH;
    rest = rest.replace(match[0], '');
    match = urlPattern.exec(raw);
  }
  for (const ch of rest) {
    length += codePointWeight_(ch.codePointAt(0));
  }
  return length;
}

/**
 * Shared text validation for posts and replies: non-empty and
 * within the weighted 280 limit. Throws on invalid text.
 */
export function validateTweetText(text) {
  if (!text || typeof text !== 'string' || text.trim() === '') {
    throw new Error('text is empty');
  }
  const length = weightedTweetLength(text);
  if (length > MAX_WEIGHTED_LENGTH) {
    throw new Error(
      `text is too long: weighted length ${length} exceeds ${MAX_WEIGHTED_LENGTH}`
    );
  }
  return text;
}

/**
 * POST /2/tweets with a JSON payload (a plain post, a reply, or
 * a quote — the payload alone differs). Returns { id, text, url }.
 */
function createTweet_(payload) {
  const credentials = getCredentials();
  const url = `${API_BASE}/tweets`;
  const authorization = buildAuthorizationHeader(
    { method: 'POST', baseUrl: url },
    credentials
  );
  const { code, json, text: body } = fetchJson(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: authorization },
    payload: JSON.stringify(payload),
  });
  if (code < 200 || code >= 300 || !json || !json.data || !json.data.id) {
    throw new Error(`X API post failed (${code}): ${body}`);
  }
  return {
    id: json.data.id,
    text: json.data.text,
    url: `https://x.com/${SCREEN_NAME}/status/${json.data.id}`,
  };
}

/**
 * Validates one media item from a post request: { data, type } with
 * data as base64 and type one of MEDIA_TYPES, at most MAX_MEDIA_BYTES
 * once decoded. Throws on an invalid item.
 */
export function validateMediaItem(item) {
  if (!item || typeof item !== 'object') {
    throw new Error('media item must be an object');
  }
  if (!MEDIA_TYPES.includes(item.type)) {
    throw new Error(`unsupported media type: ${item.type}`);
  }
  if (typeof item.data !== 'string' || item.data === '') {
    throw new Error('media data is empty');
  }
  const decodedBytes = Math.ceil((item.data.length * 3) / 4);
  if (decodedBytes > MAX_MEDIA_BYTES) {
    throw new Error(`media is too large: about ${decodedBytes} bytes exceeds ${MAX_MEDIA_BYTES}`);
  }
  return item;
}

/**
 * Uploads one image to X and returns its media id. The upload is a
 * multipart form post, so the body fields stay out of the OAuth
 * signature (buildAuthorizationHeader is called without form/query).
 */
export function uploadMedia(item) {
  validateMediaItem(item);
  const credentials = getCredentials();
  const authorization = buildAuthorizationHeader(
    { method: 'POST', baseUrl: MEDIA_UPLOAD_URL },
    credentials
  );
  const blob = Utilities.newBlob(Utilities.base64Decode(item.data), item.type, 'media');
  const { code, json, text: body } = fetchJson(MEDIA_UPLOAD_URL, {
    method: 'post',
    headers: { Authorization: authorization },
    payload: { media: blob, media_category: 'tweet_image' },
  });
  const id =
    (json && json.data && json.data.id) ||
    (json && (json.media_id_string || json.media_id));
  if (code < 200 || code >= 300 || !id) {
    throw new Error(`X API media upload failed (${code}): ${body}`);
  }
  return String(id);
}

/**
 * Posts a tweet, optionally with images. mediaItems is an array of
 * { data, type } (base64) items, at most MAX_MEDIA_PER_POST; each is
 * uploaded first and attached via media_ids. Returns { id, text, url }.
 */
export function postTweet(text, mediaItems) {
  validateTweetText(text);
  const items = mediaItems || [];
  if (items.length > MAX_MEDIA_PER_POST) {
    throw new Error(`too many media items: ${items.length} exceeds ${MAX_MEDIA_PER_POST}`);
  }
  items.forEach(validateMediaItem);
  if (isDryRun_()) {
    return { id: 'dry-run', text, url: null, dry_run: true };
  }
  const payload = { text };
  if (items.length) {
    payload.media = { media_ids: items.map(uploadMedia) };
  }
  return createTweet_(payload);
}

/**
 * Fetches a tweet by id for verification. Returns { id, text } or null.
 */
export function getTweet(id) {
  const credentials = getCredentials();
  const url = `${API_BASE}/tweets/${encodeURIComponent(id)}`;
  const authorization = buildAuthorizationHeader(
    { method: 'GET', baseUrl: url },
    credentials
  );
  const { code, json } = fetchJson(url, {
    method: 'get',
    headers: { Authorization: authorization },
  });
  if (code < 200 || code >= 300 || !json || !json.data) {
    return null;
  }
  return { id: json.data.id, text: json.data.text };
}

// --- Machine sync token (GAS-to-GAS) ---
// The same pattern alarm-gas uses for the time-table sync: a single
// long-lived token for machine-to-machine calls, kept only in the
// SYNC_TOKEN script property, never in code. Here the token is
// scoped to exactly one read-only action, "sns_snapshot": the
// caller (social-gas) holds the same value as its
// TWEET_GAS_SYNC_TOKEN property and POSTs it with the action, and
// gets the X numbers below back. The token cannot post, issue
// share links, or do anything else.

export const SYNC_ACTIONS = ['sns_snapshot'];

export function validateSyncToken(token) {
  if (!token) {
    return false;
  }
  const expected = PropertiesService.getScriptProperties().getProperty('SYNC_TOKEN');
  return !!expected && String(token) === expected;
}

// --- UrlFetch stats token (collector) ---
// The dedicated stats-only token for action=urlfetch_stats, kept
// only in the URLFETCH_STATS_TOKEN script property, never in code
// (same pattern as statusboard-gas / ai-gas). A collector holding
// only that token can read the UrlFetch daily consumption counts
// without a live owner session / ID token, and the token opens
// nothing else: it is checked only inside the urlfetch_stats
// branches below. It fails closed while the property is unset or
// empty; owner authentication keeps working as before. The share
// link and the sync token still do not unlock the counts.
function validateUrlFetchStatsToken(token) {
  if (typeof token !== 'string' || !token) {
    return false;
  }
  const expected = PropertiesService.getScriptProperties()
    .getProperty('URLFETCH_STATS_TOKEN');
  if (!expected || token.length !== expected.length) {
    return false;
  }
  let diff = 0;
  for (let i = 0; i < expected.length; i++) {
    diff |= token.charCodeAt(i) ^ expected.charCodeAt(i);
  }
  return diff === 0;
}

// How many of the owner's newest posts the SNS snapshot carries.
export const SNS_SNAPSHOT_POSTS_LIMIT = 50;

/**
 * Compact, secret-free summary of an X API error response. Only
 * the status and the response body's own message fields are used,
 * so no credential can leak into a log or a caller's snapshot.
 */
export function summarizeXApiError(code, text) {
  let summary = `HTTP ${code}`;
  let parsed = null;
  try {
    parsed = JSON.parse(text);
  } catch (e) {
    parsed = null;
  }
  const errors = parsed && Array.isArray(parsed.errors) ? parsed.errors : null;
  if (errors && errors.length) {
    const first = errors[0] || {};
    const code = xTextOr_(first.code, null);
    if (code !== null) {
      summary += ` code=${code}`;
    }
    const message = first.message ? xTextOr_(first.message, '') : '';
    if (message) {
      summary += `: ${message.slice(0, 200)}`;
    }
  } else if (parsed && parsed.detail) {
    const detail = xTextOr_(parsed.detail, '');
    if (detail) {
      summary += `: ${detail.slice(0, 200)}`;
    }
  } else if (parsed && parsed.title) {
    const title = xTextOr_(parsed.title, '');
    if (title) {
      summary += `: ${title.slice(0, 200)}`;
    }
  }
  return summary;
}

/**
 * One signed GET against the X API with query parameters. The
 * query values join the OAuth signature (buildAuthorizationHeader
 * takes them as request.query) and the request URL.
 * Returns { code, json, text } like fetchJson.
 */
function withQuery_(baseUrl, query) {
  const queryString = Object.entries(query)
    .map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(String(v))}`)
    .join('&');
  return queryString ? `${baseUrl}?${queryString}` : baseUrl;
}

export function signedGet(path, query, credentials) {
  const baseUrl = `${API_BASE}${path}`;
  const authorization = buildAuthorizationHeader(
    { method: 'GET', baseUrl, query },
    credentials
  );
  return fetchJson(withQuery_(baseUrl, query), {
    method: 'get',
    headers: { Authorization: authorization },
  });
}

// A metric value as a number, or null when the API did not report
// one (absent and non-numeric both read as null, never as 0). Only
// finite numbers and non-blank numeric strings count: a bare
// Number() would invent values from the other JSON shapes
// (Number(true) is 1, Number([5]) is 5, Number('') is 0) and throw
// on an object whose toString is not a function.
const xMetricOrNull = (value) => {
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : null;
  }
  if (typeof value === 'string' && value.trim() !== '') {
    const num = Number(value);
    return Number.isFinite(num) ? num : null;
  }
  return null;
};

// A text field of an outside payload (X API JSON, a request body)
// as a string: strings pass through and numbers/booleans stringify
// exactly as String() always made them, but objects and arrays
// read as the fallback — String() on them either leaks
// "[object Object]" / "a,b" into stored data or throws outright
// when their toString is not a function, which JSON input can
// produce (JSON.parse('{"toString":[]}')).
const xTextOr_ = (value, fallback) => {
  if (value === null || value === undefined) {
    return fallback;
  }
  if (typeof value === 'string') {
    return value;
  }
  if (typeof value === 'number' || typeof value === 'boolean') {
    return String(value);
  }
  return fallback;
};

/**
 * One post entry of the SNS snapshot, from one tweet object of
 * GET /2/users/:id/tweets. Counts the API did not report stay null.
 */
export function buildSnsSnapshotPost(tweet) {
  const metrics = (tweet && tweet.public_metrics) || {};
  return {
    id: xTextOr_(tweet && tweet.id, null),
    posted_at:
      tweet && typeof tweet.created_at === 'string' && tweet.created_at
        ? tweet.created_at
        : null,
    text: xTextOr_(tweet && tweet.text, ''),
    views: xMetricOrNull(metrics.impression_count),
    likes: xMetricOrNull(metrics.like_count),
    reposts: xMetricOrNull(metrics.retweet_count),
    replies: xMetricOrNull(metrics.reply_count),
  };
}

// --- Snapshot log merge -------------------------------------------------
// The user-timeline read below can silently omit a post that
// exists — observed 2026-11-24: the owner's pinned article
// announcement (posted through this app the previous evening)
// never appeared in GET /2/users/:id/tweets, so social-gas
// never collected it. Every original post made through this
// app is in its own log sheet, though (the doPost handler logs
// the new post's id), so the snapshot unions those ids in: a
// logged post the timeline did not return is fetched by id
// (one batch lookup) and merged into recent_posts. The merge
// is best-effort — any failure along the way (sheet unreadable,
// lookup failed) keeps the timeline result exactly as it was.

export const SNS_SNAPSHOT_LOG_IDS_LIMIT = 20;

// How many trailing log rows the merge scans. The log takes a
// row per action (the hourly snapshot alone adds 24 a day), so
// the scan stays on the tail; original posts are a few a day at
// most, and this window always covers the newest logged posts.
export const SNS_SNAPSHOT_LOG_SCAN_ROWS = 600;

/**
 * The post ids of successful original posts in log-sheet
 * values ([time, action, detail] rows, oldest first): newest
 * first, duplicates removed, capped at `limit`. Only the
 * doPost action counts — it is the plain-post path; replies
 * (reply_comment) and DMs stay out, exactly as the timeline's
 * exclude=replies keeps them out. Rows whose detail is not the
 * JSON of a successful post are skipped.
 */
export function extractLoggedPostIds(rows, limit = SNS_SNAPSHOT_LOG_IDS_LIMIT) {
  const ids = [];
  const seen = new Set();
  const list = Array.isArray(rows) ? rows : [];
  for (let i = list.length - 1; i >= 0 && ids.length < limit; i--) {
    const row = list[i];
    if (!Array.isArray(row) || row[1] !== 'doPost') {
      continue;
    }
    let detail = null;
    try {
      detail = JSON.parse(row[2]);
    } catch (e) {
      detail = null;
    }
    if (!detail || detail.ok !== true || detail.dry_run) {
      continue;
    }
    const id = detail.id != null ? String(detail.id) : '';
    if (!id || id === 'dry-run' || seen.has(id)) {
      continue;
    }
    seen.add(id);
    ids.push(id);
  }
  return ids;
}

/**
 * Timeline posts plus extra posts (the logged ones the timeline
 * missed), as one list: deduplicated by id (the timeline entry
 * wins), newest first by posted_at, capped at `limit`. Entries
 * without an id are dropped; a missing posted_at sorts oldest.
 */
export function mergeSnapshotPosts(
  posts,
  extraPosts,
  limit = SNS_SNAPSHOT_POSTS_LIMIT
) {
  const byId = new Map();
  const all = [
    ...(Array.isArray(posts) ? posts : []),
    ...(Array.isArray(extraPosts) ? extraPosts : []),
  ];
  for (const post of all) {
    if (post && post.id != null && String(post.id) !== '') {
      const key = String(post.id);
      if (!byId.has(key)) {
        byId.set(key, post);
      }
    }
  }
  return [...byId.values()]
    .sort((a, b) =>
      String(b.posted_at || '').localeCompare(String(a.posted_at || ''))
    )
    .slice(0, limit);
}

/**
 * The snapshot entries for logged posts the timeline did not
 * return, or [] when there is nothing to add or anything along
 * the way fails. Reads the tail of the log sheet, takes the
 * successful original-post ids, and batch-fetches the missing
 * ones by id (GET /2/tweets?ids=…). A post deleted since it was
 * logged simply does not come back from the lookup and stays
 * out. Never throws.
 */
function fetchLoggedOnlyPosts_(credentials, timelineItems) {
  try {
    const sheet = getOrCreateSheet_(LOG_SHEET_NAME, ['time', 'action', 'detail']);
    const values = sheet.getDataRange().getValues();
    const loggedIds = extractLoggedPostIds(
      values.slice(-SNS_SNAPSHOT_LOG_SCAN_ROWS)
    );
    if (!loggedIds.length) {
      return [];
    }
    const known = new Set(
      (Array.isArray(timelineItems) ? timelineItems : []).map((item) =>
        item && item.id != null ? String(item.id) : ''
      )
    );
    const missing = loggedIds.filter((id) => !known.has(id));
    if (!missing.length) {
      return [];
    }
    const res = signedGet(
      '/tweets',
      { ids: missing.join(','), 'tweet.fields': 'created_at,public_metrics' },
      credentials
    );
    const items = res.json && Array.isArray(res.json.data) ? res.json.data : null;
    if (res.code < 200 || res.code >= 300 || !items) {
      return [];
    }
    return items.map(buildSnsSnapshotPost);
  } catch (e) {
    return [];
  }
}

/**
 * The X numbers social-gas collects hourly: the owner's follower
 * count and newest posts with their public metrics, read with the
 * same OAuth 1.0a credentials this project posts with — the X keys
 * stay in this project only. The two halves fail independently:
 * a failed half reports nulls plus a summary in x_error /
 * posts_error, and the snapshot as a whole still returns ok.
 * Under DRY_RUN nothing is fetched and every value is null.
 */
export function buildSnsSnapshot() {
  const snapshot = {
    ok: true,
    action: 'sns_snapshot',
    collected_at: new Date().toISOString(),
    x: { followers: null, username: null, recent_posts: null },
    x_error: null,
    posts_error: null,
    x_usage: null,
    usage_error: null,
  };
  if (isDryRun_()) {
    snapshot.dry_run = true;
    return snapshot;
  }
  let credentials;
  try {
    credentials = getCredentials();
  } catch (err) {
    snapshot.x_error = String(err && err.message ? err.message : err);
    snapshot.posts_error = snapshot.x_error;
    snapshot.usage_error = snapshot.x_error;
    return snapshot;
  }
  // Usage (credit balance + daily post consumption) fails
  // independently of the profile/posts halves, like they do.
  const usageResult = buildXUsage(credentials);
  snapshot.x_usage = usageResult.usage;
  snapshot.usage_error = usageResult.error;
  const me = signedGet('/users/me', { 'user.fields': 'public_metrics' }, credentials);
  const user = me.json && me.json.data ? me.json.data : null;
  if (me.code < 200 || me.code >= 300 || !user || user.id == null) {
    snapshot.x_error = `x profile: ${summarizeXApiError(me.code, me.text)}`;
    snapshot.posts_error = snapshot.x_error;
    return snapshot;
  }
  snapshot.x.username = user.username != null ? String(user.username) : null;
  snapshot.x.followers = xMetricOrNull(
    user.public_metrics ? user.public_metrics.followers_count : null
  );
  const list = signedGet(
    `/users/${encodeURIComponent(String(user.id))}/tweets`,
    {
      max_results: String(SNS_SNAPSHOT_POSTS_LIMIT),
      'tweet.fields': 'created_at,public_metrics',
      exclude: 'retweets,replies',
    },
    credentials
  );
  const items = list.json && Array.isArray(list.json.data) ? list.json.data : null;
  if (list.code < 200 || list.code >= 300 || !items) {
    snapshot.posts_error = `x posts: ${summarizeXApiError(list.code, list.text)}`;
    return snapshot;
  }
  const timelinePosts = items.map(buildSnsSnapshotPost);
  const loggedOnlyPosts = fetchLoggedOnlyPosts_(credentials, items);
  snapshot.x.recent_posts = mergeSnapshotPosts(timelinePosts, loggedOnlyPosts);
  return snapshot;
}

// --- X API usage (pay-per-use credits) ----------------------------------
// The usage endpoints are app-level: unlike everything else here they
// take an OAuth 2.0 app-only bearer token, not the OAuth 1.0a user
// context. The token is minted from the consumer key/secret pair this
// project already holds (POST /oauth2/token, client_credentials) and
// fetched fresh for each snapshot: the token call is free, the
// snapshot runs hourly, and minting per run means no credential is
// ever cached or stored. The token response is never logged (see
// fetchJson) and the token string never leaves buildXUsage.

export const USAGE_TOKENS_URL = 'https://api.twitter.com/oauth2/token';
// How many days of daily post consumption the snapshot carries
// (the endpoint serves at most 90).
export const USAGE_TWEETS_DAYS = 90;

/**
 * Mints an app-only bearer token from the consumer key/secret.
 * Returns the token string, or null when the token call failed.
 */
function fetchXBearerToken_(credentials) {
  const basic = Utilities.base64Encode(
    `${percentEncode(credentials.consumerKey)}:${percentEncode(credentials.consumerSecret)}`
  );
  const { code, json } = fetchJson(USAGE_TOKENS_URL, {
    method: 'post',
    contentType: 'application/x-www-form-urlencoded',
    payload: 'grant_type=client_credentials',
    headers: { Authorization: `Basic ${basic}` },
  });
  if (code < 200 || code >= 300 || !json || !json.access_token) {
    return null;
  }
  return String(json.access_token);
}

/**
 * One bearer-authenticated GET against the X API. Returns
 * { code, json, text } like fetchJson.
 */
function bearerGet_(path, query, token) {
  return fetchJson(withQuery_(`${API_BASE}${path}`, query), {
    method: 'get',
    headers: { Authorization: `Bearer ${token}` },
  });
}

/**
 * The credit half of the usage data, from GET /2/usage/credits:
 * balances in USD (total, purchased = prepaid, free) plus the free
 * grants with their expiry when the API reports them. Every absent
 * or non-numeric value stays null, never 0.
 */
export function buildUsageCredits(data) {
  const d = data && typeof data === 'object' ? data : {};
  const grants = Array.isArray(d.free_grants)
    ? d.free_grants.map((g) => ({
        amount_usd: xMetricOrNull(g && (g.amount !== undefined ? g.amount : g.amount_usd)),
        expires_at: g && typeof g.expires_at === 'string' ? g.expires_at : null,
      }))
    : null;
  return {
    credit_balance_usd: xMetricOrNull(d.total_balance),
    prepaid_balance_usd: xMetricOrNull(d.prepaid_balance),
    free_balance_usd: xMetricOrNull(d.free_balance),
    free_expires_at: typeof d.expires_at === 'string' ? d.expires_at : null,
    free_grants: grants,
  };
}

/**
 * The daily half of the usage data, from GET /2/usage/tweets:
 * one { date, tweets_consumed } entry per day, oldest first, with
 * the per-app counts of a day summed into one number. Understands
 * both the current shape (daily_project_usage is an array of
 * { date, usage: [{ tweets_consumed }] }) and the legacy one
 * (daily_project_usage.usage is an array of { date, usage }).
 */
export function buildUsageDaily(data) {
  const d = data && typeof data === 'object' ? data : {};
  let entries = null;
  if (Array.isArray(d.daily_project_usage)) {
    entries = d.daily_project_usage;
  } else if (d.daily_project_usage && Array.isArray(d.daily_project_usage.usage)) {
    entries = d.daily_project_usage.usage;
  }
  if (!entries) {
    return null;
  }
  const daily = [];
  for (const entry of entries) {
    if (!entry || typeof entry.date !== 'string') {
      continue;
    }
    // The API reports the day as a full ISO timestamp
    // ("2026-11-10T00:00:00.000Z"); the snapshot carries the plain
    // YYYY-MM-DD date.
    const date = /^\d{4}-\d{2}-\d{2}/.test(entry.date)
      ? entry.date.slice(0, 10)
      : entry.date;
    // A day that does not exist (2026-02-30, month 13) is skipped:
    // the API reports real days only, so an impossible date means
    // the payload is deformed and the day must not enter the series.
    const dateMatch = /^(\d{4})-(\d{2})-(\d{2})$/.exec(date);
    if (dateMatch) {
      const year = Number(dateMatch[1]);
      const month = Number(dateMatch[2]);
      const day = Number(dateMatch[3]);
      const probe = new Date(Date.UTC(year, month - 1, day));
      if (
        probe.getUTCFullYear() !== year ||
        probe.getUTCMonth() !== month - 1 ||
        probe.getUTCDate() !== day
      ) {
        continue;
      }
    }
    let consumed = null;
    if (Array.isArray(entry.usage)) {
      let sum = 0;
      let seen = false;
      for (const perApp of entry.usage) {
        const n = xMetricOrNull(perApp && perApp.tweets_consumed);
        if (n !== null) {
          sum += n;
          seen = true;
        }
      }
      consumed = seen ? sum : null;
    } else {
      consumed = xMetricOrNull(entry.usage);
    }
    daily.push({ date, tweets_consumed: consumed });
  }
  daily.sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0));
  return daily;
}

/**
 * Reads the X API usage for the snapshot: the credit balance
 * (GET /2/usage/credits) and the daily post consumption
 * (GET /2/usage/tweets). The two calls fail independently — the
 * half that succeeded is returned, the failed half stays null and
 * is named in the error. Returns { usage, error }; usage itself is
 * null only when no bearer token could be minted.
 */
export function buildXUsage(credentials) {
  let token = null;
  try {
    token = fetchXBearerToken_(credentials);
  } catch (err) {
    token = null;
  }
  if (!token) {
    return { usage: null, error: 'usage: bearer token request failed' };
  }
  const usage = {
    credit_balance_usd: null,
    prepaid_balance_usd: null,
    free_balance_usd: null,
    free_expires_at: null,
    free_grants: null,
    daily_posts: null,
    project_cap: null,
    cycle_posts_consumed: null,
  };
  let error = null;
  try {
    const credits = bearerGet_('/usage/credits', {}, token);
    const creditsData =
      credits.json && credits.json.data && typeof credits.json.data === 'object'
        ? credits.json.data
        : null;
    if (credits.code < 200 || credits.code >= 300 || !creditsData) {
      error = `usage credits: ${summarizeXApiError(credits.code, credits.text)}`;
    } else {
      Object.assign(usage, buildUsageCredits(creditsData));
    }
  } catch (err) {
    error = `usage credits: ${String(err && err.message ? err.message : err)}`;
  }
  try {
    // Without usage.fields the endpoint returns only the cycle
    // summary (project_usage / project_cap); the daily breakdown
    // has to be asked for explicitly.
    const tweets = bearerGet_(
      '/usage/tweets',
      { days: String(USAGE_TWEETS_DAYS), 'usage.fields': 'daily_project_usage' },
      token
    );
    const tweetsData =
      tweets.json && tweets.json.data && typeof tweets.json.data === 'object'
        ? tweets.json.data
        : null;
    if (tweets.code < 200 || tweets.code >= 300 || !tweetsData) {
      const tweetsError = `usage tweets: ${summarizeXApiError(tweets.code, tweets.text)}`;
      error = error ? `${error}; ${tweetsError}` : tweetsError;
    } else {
      usage.daily_posts = buildUsageDaily(tweetsData);
      usage.project_cap = xMetricOrNull(tweetsData.project_cap);
      usage.cycle_posts_consumed = xMetricOrNull(tweetsData.project_usage);
    }
  } catch (err) {
    const tweetsError = `usage tweets: ${String(err && err.message ? err.message : err)}`;
    error = error ? `${error}; ${tweetsError}` : tweetsError;
  }
  return { usage, error };
}

// --- Comment inbox ------------------------------------------------------
// Two user-authenticated actions (the same Google ID token / share
// session path as posting; the sync token can NOT reach them — it is
// scoped to sns_snapshot only):
// - "list_comments": collect comments on the owner's posts from the
//   mentions timeline, a per-conversation recent search, and the
//   quote tweets of the owner's quoted posts, store them in
//   the "inbox" sheet, and return them newest first. Every comment
//   carries a "kind" (mention / reply / quote; quote wins whenever a
//   tweet quotes one of the owner's posts).
// - "reply_comment": post a reply to one stored comment and mark
//   the inbox row as replied. With as_quote it quotes the comment
//   instead of replying to it.
// Authorization caveat: mentions and especially the recent-search
// endpoint are not available on every X API plan/tier, and an app
// without the right access gets 401/403 for them. list_comments
// therefore treats search and quote failures as degraded results
// (the other sources, plus a note) instead of failing the action.

export const INBOX_SHEET_NAME = 'inbox';
export const INBOX_HEADERS = [
  'comment_id',
  'author_id',
  'author_username',
  'author_name',
  'text',
  'created_at',
  'in_reply_to_tweet_id',
  'conversation_id',
  'status',
  'our_reply_id',
  'first_seen_at',
  'last_seen_at',
  'kind',
];
// 1-based column numbers in the inbox sheet, matching INBOX_HEADERS.
const INBOX_COL_STATUS = 9;
const INBOX_COL_OUR_REPLY_ID = 10;
const INBOX_COL_LAST_SEEN_AT = 12;
const INBOX_COL_KIND = 13;

// The three comment kinds stored in the inbox "kind" column.
export const INBOX_KINDS = ['mention', 'reply', 'quote'];
// Priority when the same tweet is seen through several sources (or
// a stored row already carries a kind): quote beats reply beats
// mention, so a kind once recorded is never downgraded or erased
// by a later collection.
const INBOX_KIND_PRIORITY_ = { mention: 1, reply: 2, quote: 3 };

export const INBOX_MENTIONS_MAX_RESULTS = 100;
// The conversation search costs one search request per own post,
// and recent search is the most quota-sensitive endpoint here, so
// the targets are capped at the newest posts of the last 7 days:
// at most INBOX_SEARCH_POSTS_LIMIT search calls per list_comments
// run, which keeps a polling frontend from draining the quota while
// still covering the window where new comments realistically land.
export const INBOX_SEARCH_WINDOW_DAYS = 7;
export const INBOX_SEARCH_POSTS_LIMIT = 10;
export const INBOX_SEARCH_MAX_RESULTS = 100;
// Third source: quote tweets. The owner's posts come from the one
// shared fetch (at most 100 of them, newest first); among them,
// only those whose public_metrics report quote_count > 0 are
// queried, and the quote_tweets calls themselves are capped at
// INBOX_QUOTE_CALLS_LIMIT per list_comments run, so the quote
// source stays bounded like the conversation search. There is no
// age window: a quoted post keeps surfacing its quotes no matter
// how old it is (quotes are rare, so the call cap is enough).
export const INBOX_QUOTE_CALLS_LIMIT = 10;
export const INBOX_QUOTE_MAX_RESULTS = 100;

const INBOX_TWEET_FIELDS = 'created_at,conversation_id,in_reply_to_user_id,referenced_tweets';

function getInboxSheet() {
  const ss = spreadsheet_();
  let sheet = ss.getSheetByName(INBOX_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(INBOX_SHEET_NAME);
    sheet.appendRow(INBOX_HEADERS);
    return sheet;
  }
  // Migrate a pre-kind sheet in place: rows written before the
  // "kind" column existed simply have no value in it, which the
  // rest of the inbox treats as the legacy (mention/reply) kind.
  try {
    const values = sheet.getDataRange().getValues();
    const header = values && values.length > 0 ? values[0] : null;
    if (header && header.length < INBOX_HEADERS.length) {
      for (let col = header.length + 1; col <= INBOX_HEADERS.length; col += 1) {
        sheet.getRange(1, col).setValue(INBOX_HEADERS[col - 1]);
      }
    }
  } catch (e) {
    // header migration must never break collection
  }
  return sheet;
}

/**
 * The kind of one inbox comment. A referenced_tweets entry of
 * type "quoted" that points at one of the owner's own posts makes
 * it a quote, and that wins over every other signal (including a
 * "replied_to" reference on the same tweet and the source the
 * tweet was collected through). Without a quote reference the
 * source kind wins when one is given, then a "replied_to"
 * reference makes it a reply, and anything else is a mention.
 * ownPostIds may be an array/Set of the owner's post ids, or null
 * when they are unknown (then any "quoted" reference counts).
 */
export function determineInboxKind(tweet, ownPostIds, sourceKind) {
  const referenced =
    tweet && Array.isArray(tweet.referenced_tweets) ? tweet.referenced_tweets : [];
  const ownList =
    ownPostIds == null
      ? null
      : Array.isArray(ownPostIds) || ownPostIds instanceof Set
        ? [...ownPostIds]
        : [];
  const ownSet =
    ownList === null
      ? null
      : new Set(ownList.map((id) => xTextOr_(id, null)).filter((id) => id !== null));
  const quotesOwnPost = referenced.some((ref) => {
    if (!ref || ref.type !== 'quoted') {
      return false;
    }
    const refId = xTextOr_(ref.id, null);
    return refId !== null && (ownSet === null || ownSet.has(refId));
  });
  if (quotesOwnPost) {
    return 'quote';
  }
  if (sourceKind && INBOX_KINDS.includes(sourceKind)) {
    return sourceKind;
  }
  if (referenced.some((ref) => ref && ref.type === 'replied_to')) {
    return 'reply';
  }
  return 'mention';
}

// The higher-priority kind of two (possibly empty) kinds, or ''
// when neither is a known kind. Used so a stored kind is never
// erased or downgraded by a re-collection (see INBOX_KIND_PRIORITY_).
function mergeInboxKind_(existingKind, newKind) {
  const existing = INBOX_KINDS.includes(existingKind) ? existingKind : '';
  const incoming = INBOX_KINDS.includes(newKind) ? newKind : '';
  if (!existing) {
    return incoming;
  }
  if (!incoming) {
    return existing;
  }
  return INBOX_KIND_PRIORITY_[incoming] > INBOX_KIND_PRIORITY_[existing]
    ? incoming
    : existing;
}

// The kind a comment is reported with: its recorded kind, or —
// for a legacy row whose kind cell is still empty — the kind it
// would have carried before the column existed (a reply when it
// replies to a tweet, a mention otherwise).
function publicInboxKind_(comment) {
  if (comment && INBOX_KINDS.includes(comment.kind)) {
    return comment.kind;
  }
  return comment && comment.in_reply_to_tweet_id ? 'reply' : 'mention';
}

function usersByIdFromIncludes_(json) {
  const users = {};
  const list =
    json && json.includes && Array.isArray(json.includes.users) ? json.includes.users : [];
  list.forEach((user) => {
    const id = user ? xTextOr_(user.id, null) : null;
    if (id !== null) {
      users[id] = {
        username: xTextOr_(user.username, ''),
        name: xTextOr_(user.name, ''),
      };
    }
  });
  return users;
}

/**
 * Normalizes one raw X tweet object into an inbox comment, or
 * returns null for items the inbox must not carry: the owner's own
 * posts and reposts (referenced_tweets with type "retweeted", plus
 * the legacy "RT @" text prefix when references are absent).
 * A tweet with no text at all still counts when it reaches here
 * through the quote source: the quote itself is the comment.
 * options: { ownPostIds, sourceKind } — see determineInboxKind.
 */
export function normalizeInboxComment(tweet, usersById, ownId, options = {}) {
  if (!tweet || tweet.id == null) {
    return null;
  }
  const commentId = xTextOr_(tweet.id, null);
  if (commentId === null) {
    return null;
  }
  const authorId = xTextOr_(tweet.author_id, '');
  if (authorId && String(ownId) === authorId) {
    return null;
  }
  const referenced = Array.isArray(tweet.referenced_tweets) ? tweet.referenced_tweets : [];
  if (referenced.some((ref) => ref && ref.type === 'retweeted')) {
    return null;
  }
  const text = xTextOr_(tweet.text, '');
  if (referenced.length === 0 && text.startsWith('RT @')) {
    return null;
  }
  const repliedTo = referenced.find((ref) => ref && ref.type === 'replied_to');
  const author = (usersById && usersById[authorId]) || {};
  return {
    comment_id: commentId,
    author_id: authorId,
    author_username: author.username ? xTextOr_(author.username, '') : '',
    author_name: author.name ? xTextOr_(author.name, '') : '',
    text,
    created_at: typeof tweet.created_at === 'string' ? tweet.created_at : '',
    in_reply_to_tweet_id: repliedTo ? xTextOr_(repliedTo.id, '') : '',
    conversation_id: xTextOr_(tweet.conversation_id, ''),
    kind: determineInboxKind(tweet, options.ownPostIds, options.sourceKind),
  };
}

function normalizeInboxComments_(json, ownId, options = {}) {
  const usersById = usersByIdFromIncludes_(json);
  const items = json && Array.isArray(json.data) ? json.data : [];
  return items
    .map((tweet) => normalizeInboxComment(tweet, usersById, ownId, options))
    .filter((comment) => comment !== null);
}

/**
 * Chooses the owner's posts whose conversations get a reply
 * search: newest first, only those created within the last
 * INBOX_SEARCH_WINDOW_DAYS days, capped at
 * INBOX_SEARCH_POSTS_LIMIT (see the constant's comment for why).
 */
export function selectConversationSearchTargets(posts, nowMs) {
  const cutoff = nowMs - INBOX_SEARCH_WINDOW_DAYS * 24 * 60 * 60 * 1000;
  return (Array.isArray(posts) ? posts : [])
    .filter(
      (post) =>
        post &&
        xTextOr_(post.id, null) !== null &&
        typeof post.created_at === 'string' &&
        post.created_at
    )
    .map((post) => ({ id: xTextOr_(post.id, null), createdMs: Date.parse(post.created_at) }))
    .filter((post) => Number.isFinite(post.createdMs) && post.createdMs >= cutoff)
    .sort((a, b) => b.createdMs - a.createdMs)
    .slice(0, INBOX_SEARCH_POSTS_LIMIT)
    .map((post) => post.id);
}

/**
 * Chooses the owner's posts whose quote tweets get fetched:
 * among the fetched posts (the one shared fetch, at most 100),
 * newest first, only posts whose public_metrics report
 * quote_count > 0 are kept — however old they are — and the
 * result is capped at INBOX_QUOTE_CALLS_LIMIT so a list_comments
 * run never makes more quote_tweets calls than that.
 */
export function selectQuoteTargets(posts) {
  return (Array.isArray(posts) ? posts : [])
    .filter(
      (post) =>
        post &&
        xTextOr_(post.id, null) !== null &&
        typeof post.created_at === 'string' &&
        post.created_at
    )
    .map((post) => ({
      id: xTextOr_(post.id, null),
      createdMs: Date.parse(post.created_at),
      quoteCount: xMetricOrNull(post.public_metrics ? post.public_metrics.quote_count : null),
    }))
    .filter((post) => Number.isFinite(post.createdMs))
    .sort((a, b) => b.createdMs - a.createdMs)
    .filter((post) => post.quoteCount != null && post.quoteCount > 0)
    .slice(0, INBOX_QUOTE_CALLS_LIMIT)
    .map((post) => post.id);
}

// Indexes sheet data rows by their first cell (the id column),
// skipping the header row. Shared by the inbox and DM upserts.
function indexRowsByFirstCell_(values) {
  const byId = new Map();
  values.forEach((row, index) => {
    if (index > 0 && row[0] != null && row[0] !== '') {
      byId.set(String(row[0]), { row, rowNumber: index + 1 });
    }
  });
  return byId;
}

// Writes [column, value] pairs into one sheet row.
function setCells_(sheet, rowNumber, pairs) {
  pairs.forEach(([col, value]) => {
    sheet.getRange(rowNumber, col).setValue(value);
  });
}

/**
 * Upserts comments into the inbox sheet and returns them with
 * their stored status / our_reply_id merged in. Existing rows
 * keep status, our_reply_id and first_seen_at untouched; only the
 * descriptive fields and last_seen_at are refreshed, so collecting
 * again can never un-reply a comment that was already answered.
 * Storage failures are swallowed like logToSheet failures (the
 * caller still gets the freshly collected comments, all "new").
 */
export function upsertInboxComments(comments) {
  const nowIso = new Date().toISOString();
  let existingById = new Map();
  let sheet = null;
  try {
    sheet = getInboxSheet();
    existingById = indexRowsByFirstCell_(sheet.getDataRange().getValues());
  } catch (e) {
    sheet = null;
    existingById = new Map();
  }
  return (Array.isArray(comments) ? comments : [])
    .map((comment) => {
      if (!comment || typeof comment !== 'object') {
        return null;
      }
      const existing = existingById.get(comment.comment_id);
    // The kind is merged by priority and never taken from a single
    // side alone: a stored "quote" survives a later mention/reply
    // re-collection, a legacy row (kind still empty) adopts the
    // freshly determined kind, and a kind-less incoming comment
    // (direct callers of this function) falls back to the kind its
    // reply reference implies.
    const incomingKind = INBOX_KINDS.includes(comment.kind)
      ? comment.kind
      : comment.in_reply_to_tweet_id
        ? 'reply'
        : 'mention';
    const merged = {
      ...comment,
      status: existing ? String(existing.row[INBOX_COL_STATUS - 1] || 'new') : 'new',
      our_reply_id: existing ? String(existing.row[INBOX_COL_OUR_REPLY_ID - 1] || '') : '',
      kind: mergeInboxKind_(
        existing ? String(existing.row[INBOX_COL_KIND - 1] || '') : '',
        incomingKind
      ),
    };
    if (!sheet) {
      return merged;
    }
    try {
      if (existing) {
        setCells_(sheet, existing.rowNumber, [
          [2, comment.author_id],
          [3, comment.author_username],
          [4, comment.author_name],
          [5, comment.text],
          [6, comment.created_at],
          [7, comment.in_reply_to_tweet_id],
          [8, comment.conversation_id],
          [INBOX_COL_LAST_SEEN_AT, nowIso],
          [INBOX_COL_KIND, merged.kind],
        ]);
      } else {
        sheet.appendRow([
          comment.comment_id,
          comment.author_id,
          comment.author_username,
          comment.author_name,
          comment.text,
          comment.created_at,
          comment.in_reply_to_tweet_id,
          comment.conversation_id,
          'new',
          '',
          nowIso,
          nowIso,
          merged.kind,
        ]);
      }
    } catch (e) {
      // one bad row must not lose the rest of the batch
    }
      return merged;
    })
    .filter((merged) => merged !== null);
}

// How many stored inbox rows list_comments merges back in. The X
// sources only return a recent window (mentions max 100, reply
// search 7 days), so a stored comment the API stops returning —
// e.g. its author account disappears — would otherwise vanish
// from the inbox while still sitting unreplied in the sheet.
export const INBOX_STORED_LIMIT = 200;

/**
 * Reads stored inbox rows back as comments, newest first, capped
 * at INBOX_STORED_LIMIT. Storage failures degrade to an empty
 * list (the freshly collected comments still go out).
 */
export function readStoredInboxComments() {
  try {
    const values = getInboxSheet().getDataRange().getValues();
    const cell = (row, col) => xTextOr_(row[col - 1], '');
    return values
      .slice(1)
      .filter((row) => row && row[0] != null && row[0] !== '')
      .map((row) => ({
        comment_id: String(row[0]),
        author_id: cell(row, 2),
        author_username: cell(row, 3),
        author_name: cell(row, 4),
        text: cell(row, 5),
        created_at: cell(row, 6),
        in_reply_to_tweet_id: cell(row, 7),
        conversation_id: cell(row, 8),
        status: cell(row, INBOX_COL_STATUS) || 'new',
        our_reply_id: cell(row, INBOX_COL_OUR_REPLY_ID),
        kind: cell(row, INBOX_COL_KIND),
      }))
      .sort((a, b) => (a.created_at < b.created_at ? 1 : a.created_at > b.created_at ? -1 : 0))
      .slice(0, INBOX_STORED_LIMIT);
  } catch (e) {
    return [];
  }
}

function publicInboxComment_(comment) {
  return {
    comment_id: comment.comment_id,
    author_id: comment.author_id,
    author_username: comment.author_username,
    author_name: comment.author_name,
    text: comment.text,
    created_at: comment.created_at,
    in_reply_to_tweet_id: comment.in_reply_to_tweet_id,
    conversation_id: comment.conversation_id,
    status: comment.status,
    our_reply_id: comment.our_reply_id,
    kind: publicInboxKind_(comment),
  };
}

/**
 * The owner's own profile (GET /2/users/me), shared by the
 * comment and DM inbox collectors. Throws the "X API profile
 * failed" error when the read fails.
 */
function fetchOwnProfile_(credentials) {
  const me = signedGet('/users/me', {}, credentials);
  const meData = me.json && me.json.data ? me.json.data : null;
  if (me.code < 200 || me.code >= 300 || !meData || meData.id == null) {
    throw new Error(`X API profile failed: ${summarizeXApiError(me.code, me.text)}`);
  }
  return meData;
}

/**
 * Backs the "list_comments" action. Returns
 * { ok: true, comments: [...newest first], note? }.
 * Mentions failure throws (the action then reports ok:false via
 * doPost); search and quote failures only degrade with a note.
 * Under DRY_RUN the X API is never called.
 */
export function listComments() {
  if (isDryRun_()) {
    return { ok: true, dry_run: true, comments: [] };
  }
  const credentials = getCredentials();
  const meData = fetchOwnProfile_(credentials);
  const ownId = String(meData.id);

  // The owner's own posts are fetched first (one call shared by
  // the conversation search and the quote source): their ids are
  // what lets a "quoted" reference be recognized as quoting the
  // owner, and their public_metrics carry the quote counts. A
  // failure here only degrades the two per-post sources below —
  // the mentions timeline further down stands on its own.
  const ownPosts = signedGet(
    `/users/${encodeURIComponent(ownId)}/tweets`,
    {
      max_results: '100',
      exclude: 'retweets,replies',
      'tweet.fields': 'created_at,public_metrics',
    },
    credentials
  );
  const ownItems =
    ownPosts.code >= 200 && ownPosts.code < 300 && ownPosts.json && Array.isArray(ownPosts.json.data)
      ? ownPosts.json.data
      : null;
  const ownPostIds = ownItems
    ? ownItems.map((post) => xTextOr_(post && post.id, null)).filter((id) => id !== null)
    : null;

  const mentions = signedGet(
    `/users/${encodeURIComponent(ownId)}/mentions`,
    {
      max_results: String(INBOX_MENTIONS_MAX_RESULTS),
      expansions: 'author_id',
      'tweet.fields': INBOX_TWEET_FIELDS,
    },
    credentials
  );
  if (mentions.code < 200 || mentions.code >= 300 || !mentions.json) {
    throw new Error(`X API mentions failed: ${summarizeXApiError(mentions.code, mentions.text)}`);
  }
  const byId = new Map();
  // Merges one collected comment into the map: a tweet seen
  // through several sources is kept once, and its kind is the
  // highest-priority kind any source determined for it.
  const addComment = (comment) => {
    const existing = byId.get(comment.comment_id);
    if (!existing) {
      byId.set(comment.comment_id, comment);
      return;
    }
    const kind = mergeInboxKind_(existing.kind, comment.kind);
    if (kind !== existing.kind) {
      byId.set(comment.comment_id, { ...existing, kind });
    }
  };
  normalizeInboxComments_(mentions.json, ownId, { ownPostIds }).forEach(addComment);

  // Second source: direct replies to the owner's recent posts,
  // which the mentions timeline can miss (e.g. when the reply does
  // not @-mention the owner). Any failure here — the endpoint is
  // plan-gated, so 401/403 is expected on tiers without search —
  // degrades to the mentions result instead of failing the action.
  // Third source: quote tweets of the owner's quoted posts.
  // It degrades the same way, independently of the search source.
  const notes = [];
  if (!ownItems) {
    notes.push('conversation reply search unavailable; showing mentions only');
    notes.push('quote search unavailable; quotes may be missing');
  } else {
    const targets = selectConversationSearchTargets(ownItems, Date.now());
    let searchFailed = false;
    targets.forEach((postId) => {
      const found = signedGet(
        '/tweets/search/recent',
        {
          query: `conversation_id:${postId} is:reply`,
          max_results: String(INBOX_SEARCH_MAX_RESULTS),
          expansions: 'author_id',
          'tweet.fields': INBOX_TWEET_FIELDS,
        },
        credentials
      );
      if (found.code < 200 || found.code >= 300 || !found.json) {
        searchFailed = true;
        return;
      }
      normalizeInboxComments_(found.json, ownId, { ownPostIds }).forEach(addComment);
    });
    if (searchFailed) {
      notes.push('conversation reply search failed for some posts; results may be incomplete');
    }

    const quoteTargets = selectQuoteTargets(ownItems);
    let quoteFailed = false;
    quoteTargets.forEach((postId) => {
      const found = signedGet(
        `/tweets/${encodeURIComponent(postId)}/quote_tweets`,
        {
          max_results: String(INBOX_QUOTE_MAX_RESULTS),
          expansions: 'author_id',
          'tweet.fields': INBOX_TWEET_FIELDS,
        },
        credentials
      );
      if (found.code < 200 || found.code >= 300 || !found.json) {
        quoteFailed = true;
        return;
      }
      normalizeInboxComments_(found.json, ownId, {
        ownPostIds,
        sourceKind: 'quote',
      }).forEach(addComment);
    });
    if (quoteFailed) {
      notes.push('quote search failed for some posts; results may be incomplete');
    }
  }

  const stored = upsertInboxComments([...byId.values()]);
  // Merge the stored rows back in: a comment the X sources no
  // longer return (outside the mentions window, older than the
  // 7-day reply search, or its author account gone) must stay
  // visible while it sits in the sheet. Freshly collected rows
  // win over their stored copies.
  const mergedById = new Map();
  readStoredInboxComments().forEach((comment) => mergedById.set(comment.comment_id, comment));
  stored.forEach((comment) => mergedById.set(comment.comment_id, comment));
  const merged = [...mergedById.values()];
  merged.sort((a, b) => (a.created_at < b.created_at ? 1 : a.created_at > b.created_at ? -1 : 0));
  const result = { ok: true, comments: merged.map(publicInboxComment_) };
  if (notes.length > 0) {
    result.note = notes.join('; ');
  }
  return result;
}

/**
 * Posts a reply to the tweet commentId. Same shape and DRY_RUN
 * behavior as postTweet. Returns { id, text, url }.
 * With options.asQuote the post quotes commentId instead:
 * the payload carries quote_tweet_id and no reply object at all.
 */
// An action target id (tweet / conversation / event id) from a
// request body, as text: strings and numbers only. An array or
// object must never be String()-coerced into a target —
// String(['123']) is '123', which would silently reply to / send
// into / mark a target the caller never named — and an object
// whose toString is not a function throws inside String().
const idTextOrEmpty_ = (value) =>
  typeof value === 'string' || typeof value === 'number' ? String(value) : '';

export function postReply(text, commentId, options = {}) {
  validateTweetText(text);
  if (!commentId || idTextOrEmpty_(commentId).trim() === '') {
    throw new Error('comment_id is empty');
  }
  if (isDryRun_()) {
    return { id: 'dry-run', text, url: null, dry_run: true };
  }
  return createTweet_(
    options.asQuote
      ? { text, quote_tweet_id: String(commentId) }
      : { text, reply: { in_reply_to_tweet_id: String(commentId) } }
  );
}

/**
 * Marks one inbox row as replied and records our reply's id.
 * Returns true when a matching row was found. Storage failures
 * are swallowed (false) so a posted reply is never reported as
 * failed just because the bookkeeping write failed.
 */
export function markInboxCommentReplied(commentId, replyId) {
  try {
    const sheet = getInboxSheet();
    const values = sheet.getDataRange().getValues();
    for (let index = 1; index < values.length; index += 1) {
      if (String(values[index][0]) === String(commentId)) {
        sheet.getRange(index + 1, INBOX_COL_STATUS).setValue('replied');
        sheet.getRange(index + 1, INBOX_COL_OUR_REPLY_ID).setValue(String(replyId));
        return true;
      }
    }
  } catch (e) {
    // ignore bookkeeping failures
  }
  return false;
}

/**
 * Backs the "reply_comment" action: validates the text with the
 * shared weighted-length rule, posts the reply, verifies it with
 * GET /2/tweets/:id exactly like the plain post flow, then marks
 * the inbox row replied. With options.asQuote the post quotes the
 * comment instead of replying to it; verification and the inbox
 * update are exactly the same, and the result carries
 * quote_tweet_id (and as_quote) instead of in_reply_to_tweet_id.
 * Under DRY_RUN nothing is posted and the inbox row is left
 * untouched.
 */
export function replyToComment(commentId, text, options = {}) {
  const asQuote = !!(options && options.asQuote);
  const posted = postReply(text, commentId, { asQuote });
  const verified = posted.dry_run ? { id: posted.id, text: posted.text } : getTweet(posted.id);
  const result = {
    ok: true,
    id: posted.id,
    url: posted.url,
    postedText: posted.text,
    verifiedText: verified ? verified.text : null,
    comment_id: String(commentId),
  };
  if (asQuote) {
    result.as_quote = true;
    result.quote_tweet_id = String(commentId);
  } else {
    result.in_reply_to_tweet_id = String(commentId);
  }
  if (posted.dry_run) {
    result.dry_run = true;
    return result;
  }
  result.inbox_updated = markInboxCommentReplied(commentId, posted.id);
  return result;
}

// --- DM inbox -----------------------------------------------------------
// Three more user-authenticated actions (the same Google ID token /
// share session path as the comment inbox; the sync token can NOT
// reach them — it is scoped to sns_snapshot only):
// - "list_dms": fetch the newest DM events (GET /2/dm_events,
//   MessageCreate only, at most DM_EVENTS_MAX_PAGES pages), upsert
//   them into the "dm" sheet, and return them grouped into
//   conversations, newest conversation first.
// - "mark_dm_read": advance a conversation's read marker.
// - "reply_dm": send one DM into a conversation and advance both
//   the read and replied markers to the sent event.
// Storage mirrors the comment inbox: per the owner's explicit
// decision the "dm" tab keeps the full message text, exactly like
// the "inbox" tab keeps comment text. Read/replied markers live in
// the separate "dm_state" tab, so re-collecting events can never
// clobber them (the inbox folds the same state into its status
// column instead, because a comment's reply is itself a tweet).

export const DM_SHEET_NAME = 'dm';
export const DM_HEADERS = [
  'event_id',
  'conversation_id',
  'sender_id',
  'sender_username',
  'sender_name',
  'text',
  'created_at',
  'is_mine',
  'first_seen_at',
  'last_seen_at',
];
// 1-based column numbers in the dm sheet, matching DM_HEADERS.
const DM_COL_LAST_SEEN_AT = 10;

export const DM_STATE_SHEET_NAME = 'dm_state';
export const DM_STATE_HEADERS = [
  'conversation_id',
  'last_read_event_id',
  'last_replied_event_id',
  'updated_at',
];
// 1-based column numbers in the dm_state sheet.
const DM_STATE_COL_LAST_READ = 2;
const DM_STATE_COL_LAST_REPLIED = 3;
const DM_STATE_COL_UPDATED_AT = 4;

export const DM_EVENTS_MAX_RESULTS = 100;
// The events endpoint is polled by the frontend, so fetching is
// capped at two pages (200 events) per list_dms run no matter how
// many next_tokens the API offers.
export const DM_EVENTS_MAX_PAGES = 2;
// Each conversation carries at most this many newest messages.
export const DM_MESSAGES_PER_CONVERSATION = 20;
// DM texts allow far more than a tweet: the limit here is a plain
// code-point count (NOT the weighted 280 rule), per the API
// contract agreed with the frontend.
export const DM_REPLY_MAX_CODE_POINTS = 10000;

function getDmSheet() {
  return getOrCreateSheet_(DM_SHEET_NAME, DM_HEADERS);
}

function getDmStateSheet() {
  return getOrCreateSheet_(DM_STATE_SHEET_NAME, DM_STATE_HEADERS);
}

/**
 * Compares two X event ids as numeric strings. X ids exceed
 * Number.MAX_SAFE_INTEGER, so the comparison goes through BigInt
 * (with a length-then-lexicographic fallback for non-numeric ids)
 * instead of ever falling back to Number, where distinct ids can
 * collapse into the same value. Returns -1, 0 or 1.
 */
export function compareDmEventIds(a, b) {
  const sa = a == null ? '' : String(a);
  const sb = b == null ? '' : String(b);
  if (sa === sb) {
    return 0;
  }
  try {
    const ba = BigInt(sa);
    const bb = BigInt(sb);
    return ba < bb ? -1 : 1;
  } catch (e) {
    if (sa.length !== sb.length) {
      return sa.length < sb.length ? -1 : 1;
    }
    return sa < sb ? -1 : 1;
  }
}

// Chronological order for DM messages: created_at first, the
// numeric event id breaks ties (and a missing created_at).
function compareDmMessages_(a, b) {
  const ca = a.created_at || '';
  const cb = b.created_at || '';
  if (ca !== cb) {
    return ca < cb ? -1 : 1;
  }
  return compareDmEventIds(a.event_id, b.event_id);
}

// User lookup for DM payloads. Unlike the inbox variant, absent
// names/usernames stay null: the DM API contract types them as
// string|null, not as empty strings.
function dmUsersById_(json) {
  const users = {};
  const list =
    json && json.includes && Array.isArray(json.includes.users) ? json.includes.users : [];
  list.forEach((user) => {
    const id = user ? xTextOr_(user.id, null) : null;
    if (id !== null) {
      users[id] = {
        username: xTextOr_(user.username, null),
        name: xTextOr_(user.name, null),
      };
    }
  });
  return users;
}

/**
 * Normalizes one raw dm_events item into a DM message, or returns
 * null for items that cannot be a message: no id, no conversation
 * id, or an event_type other than MessageCreate (the request asks
 * for MessageCreate only, but the filter is re-applied here so a
 * stray event type can never enter the sheet). The returned
 * object also carries participant_ids for conversation grouping;
 * publicDmMessage_ strips it from API responses.
 */
export function normalizeDmEvent(raw, usersById, ownId) {
  if (!raw || raw.id == null || raw.dm_conversation_id == null) {
    return null;
  }
  const eventId = xTextOr_(raw.id, null);
  const conversationId = xTextOr_(raw.dm_conversation_id, null);
  if (eventId === null || conversationId === null) {
    return null;
  }
  if (raw.event_type && raw.event_type !== 'MessageCreate') {
    return null;
  }
  const senderId = xTextOr_(raw.sender_id, '');
  const sender = (usersById && usersById[senderId]) || {};
  return {
    event_id: eventId,
    conversation_id: conversationId,
    sender_id: senderId,
    sender_username: sender.username != null ? sender.username : null,
    sender_name: sender.name != null ? sender.name : null,
    text: xTextOr_(raw.text, ''),
    created_at: typeof raw.created_at === 'string' ? raw.created_at : '',
    is_mine: senderId !== '' && String(ownId) === senderId,
    participant_ids: Array.isArray(raw.participant_ids)
      ? raw.participant_ids.map((id) => xTextOr_(id, null)).filter((id) => id !== null)
      : [],
  };
}

function publicDmMessage_(message) {
  return {
    event_id: message.event_id,
    conversation_id: message.conversation_id,
    sender_id: message.sender_id,
    sender_username: message.sender_username != null ? message.sender_username : null,
    sender_name: message.sender_name != null ? message.sender_name : null,
    text: message.text,
    created_at: message.created_at,
    is_mine: !!message.is_mine,
  };
}

/**
 * Upserts DM events into the "dm" sheet, keyed by event_id.
 * Existing rows keep first_seen_at; the descriptive fields and
 * last_seen_at are refreshed, so re-collecting never duplicates a
 * row. Storage failures are swallowed like logToSheet failures.
 */
export function upsertDmEvents(events) {
  const nowIso = new Date().toISOString();
  let sheet = null;
  let existingById = new Map();
  try {
    sheet = getDmSheet();
    existingById = indexRowsByFirstCell_(sheet.getDataRange().getValues());
  } catch (e) {
    sheet = null;
  }
  if (!sheet) {
    return;
  }
  (Array.isArray(events) ? events : []).forEach((event) => {
    try {
      const existing = existingById.get(event.event_id);
      if (existing) {
        setCells_(sheet, existing.rowNumber, [
          [2, event.conversation_id],
          [3, event.sender_id],
          [4, event.sender_username == null ? '' : event.sender_username],
          [5, event.sender_name == null ? '' : event.sender_name],
          [6, event.text],
          [7, event.created_at],
          [8, event.is_mine],
          [DM_COL_LAST_SEEN_AT, nowIso],
        ]);
      } else {
        sheet.appendRow([
          event.event_id,
          event.conversation_id,
          event.sender_id,
          event.sender_username == null ? '' : event.sender_username,
          event.sender_name == null ? '' : event.sender_name,
          event.text,
          event.created_at,
          event.is_mine,
          nowIso,
          nowIso,
        ]);
      }
    } catch (e) {
      // one bad row must not lose the rest of the batch
    }
  });
}

// One dm_state marker cell as a string, or null when empty.
function dmStateCellOrNull_(value) {
  return value != null && value !== '' ? String(value) : null;
}

/**
 * Reads the whole "dm_state" tab into a Map keyed by
 * conversation_id. Missing/unreadable state reads as empty, which
 * only makes conversations look unread — never the reverse.
 */
export function readDmState() {
  const byConversation = new Map();
  try {
    const sheet = getDmStateSheet();
    const values = sheet.getDataRange().getValues();
    values.forEach((row, index) => {
      if (index > 0 && row[0] != null && row[0] !== '') {
        byConversation.set(String(row[0]), {
          last_read_event_id: dmStateCellOrNull_(row[DM_STATE_COL_LAST_READ - 1]),
          last_replied_event_id: dmStateCellOrNull_(row[DM_STATE_COL_LAST_REPLIED - 1]),
        });
      }
    });
  } catch (e) {
    // treated as no state at all
  }
  return byConversation;
}

/**
 * Advances the dm_state markers of one conversation. A marker is
 * only ever moved forward (numeric event-id comparison), never
 * backwards, and a missing conversation row is created. Returns
 * the resulting markers, or null when storage failed (bookkeeping
 * failures are swallowed, like the inbox's).
 */
export function updateDmState(conversationId, updates) {
  try {
    const sheet = getDmStateSheet();
    const values = sheet.getDataRange().getValues();
    const nowIso = new Date().toISOString();
    const convId = String(conversationId);
    let rowNumber = -1;
    let current = { last_read_event_id: null, last_replied_event_id: null };
    for (let index = 1; index < values.length; index += 1) {
      if (String(values[index][0]) === convId) {
        rowNumber = index + 1;
        current = {
          last_read_event_id: dmStateCellOrNull_(values[index][DM_STATE_COL_LAST_READ - 1]),
          last_replied_event_id: dmStateCellOrNull_(
            values[index][DM_STATE_COL_LAST_REPLIED - 1]
          ),
        };
        break;
      }
    }
    const advance = (cur, next) =>
      next != null && next !== '' && (!cur || compareDmEventIds(next, cur) > 0)
        ? String(next)
        : cur;
    const nextState = {
      last_read_event_id:
        updates && updates.last_read_event_id !== undefined
          ? advance(current.last_read_event_id, updates.last_read_event_id)
          : current.last_read_event_id,
      last_replied_event_id:
        updates && updates.last_replied_event_id !== undefined
          ? advance(current.last_replied_event_id, updates.last_replied_event_id)
          : current.last_replied_event_id,
    };
    if (rowNumber === -1) {
      sheet.appendRow([
        convId,
        nextState.last_read_event_id || '',
        nextState.last_replied_event_id || '',
        nowIso,
      ]);
    } else {
      setCells_(sheet, rowNumber, [
        [DM_STATE_COL_LAST_READ, nextState.last_read_event_id || ''],
        [DM_STATE_COL_LAST_REPLIED, nextState.last_replied_event_id || ''],
        [DM_STATE_COL_UPDATED_AT, nowIso],
      ]);
    }
    return nextState;
  } catch (e) {
    return null;
  }
}

/**
 * Groups normalized DM events into the API's Conversation shape:
 * conversations ordered by their latest event (newest first),
 * messages chronological (oldest first) and capped at the newest
 * DM_MESSAGES_PER_CONVERSATION. unread / needs_reply derive from
 * the dm_state markers: both need the latest event to be someone
 * else's and newer than the respective marker (or no marker).
 */
export function buildDmConversations(events, stateByConversation, usersById, ownId) {
  const groups = new Map();
  (Array.isArray(events) ? events : []).forEach((event) => {
    if (!event || typeof event !== 'object') {
      return;
    }
    if (!groups.has(event.conversation_id)) {
      groups.set(event.conversation_id, []);
    }
    groups.get(event.conversation_id).push(event);
  });
  const conversations = [];
  groups.forEach((list, conversationId) => {
    const sorted = [...list].sort(compareDmMessages_);
    const messages = sorted.slice(-DM_MESSAGES_PER_CONVERSATION).map(publicDmMessage_);
    const latestEvent = messages[messages.length - 1];
    // Participants: everyone the events name, minus the owner,
    // in first-appearance order. When participant_ids are absent,
    // fall back to the distinct other senders.
    const seen = new Set();
    const participants = [];
    const addParticipant = (id, fallback) => {
      const pid = String(id);
      if (pid === String(ownId) || seen.has(pid)) {
        return;
      }
      seen.add(pid);
      const user = (usersById && usersById[pid]) || fallback || {};
      participants.push({
        id: pid,
        name: user.name != null ? user.name : null,
        username: user.username != null ? user.username : null,
      });
    };
    sorted.forEach((event) => {
      (event.participant_ids || []).forEach((pid) => addParticipant(pid, null));
    });
    if (participants.length === 0) {
      sorted.forEach((event) => {
        if (!event.is_mine && event.sender_id) {
          addParticipant(event.sender_id, {
            name: event.sender_name,
            username: event.sender_username,
          });
        }
      });
    }
    const state = (stateByConversation && stateByConversation.get(conversationId)) || {};
    const unread =
      !latestEvent.is_mine &&
      (!state.last_read_event_id ||
        compareDmEventIds(latestEvent.event_id, state.last_read_event_id) > 0);
    const needsReply =
      !latestEvent.is_mine &&
      (!state.last_replied_event_id ||
        compareDmEventIds(latestEvent.event_id, state.last_replied_event_id) > 0);
    conversations.push({
      conversation_id: conversationId,
      participants,
      latest_event: latestEvent,
      messages,
      unread,
      needs_reply: needsReply,
    });
  });
  conversations.sort((a, b) => compareDmMessages_(b.latest_event, a.latest_event));
  return conversations;
}

/**
 * Backs the "list_dms" action. Returns
 * { ok: true, conversations: [...] }. A dm_events failure throws
 * (the action then reports ok:false via doPost), like a mentions
 * failure in list_comments. Under DRY_RUN the X API is never
 * called and no sheet is touched.
 */
export function listDms() {
  if (isDryRun_()) {
    return { ok: true, dry_run: true, conversations: [] };
  }
  const credentials = getCredentials();
  const meData = fetchOwnProfile_(credentials);
  const ownId = String(meData.id);
  const usersById = {
    [ownId]: {
      username: meData.username != null ? String(meData.username) : null,
      name: meData.name != null ? String(meData.name) : null,
    },
  };
  const byId = new Map();
  let paginationToken = null;
  for (let page = 0; page < DM_EVENTS_MAX_PAGES; page += 1) {
    const query = {
      event_types: 'MessageCreate',
      max_results: String(DM_EVENTS_MAX_RESULTS),
      expansions: 'sender_id,participant_ids',
      'dm_event.fields':
        'id,text,event_type,dm_conversation_id,created_at,sender_id,participant_ids',
      'user.fields': 'name,username',
    };
    if (paginationToken) {
      query.pagination_token = paginationToken;
    }
    const res = signedGet('/dm_events', query, credentials);
    if (res.code < 200 || res.code >= 300 || !res.json) {
      throw new Error(`X API dm_events failed: ${summarizeXApiError(res.code, res.text)}`);
    }
    Object.assign(usersById, dmUsersById_(res.json));
    const items = Array.isArray(res.json.data) ? res.json.data : [];
    items.forEach((raw) => {
      const event = normalizeDmEvent(raw, usersById, ownId);
      if (event && !byId.has(event.event_id)) {
        byId.set(event.event_id, event);
      }
    });
    paginationToken =
      res.json.meta && res.json.meta.next_token ? String(res.json.meta.next_token) : null;
    if (!paginationToken) {
      break;
    }
  }
  const events = [...byId.values()];
  upsertDmEvents(events);
  const conversations = buildDmConversations(events, readDmState(), usersById, ownId);
  return { ok: true, conversations };
}

/**
 * Backs the "mark_dm_read" action: advances the conversation's
 * last_read_event_id (never backwards) and stamps updated_at.
 * Under DRY_RUN nothing is written.
 */
export function markDmRead(conversationId, eventId) {
  if (!conversationId || idTextOrEmpty_(conversationId).trim() === '') {
    throw new Error('conversation_id is empty');
  }
  if (!eventId || idTextOrEmpty_(eventId).trim() === '') {
    throw new Error('event_id is empty');
  }
  const result = {
    ok: true,
    conversation_id: String(conversationId),
    event_id: String(eventId),
  };
  if (isDryRun_()) {
    result.dry_run = true;
    return result;
  }
  updateDmState(result.conversation_id, { last_read_event_id: result.event_id });
  return result;
}

/**
 * DM text validation: a non-empty string of at most
 * DM_REPLY_MAX_CODE_POINTS Unicode code points. Deliberately NOT
 * the weighted 280 rule — that limit belongs to tweets, and
 * spreading code points (not UTF-16 units) is what counts an
 * emoji as one character here. Throws on invalid text.
 */
export function validateDmText(text) {
  if (!text || typeof text !== 'string' || text.trim() === '') {
    throw new Error('text is empty');
  }
  const count = [...text].length;
  if (count > DM_REPLY_MAX_CODE_POINTS) {
    throw new Error(
      `text is too long: ${count} code points exceeds ${DM_REPLY_MAX_CODE_POINTS}`
    );
  }
  return text;
}

/**
 * Sends one DM into a conversation via
 * POST /2/dm_conversations/:id/messages. The JSON body is not
 * part of the OAuth signature, exactly like postTweet. Returns
 * { event_id } with the X response's dm_event_id (null when the
 * API did not return one). Under DRY_RUN nothing is sent.
 */
export function postDmMessage(conversationId, text) {
  validateDmText(text);
  if (!conversationId || idTextOrEmpty_(conversationId).trim() === '') {
    throw new Error('conversation_id is empty');
  }
  if (isDryRun_()) {
    return { event_id: null, dry_run: true };
  }
  const credentials = getCredentials();
  const url = `${API_BASE}/dm_conversations/${encodeURIComponent(String(conversationId))}/messages`;
  const authorization = buildAuthorizationHeader(
    { method: 'POST', baseUrl: url },
    credentials
  );
  const { code, json, text: body } = fetchJson(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: authorization },
    payload: JSON.stringify({ text }),
  });
  if (code < 200 || code >= 300) {
    throw new Error(`X API DM post failed (${code}): ${body}`);
  }
  return {
    event_id: json && json.data && json.data.dm_event_id != null
      ? String(json.data.dm_event_id)
      : null,
  };
}

/**
 * Backs the "reply_dm" action: sends the DM, then advances both
 * dm_state markers to the sent event and stores the sent event in
 * the "dm" tab as one of our own messages (both only when the API
 * returned a dm_event_id). The bookkeeping never fails a reply
 * that was already sent. Under DRY_RUN nothing is sent and no
 * sheet changes.
 */
export function replyDm(conversationId, text) {
  const posted = postDmMessage(conversationId, text);
  const convId = String(conversationId);
  if (posted.dry_run) {
    return { ok: true, conversation_id: convId, event_id: null, dry_run: true };
  }
  if (posted.event_id) {
    updateDmState(convId, {
      last_read_event_id: posted.event_id,
      last_replied_event_id: posted.event_id,
    });
    try {
      const credentials = getCredentials();
      const me = signedGet('/users/me', {}, credentials);
      const meData = me.json && me.json.data ? me.json.data : null;
      if (meData && meData.id != null) {
        upsertDmEvents([
          {
            event_id: posted.event_id,
            conversation_id: convId,
            sender_id: String(meData.id),
            sender_username: meData.username != null ? String(meData.username) : null,
            sender_name: meData.name != null ? String(meData.name) : null,
            text: String(text),
            created_at: new Date().toISOString(),
            is_mine: true,
            participant_ids: [],
          },
        ]);
      }
    } catch (e) {
      // the reply is sent; only the local copy is missing
    }
  }
  return { ok: true, conversation_id: convId, event_id: posted.event_id };
}

// --- Google ID token (JWT) local verification ---
// Google recommends verifying ID tokens locally with its published
// keys instead of calling tokeninfo on every sign-in (tokeninfo is
// a debugging aid). Doing so also keeps sign-in working while the
// account-wide UrlFetch quota is exhausted: the keys come from the
// GOOGLE_JWKS_JSON script property (about 1 KB), then from the
// embedded snapshot below, and UrlFetch is spent only when a token
// arrives with an unknown kid (key rotation), in which case the
// fresh JWKS is fetched once and saved back to the property. If
// that fetch fails, verification fails closed; there is no
// tokeninfo fallback.
export const GOOGLE_JWKS_URL = 'https://www.googleapis.com/oauth2/v3/certs';
const GOOGLE_ISSUERS_ = ['accounts.google.com', 'https://accounts.google.com'];
// Public keys only (fetched 2026-12-28 JST), so a fresh deploy can
// verify sign-ins before GOOGLE_JWKS_JSON is seeded and even while
// UrlFetch is exhausted. Rotation is handled by the fetch above.
const EMBEDDED_GOOGLE_JWKS_ = {
  keys: [
    {
      kid: '943a3a5d7d919625a454e489b75c29adab57acba',
      kty: 'RSA',
      alg: 'RS256',
      use: 'sig',
      e: 'AQAB',
      n: 'pIpnzA2ezyEERJSxiqpLBmMeIqATH-V6iuBtKIibXEyYovujrx8niqTeO6RIyXT6uDUUv0V2kJ8V_iWYFxzXY1BqK9IfcAmjg0XUDoyTVkoyLsF0gj299LH-zw5vCvy8jmamFIZKAbKcQ5hpHvSittM1vl-6vVL-i2GxyGbMA9aY6Hq15NylS1t7ELTYfQimlnvxcb7_DM0cuS5U1SfbCZMCpKhh0nrSlYds240oxpCJOV2rBahs_Ea5c7tezS1nwVC9W_E-bR9TF6BHkC_fv-E8DcWfkI_6geaJzBhINNxBfjx-w1-WUp2Jz3YYFWEfeQjxMqu-Fg6cGxwk7V16uQ',
    },
    {
      kid: '9e7b714e8bfb4ef03bac2570eb322bfb7d686ee9',
      kty: 'RSA',
      alg: 'RS256',
      use: 'sig',
      e: 'AQAB',
      n: '7O_xgke58DhpSDJRmIMm-u4fcgxyybcqhkKLHesjVvRuhcxYWFUDkb4elTCgEZGH35JXHK0BDZzA1IDuNdum6wnHFC9emCtE0j781ZPVdpK40qBB_tCk05iJrBaeL92Ep4AznwgCUI0ETQkZHnRcHDn2u-XDlABu1a9nfi3ZNL-JYZEBioielRWvIST64Q7EADp8VglvLQTTNcIYXYSoySBlI4YLipMwJYlw49Skac2IunodvJB6z8Z8VcZKvM87uC00CZMfi6ZuIN7Qjval66BIgamM4sJ6W6aUHDFfCiDOuEQtsXo5ItWg70fItLeTpss1_pJdxkM0nzfx6ccmQQ',
    },
  ],
};

function base64UrlDecode_(text) {
  if (typeof text !== 'string' || !/^[A-Za-z0-9_-]*$/.test(text)) return null;
  if (text.length % 4 === 1) return null;
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_';
  const bytes = [];
  let buffer = 0;
  let bits = 0;
  for (let i = 0; i < text.length; i++) {
    buffer = (buffer << 6) | alphabet.indexOf(text[i]);
    bits += 6;
    if (bits >= 8) {
      bits -= 8;
      bytes.push((buffer >> bits) & 0xff);
    }
  }
  return bytes;
}

function decodeJwtJson_(part) {
  const bytes = base64UrlDecode_(part);
  if (!bytes) return null;
  try {
    const escaped = bytes
      .map((byte) => '%' + ('0' + byte.toString(16)).slice(-2))
      .join('');
    const parsed = JSON.parse(decodeURIComponent(escaped));
    return parsed && typeof parsed === 'object' ? parsed : null;
  } catch (err) {
    return null;
  }
}

function parseJwks_(raw) {
  let parsed = raw;
  if (typeof raw === 'string') {
    try {
      parsed = JSON.parse(raw);
    } catch (err) {
      return [];
    }
  }
  const keys = parsed && Array.isArray(parsed.keys) ? parsed.keys : [];
  return keys.filter((key) => key
    && key.kty === 'RSA'
    && (key.use === undefined || key.use === 'sig')
    && (key.alg === undefined || key.alg === 'RS256')
    && typeof key.kid === 'string' && key.kid
    && typeof key.n === 'string' && key.n
    && typeof key.e === 'string' && key.e);
}

function findJwk_(keys, kid) {
  return keys.find((key) => key.kid === kid) || null;
}

function googleSigningKey_(kid) {
  const props = PropertiesService.getScriptProperties();
  const stored = findJwk_(parseJwks_(props.getProperty('GOOGLE_JWKS_JSON')), kid);
  if (stored) return stored;
  const embedded = findJwk_(parseJwks_(EMBEDDED_GOOGLE_JWKS_), kid);
  if (embedded) return embedded;
  // Unknown kid: the keys have rotated. Fetch the current JWKS
  // once (the only UrlFetch this verification ever spends) and
  // cache it in the script property for later sign-ins.
  try {
    const res = meteredFetch_(GOOGLE_JWKS_URL, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;
    const text = res.getContentText();
    const keys = parseJwks_(text);
    if (!keys.length) return null;
    props.setProperty('GOOGLE_JWKS_JSON', text);
    return findJwk_(keys, kid);
  } catch (err) {
    return null;
  }
}

function bytesToBigInt_(bytes) {
  let value = BigInt(0);
  for (const byte of bytes) value = value * BigInt(256) + BigInt(byte);
  return value;
}

function bigIntToBytes_(value, length) {
  const bytes = new Array(length).fill(0);
  let rest = value;
  for (let i = length - 1; i >= 0 && rest > BigInt(0); i--) {
    bytes[i] = Number(rest % BigInt(256));
    rest /= BigInt(256);
  }
  return rest === BigInt(0) ? bytes : null;
}

function modPow_(base, exponent, modulus) {
  let result = BigInt(1);
  let factor = base % modulus;
  let exp = exponent;
  while (exp > BigInt(0)) {
    if (exp % BigInt(2) === BigInt(1)) result = (result * factor) % modulus;
    exp /= BigInt(2);
    if (exp > BigInt(0)) factor = (factor * factor) % modulus;
  }
  return result;
}

// RS256 = RSASSA-PKCS1-v1_5 with SHA-256. The expected encoded
// message is built in full and compared byte for byte, so padding
// tricks have nowhere to hide.
const SHA256_DIGEST_INFO_PREFIX_ = [
  0x30, 0x31, 0x30, 0x0d, 0x06, 0x09, 0x60, 0x86, 0x48, 0x01,
  0x65, 0x03, 0x04, 0x02, 0x01, 0x05, 0x00, 0x04, 0x20,
];

function verifyRs256_(signingInput, signature, key) {
  const modulusBytes = base64UrlDecode_(key.n);
  const exponentBytes = base64UrlDecode_(key.e);
  if (!modulusBytes || !exponentBytes) return false;
  if (signature.length !== modulusBytes.length) return false;
  const modulus = bytesToBigInt_(modulusBytes);
  const exponent = bytesToBigInt_(exponentBytes);
  const signatureValue = bytesToBigInt_(signature);
  if (modulus <= BigInt(0) || exponent <= BigInt(0) || signatureValue >= modulus) {
    return false;
  }
  const encoded = bigIntToBytes_(
    modPow_(signatureValue, exponent, modulus),
    modulusBytes.length,
  );
  if (!encoded) return false;
  // The signing input is ASCII, so the default UTF-8 digest applies.
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    signingInput
  ).map((byte) => byte & 0xff);
  const tail = SHA256_DIGEST_INFO_PREFIX_.concat(digest);
  const paddingLength = modulusBytes.length - tail.length - 3;
  if (paddingLength < 8) return false;
  const expected = [0x00, 0x01]
    .concat(new Array(paddingLength).fill(0xff))
    .concat([0x00], tail);
  let diff = 0;
  for (let i = 0; i < expected.length; i++) diff |= encoded[i] ^ expected[i];
  return diff === 0;
}

/**
 * Verifies a Google ID token locally (RS256 against Google's
 * published keys; tokeninfo is never called). Returns the token
 * claims when the signature, issuer, audience (the required
 * GOOGLE_CLIENT_ID script property), expiry window, and verified
 * email all check out and the email is in ALLOWED_EMAIL (a
 * comma-separated script property; unset means no email matches,
 * fail-closed). Otherwise null.
 */
export function verifyIdToken(idToken) {
  if (typeof idToken !== 'string' || !idToken) return null;
  const parts = idToken.split('.');
  if (parts.length !== 3) return null;
  const header = decodeJwtJson_(parts[0]);
  const payload = decodeJwtJson_(parts[1]);
  const signature = base64UrlDecode_(parts[2]);
  if (!header || !payload || !signature || !signature.length) return null;
  if (header.alg !== 'RS256' || typeof header.kid !== 'string' || !header.kid) {
    return null;
  }
  if (!GOOGLE_ISSUERS_.includes(payload.iss)) return null;
  const clientId = PropertiesService.getScriptProperties().getProperty('GOOGLE_CLIENT_ID');
  if (!clientId || payload.aud !== clientId) return null;
  const nowSeconds = Math.floor(Date.now() / 1000);
  if (typeof payload.exp !== 'number' || payload.exp <= nowSeconds - 60) return null;
  if (payload.nbf !== undefined
    && (typeof payload.nbf !== 'number' || payload.nbf > nowSeconds + 60)) return null;
  if (payload.iat !== undefined
    && (typeof payload.iat !== 'number' || payload.iat > nowSeconds + 300)) return null;
  if (payload.email_verified !== true && payload.email_verified !== 'true') return null;
  const allowedEmails = String(
    PropertiesService.getScriptProperties().getProperty('ALLOWED_EMAIL') || ''
  )
    .split(',')
    .map((v) => v.trim().toLowerCase())
    .filter((v) => v.length > 0);
  if (!allowedEmails.includes(String(payload.email || '').toLowerCase())) return null;
  const key = googleSigningKey_(header.kid);
  if (!key) return null;
  if (!verifyRs256_(parts[0] + '.' + parts[1], signature, key)) return null;
  return payload;
}
function jsonOutput(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}

// The repeated unauthorized exit of doPost: log, then respond.
function unauthorizedResponse_() {
  logToSheet('doPost', { ok: false, error: 'unauthorized' });
  return jsonOutput({ ok: false, error: 'unauthorized' });
}

// Attaches the share-session expiry marker to an action result
// when the call came through a share link.
function withShare_(result, shareSession) {
  if (shareSession) {
    result._share = { expires_at: shareSession.expires_at };
  }
  return result;
}

/**
 * Health check. The one exception is
 * GET ?action=urlfetch_stats&token=<URLFETCH_STATS_TOKEN>, which
 * serves the UrlFetch counts behind the dedicated stats-only
 * token (see validateUrlFetchStatsToken); every other GET keeps
 * answering the plain health check.
 */
export function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (params.action === 'urlfetch_stats') {
      if (!validateUrlFetchStatsToken(params.token)) {
        return jsonOutput({ ok: false, error: 'unauthorized' });
      }
      return jsonOutput({ ok: true, counts: urlFetchStats_() });
    }
    return jsonOutput({ ok: true, service: 'tweet-gas', time: new Date().toISOString() });
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

/**
 * POST JSON API. Bodies:
 * - { idToken, text }                       -> posts and verifies.
 * - { share_token, text }                   -> same, via a share link.
 * - { session_token, ... }                  -> same, via the 30-day
 *   owner session exchanged at sign-in (see "Owner sessions").
 * - { idToken, action: "exchange_session" } -> issues an owner session.
 * - { session_token, action: "revoke_session" } -> revokes it (logout).
 * - { idToken|session_token, action: "issue_share" } -> issues a share link.
 * - { idToken|session_token, action: "revoke_share" } -> revokes links.
 * - { share_token, action: "validate_share" } -> checks a link and
 *   returns its expiry as { ok, _share: { expires_at } }.
 * - { sync_token, action: "sns_snapshot" }  -> the X numbers for
 *   social-gas (machine-to-machine; see the sync token section).
 * - { token, action: "urlfetch_stats" }     -> the UrlFetch counts
 *   behind the dedicated URLFETCH_STATS_TOKEN (also readable by
 *   owner ID token / owner session, and by GET with the stats
 *   token only).
 * - { idToken|share_token, action: "list_comments" } -> comments on
 *   the owner's posts, collected into the "inbox" sheet.
 * - { idToken|share_token, action: "reply_comment", comment_id,
 *   text, as_quote? } -> posts a reply to that comment and marks
 *   it replied; with as_quote: true it quotes the comment instead.
 * - { idToken|share_token, action: "list_dms" } -> DM events
 *   collected into the "dm" sheet, grouped into conversations.
 * - { idToken|share_token, action: "mark_dm_read", conversation_id,
 *   event_id } -> advances the conversation's read marker.
 * - { idToken|share_token, action: "reply_dm", conversation_id,
 *   text } -> sends a DM into that conversation.
 * Returns { ok, id, url, postedText, verifiedText } (post) or
 * { ok: false, error }.
 */
export function doPost(e) {
  try {
    return doPostInner_(e);
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

function doPostInner_(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    // UrlFetch counts: the dedicated URLFETCH_STATS_TOKEN, a
    // verified owner ID token, or a live owner session. Share
    // links and the sync token do not unlock them, and the stats
    // token is checked only here, so it opens nothing else.
    if (body.action === 'urlfetch_stats') {
      if (validateUrlFetchStatsToken(body.token)
        || verifyIdToken(body.idToken)
        || validateOwnerToken(body.session_token)) {
        return jsonOutput({ ok: true, counts: urlFetchStats_() });
      }
      return unauthorizedResponse_();
    }
    // Machine-to-machine sync (social-gas): the sync token is
    // checked before every other credential, and it unlocks the
    // read-only sns_snapshot action only — the same scoping
    // alarm-gas applies to its sync token.
    if (body.sync_token) {
      if (!validateSyncToken(body.sync_token)) {
        logToSheet('doPost', { ok: false, error: 'sync token invalid' });
        return jsonOutput({ ok: false, status: 401, error: 'sync token invalid' });
      }
      if (!SYNC_ACTIONS.includes(body.action)) {
        logToSheet('doPost', { ok: false, error: 'sync token may only read the SNS snapshot' });
        return jsonOutput({
          ok: false,
          status: 403,
          error: 'sync token may only read the SNS snapshot',
        });
      }
      const snapshot = buildSnsSnapshot();
      logToSheet('sns_snapshot', {
        ok: true,
        followers: snapshot.x.followers,
        posts: Array.isArray(snapshot.x.recent_posts) ? snapshot.x.recent_posts.length : null,
        x_error: snapshot.x_error,
        posts_error: snapshot.posts_error,
        credit_balance_usd: snapshot.x_usage ? snapshot.x_usage.credit_balance_usd : null,
        usage_error: snapshot.usage_error,
      });
      return jsonOutput({ ...snapshot, _sync: true });
    }
    if (body.action === 'exchange_session') {
      const identity = verifyIdToken(body.idToken);
      if (!identity) {
        return unauthorizedResponse_();
      }
      const result = issueOwnerSession();
      logToSheet('exchange_session', { ok: true, email: identity.email });
      return jsonOutput({ ok: true, ...result });
    }
    if (body.action === 'revoke_session') {
      revokeOwnerSession(body.session_token);
      return jsonOutput({ ok: true, revoked: true });
    }
    if (body.action === 'issue_share' || body.action === 'revoke_share') {
      const identity = verifyIdToken(body.idToken);
      const sessionAuth = !identity && Boolean(validateOwnerToken(body.session_token));
      if (!identity && !sessionAuth) {
        return unauthorizedResponse_();
      }
      const result =
        body.action === 'issue_share' ? issueShareSession() : revokeShareSession();
      logToSheet(body.action, { ok: true, email: identity ? identity.email : 'owner-session' });
      return jsonOutput({ ok: true, ...result });
    }
    let identity = null;
    let shareSession = null;
    let ownerSession = null;
    if (body.session_token) {
      ownerSession = validateOwnerToken(body.session_token);
      if (!ownerSession) {
        return unauthorizedResponse_();
      }
    } else if (body.share_token) {
      shareSession = validateShareToken(body.share_token);
      if (!shareSession) {
        return unauthorizedResponse_();
      }
    } else {
      identity = verifyIdToken(body.idToken);
      if (!identity) {
        return unauthorizedResponse_();
      }
    }
    const actor = identity ? identity.email : ownerSession ? '(owner session)' : '(share link)';
    if (body.action === 'validate_share') {
      // Reached only with a valid share session (see above); an ID
      // token alone cannot validate a share link.
      if (!shareSession) {
        return unauthorizedResponse_();
      }
      return jsonOutput({
        ok: true,
        _share: { expires_at: shareSession.expires_at },
      });
    }
    if (
      body.action === 'list_comments' ||
      body.action === 'reply_comment' ||
      body.action === 'list_dms' ||
      body.action === 'mark_dm_read' ||
      body.action === 'reply_dm'
    ) {
      // Comment and DM inboxes: reached only through the user auth
      // path above (Google ID token or share session) — the sync
      // token was already rejected for anything but sns_snapshot.
      if (body.action === 'list_dms') {
        const inbox = listDms();
        const result = withShare_({ ...inbox }, shareSession);
        logToSheet('list_dms', {
          email: actor,
          ok: true,
          count: inbox.conversations.length,
          dry_run: !!inbox.dry_run,
        });
        return jsonOutput(result);
      }
      if (body.action === 'mark_dm_read') {
        const marked = markDmRead(body.conversation_id, body.event_id);
        const result = withShare_({ ...marked }, shareSession);
        logToSheet('mark_dm_read', { email: actor, ...marked });
        return jsonOutput(result);
      }
      if (body.action === 'reply_dm') {
        const replied = replyDm(body.conversation_id, body.text);
        const result = withShare_({ ...replied }, shareSession);
        // Metadata only: the reply text itself is not copied into
        // the action log (the sent event lives in the "dm" tab).
        logToSheet('reply_dm', { email: actor, ...replied });
        return jsonOutput(result);
      }
      if (body.action === 'list_comments') {
        const inbox = listComments();
        const result = withShare_({ ...inbox }, shareSession);
        logToSheet('list_comments', {
          email: actor,
          ok: true,
          count: inbox.comments.length,
          note: inbox.note || null,
          dry_run: !!inbox.dry_run,
        });
        return jsonOutput(result);
      }
      const replied = replyToComment(body.comment_id, body.text, {
        asQuote: body.as_quote === true,
      });
      const result = withShare_({ ...replied }, shareSession);
      logToSheet('reply_comment', { email: actor, ...result });
      return jsonOutput(result);
    }
    const posted = postTweet(body.text, body.media);
    const verified = posted.dry_run ? { id: posted.id, text: posted.text } : getTweet(posted.id);
    const result = {
      ok: true,
      id: posted.id,
      url: posted.url,
      postedText: posted.text,
      verifiedText: verified ? verified.text : null,
    };
    if (posted.dry_run) {
      result.dry_run = true;
    }
    withShare_(result, shareSession);
    logToSheet('doPost', {
      email: actor,
      ...result,
    });
    return jsonOutput(result);
  } catch (err) {
    const message = String(err && err.message ? err.message : err);
    logToSheet('doPost', { ok: false, error: message });
    return jsonOutput({ ok: false, error: message });
  }
}

/**
 * Manual smoke test from the Apps Script editor: posts a marked test tweet.
 */
export function postTestTweet() {
  try {
    return postTestTweetInner_();
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

function postTestTweetInner_() {
  const stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
  const result = postTweet(`テスト投稿です（tweet-gas 動作確認 ${stamp}）`);
  Logger.log(JSON.stringify(result));
  return result;
}

// --- DM access probe (phase 2 prerequisite) ---
// Editor-only check: can the current X credentials read the DM
// endpoints at all? The answer decides whether a DM inbox
// (phase 2) can reuse the existing OAuth 1.0a keys, or whether the
// app permission has to include Direct Messages and the access
// token be re-issued. This is deliberately NOT a doPost action, so
// no new web-reachable surface is added. No DM content is ever
// read out, logged or returned: only the HTTP status and, on
// failure, the error title/detail the API itself returns.

export const DM_EVENTS_URL = 'https://api.x.com/2/dm_events';

/**
 * Reduces one dm_events response to { status, ok } plus, on
 * success, only how many events came back (the events themselves
 * are discarded unread) and, on failure, only the error
 * title/detail.
 */
export function summarizeDmProbeResponse(code, text) {
  const result = { status: code, ok: code >= 200 && code < 300 };
  let parsed = null;
  try {
    parsed = JSON.parse(text);
  } catch (e) {
    parsed = null;
  }
  if (!parsed) {
    return result;
  }
  if (result.ok) {
    if (Array.isArray(parsed.data)) {
      result.count = parsed.data.length;
    }
    return result;
  }
  const title = parsed.title ? xTextOr_(parsed.title, '') : '';
  if (title) {
    result.title = title.slice(0, 200);
  }
  const detail = parsed.detail ? xTextOr_(parsed.detail, '') : '';
  if (detail) {
    result.detail = detail.slice(0, 200);
  }
  if (
    !result.title &&
    !result.detail &&
    Array.isArray(parsed.errors) &&
    parsed.errors.length
  ) {
    const first = parsed.errors[0] || {};
    const message = first.message ? xTextOr_(first.message, '') : '';
    if (message) {
      result.detail = message.slice(0, 200);
    }
  }
  return result;
}

/**
 * Manual probe from the Apps Script editor: one signed GET of
 * GET /2/dm_events?max_results=1 with the existing credentials.
 * Under DRY_RUN the X API is never called. The fetch bypasses
 * fetchJson() on purpose: that helper logs the full response body
 * to the log sheet, and a DM response body must never be stored
 * anywhere. Only the status summary reaches the Logger, the
 * return value and the log sheet.
 */
export function probeDmAccess() {
  try {
    return probeDmAccessInner_();
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

function probeDmAccessInner_() {
  if (isDryRun_()) {
    const result = { dry_run: true };
    Logger.log(JSON.stringify(result));
    return result;
  }
  const credentials = getCredentials();
  const query = { max_results: 1 };
  const authorization = buildAuthorizationHeader(
    { method: 'GET', baseUrl: DM_EVENTS_URL, query },
    credentials
  );
  const response = meteredFetch_(`${DM_EVENTS_URL}?max_results=1`, {
    method: 'get',
    headers: { Authorization: authorization },
    muteHttpExceptions: true,
  });
  const result = summarizeDmProbeResponse(
    response.getResponseCode(),
    response.getContentText()
  );
  logToSheet('probe_dm_access', { status: result.status, ok: result.ok });
  Logger.log(JSON.stringify(result));
  return result;
}

// --- UrlFetch usage meter ---
// Counts UrlFetchApp.fetch/fetchAll per Pacific-time day in script
// properties (urlfetch_count_YYYY-MM-DD, 14 days kept). Counts are
// accumulated in execution memory (pending) and flushed to script
// properties only when pending reaches 50, when a fetch happens at
// least 10 seconds after the first pending count and pending is at
// least 20, before the stats are read (regardless of the pending
// count), or at the exit of a main entry point when pending is at
// least 20 (flushUrlFetchCountAtExit_ in a finally block).
// Best-effort, deliberately under-counting: an execution that ends
// with fewer than 20 pending fetches drops them instead of writing
// script properties, so a single-fetch execution never pays a
// property read/write for metering, and a flush that cannot take
// the script lock promptly drops its count too. The totals are
// therefore a lower bound, most visibly for apps made of many small
// executions; they exist to find the heavy UrlFetch consumers, not
// as exact accounting. One flush is one getProperty + one
// setProperty for the day key (plus pruning of day keys older than
// 14 days), taken under LockService.getScriptLock() so concurrent
// executions cannot overwrite each other's increment. Metering
// failures are swallowed and never block the real request. Reading
// the counts (action=urlfetch_stats) is wired inside each app's
// owner authentication, or behind the dedicated
// URLFETCH_STATS_TOKEN where the app has one; there is no
// unauthenticated stats response here.
var urlFetchPending_ = 0;
var urlFetchPendingSince_ = 0;
var urlFetchPendingDate_ = '';
export function urlFetchPacificDate_(date) {
  date = date || new Date();
  try {
    if (typeof Utilities !== 'undefined' && Utilities && Utilities.formatDate) {
      return Utilities.formatDate(date, 'America/Los_Angeles', 'yyyy-MM-dd');
    }
  } catch (e) { /* fall through */ }
  var parts = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Los_Angeles', year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(date);
  var part = function (t) { return parts.find(function (p) { return p.type === t; }).value; };
  return part('year') + '-' + part('month') + '-' + part('day');
}
export function flushUrlFetchCount_() {
  var lock = null;
  try {
    if (!urlFetchPending_) return;
    var n = urlFetchPending_;
    var date = urlFetchPendingDate_;
    urlFetchPending_ = 0;
    urlFetchPendingSince_ = 0;
    urlFetchPendingDate_ = '';
    if (typeof LockService !== 'undefined' && LockService) {
      lock = LockService.getScriptLock();
      // Short wait only: metering must not stall the real work, and
      // a count dropped here is part of the best-effort under-count
      // described above.
      if (!lock.tryLock(1000)) return;
    }
    try {
      var props = PropertiesService.getScriptProperties();
      var key = 'urlfetch_count_' + date;
      var current = parseInt(props.getProperty(key), 10);
      props.setProperty(key, String((isFinite(current) && current > 0 ? current : 0) + n));
      if (props.getProperties && props.deleteProperty) {
        var cutoffDate = new Date(date + 'T00:00:00Z');
        cutoffDate.setUTCDate(cutoffDate.getUTCDate() - 13);
        var cutoff = cutoffDate.toISOString().slice(0, 10);
        Object.keys(props.getProperties()).forEach(function (k) {
          var m = k.match(/^urlfetch_count_(\d{4}-\d{2}-\d{2})$/);
          if (m && m[1] < cutoff) props.deleteProperty(k);
        });
      }
    } finally {
      if (lock) lock.releaseLock();
    }
  } catch (e) { /* metering only */ }
}
// Flush minimum is 1 (2026-12-28): with a minimum of 20, small
// executions dropped their counts, so recorded totals could not
// explain account-wide UrlFetch quota exhaustion (ai-gas #64).
export function flushUrlFetchCountAtExit_() {
  if (urlFetchPending_ < 1) {
    // Drop small executions: no property read/write at exit (see
    // the under-counting note above).
    urlFetchPending_ = 0;
    urlFetchPendingSince_ = 0;
    urlFetchPendingDate_ = '';
    return;
  }
  flushUrlFetchCount_();
}
export function recordUrlFetch_(count) {
  try {
    var n = Math.floor(Number(count == null ? 1 : count));
    if (!isFinite(n) || n <= 0) return;
    var now = Date.now();
    var today = urlFetchPacificDate_();
    if (urlFetchPending_ > 0 && urlFetchPendingDate_ !== today) {
      flushUrlFetchCount_();
    }
    if (urlFetchPending_ === 0) {
      urlFetchPendingSince_ = now;
      urlFetchPendingDate_ = today;
    }
    urlFetchPending_ += n;
    if (urlFetchPending_ >= 50 ||
        (urlFetchPending_ >= 1 && now - urlFetchPendingSince_ >= 10000)) {
      flushUrlFetchCount_();
    }
  } catch (e) { /* metering only */ }
}
export function meteredFetch_() {
  recordUrlFetch_(1);
  return UrlFetchApp.fetch.apply(UrlFetchApp, arguments);
}
export function meteredFetchAll_(requests) {
  recordUrlFetch_(requests && requests.length ? requests.length : 0);
  return UrlFetchApp.fetchAll(requests);
}
export function urlFetchStats_() {
  flushUrlFetchCount_();
  var counts = {};
  try {
    var all = PropertiesService.getScriptProperties().getProperties();
    Object.keys(all).forEach(function (k) {
      var m = k.match(/^urlfetch_count_(\d{4}-\d{2}-\d{2})$/);
      if (m) counts[m[1]] = parseInt(all[k], 10) || 0;
    });
  } catch (e) { /* empty */ }
  return counts;
}
