import { describe, it, expect, vi, beforeEach } from 'vitest';
import crypto from 'node:crypto';
import * as Code from '../src/Code.js';
import { GOOD_ID_TOKEN, TEST_CLIENT_ID, TEST_JWKS, makeIdToken } from './helpers/idToken.js';

// --- GAS service mocks -------------------------------------------------

const mockGetProperty = vi.fn();
const mockFetch = vi.fn();

let uuidCounter = 0;
global.Utilities = {
  MacAlgorithm: { HMAC_SHA_1: 'HMAC_SHA_1' },
  DigestAlgorithm: { SHA_256: 'SHA_256' },
  computeHmacSignature: (algorithm, value, key) => {
    if (algorithm !== 'HMAC_SHA_1') throw new Error('unexpected algorithm: ' + algorithm);
    return crypto.createHmac('sha1', key).update(value, 'utf8').digest();
  },
  computeDigest: (algorithm, value) => {
    if (algorithm !== 'SHA_256') throw new Error('unexpected algorithm: ' + algorithm);
    return [...crypto.createHash('sha256').update(String(value), 'utf8').digest()];
  },
  base64Encode: (bytes) => Buffer.from(bytes).toString('base64'),
  getUuid: () =>
    `00000000-0000-4000-8000-${String(uuidCounter++).padStart(12, '0')}`,
  formatDate: () => '2026-11-01 05:00:00',
};
global.PropertiesService = {
  getScriptProperties: () => ({ getProperty: mockGetProperty }),
};
global.UrlFetchApp = { fetch: mockFetch };

const appendedRows = [];
let sheetExists = true;
const mockSheet = { appendRow: (row) => appendedRows.push(row) };

const SHARE_HEADERS = [
  'token_hash',
  'issued_at',
  'expires_at',
  'revoked_at',
  'access_count',
  'last_accessed_at',
];
let shareValues = [];
let shareSheetExists = true;
const mockShareSheet = {
  appendRow: (row) => shareValues.push([...row]),
  getDataRange: () => ({ getValues: () => shareValues }),
  getRange: (row, col) => ({
    setValue: (value) => {
      shareValues[row - 1][col - 1] = value;
    },
  }),
};

let ownerValues = [];
let ownerSheetExists = true;
const mockOwnerSheet = {
  appendRow: (row) => ownerValues.push([...row]),
  getDataRange: () => ({ getValues: () => ownerValues }),
  getRange: (row, col) => ({
    setValue: (value) => {
      ownerValues[row - 1][col - 1] = value;
    },
  }),
};

function installSpreadsheetApp() {
  global.SpreadsheetApp = {
    getActiveSpreadsheet: () => ({
      getSheetByName: (name) => {
        if (name === 'share_sessions') {
          return shareSheetExists ? mockShareSheet : null;
        }
        if (name === 'owner_sessions') {
          return ownerSheetExists ? mockOwnerSheet : null;
        }
        return sheetExists ? mockSheet : null;
      },
      insertSheet: (name) => {
        if (name === 'share_sessions') {
          shareSheetExists = true;
          return mockShareSheet;
        }
        if (name === 'owner_sessions') {
          ownerSheetExists = true;
          return mockOwnerSheet;
        }
        sheetExists = true;
        return mockSheet;
      },
    }),
  };
}
installSpreadsheetApp();
global.ContentService = {
  MimeType: { JSON: 'JSON' },
  createTextOutput: (text) => ({
    text,
    setMimeType() {
      return this;
    },
  }),
};
global.Logger = { log: vi.fn() };

const KEYS = {
  ALLOWED_EMAIL: 'owner@example.com',
  GOOGLE_CLIENT_ID: TEST_CLIENT_ID,
  GOOGLE_JWKS_JSON: TEST_JWKS,
  X_CONSUMER_KEY: 'ck',
  X_CONSUMER_SECRET: 'cs',
  X_ACCESS_TOKEN: 'at',
  X_ACCESS_TOKEN_SECRET: 'ats',
};

function fetchResponse(code, obj) {
  return {
    getResponseCode: () => code,
    getContentText: () => (typeof obj === 'string' ? obj : JSON.stringify(obj)),
  };
}

beforeEach(() => {
  vi.clearAllMocks();
  appendedRows.length = 0;
  sheetExists = true;
  shareValues = [[...SHARE_HEADERS]];
  shareSheetExists = true;
  ownerValues = [[...SHARE_HEADERS]];
  ownerSheetExists = true;
  uuidCounter = 0;
  installSpreadsheetApp();
  mockGetProperty.mockImplementation((name) => KEYS[name] ?? null);
});

// --- Tests ---------------------------------------------------------------

describe('percentEncode', () => {
  it('encodes per RFC 3986', () => {
    expect(Code.percentEncode('Ladies + Gentlemen!')).toBe('Ladies%20%2B%20Gentlemen%21');
    expect(Code.percentEncode('abc-._~')).toBe('abc-._~');
  });
});

describe('buildAuthorizationHeader', () => {
  it('matches the RFC 5849 signature test vector', () => {
    const header = Code.buildAuthorizationHeader(
      {
        method: 'GET',
        baseUrl: 'http://photos.example.net/photos',
        query: { file: 'vacation.jpg', size: 'original' },
      },
      {
        consumerKey: 'dpf43f3p2l4k3l03',
        consumerSecret: 'kd94hf93k423kf44',
        accessToken: 'nnch734d00sl2jdk',
        accessTokenSecret: 'pfkkdhi9sl3r4s00',
      },
      { nonce: 'kllo9940pd9333jh', timestamp: '1191242096' }
    );
    expect(header).toContain('oauth_signature="tR3%2BTy81lMeYAr%2FFid0kMTYa%2FWM%3D"');
  });
});

describe('postTweet', () => {
  it('posts and returns id and url', () => {
    mockFetch.mockReturnValue(fetchResponse(201, { data: { id: '123', text: 'hello' } }));
    const result = Code.postTweet('hello');
    expect(result).toEqual({
      id: '123',
      text: 'hello',
      url: 'https://x.com/freddiefujiwara/status/123',
    });
    const [url, options] = mockFetch.mock.calls[0];
    expect(url).toBe('https://api.twitter.com/2/tweets');
    expect(options.headers.Authorization).toMatch(/^OAuth /);
    expect(JSON.parse(options.payload)).toEqual({ text: 'hello' });
  });

  it('throws on API error', () => {
    mockFetch.mockReturnValue(fetchResponse(403, { detail: 'forbidden' }));
    expect(() => Code.postTweet('hello')).toThrow(/403/);
  });

  it('throws on empty text', () => {
    expect(() => Code.postTweet('  ')).toThrow(/empty/);
  });

  it('throws when script properties are missing', () => {
    mockGetProperty.mockReturnValue(null);
    expect(() => Code.postTweet('hello')).toThrow(/Missing Script Properties/);
  });
});

describe('getTweet', () => {
  it('returns the tweet on success', () => {
    mockFetch.mockReturnValue(fetchResponse(200, { data: { id: '123', text: 'hello' } }));
    expect(Code.getTweet('123')).toEqual({ id: '123', text: 'hello' });
  });

  it('returns null on failure', () => {
    mockFetch.mockReturnValue(fetchResponse(404, {}));
    expect(Code.getTweet('999')).toBeNull();
  });
});

describe('verifyIdToken', () => {
  it('accepts the allowed verified email with no UrlFetch (known kid)', () => {
    mockFetch.mockImplementation(() => { throw new Error('UrlFetch must not be called'); });
    const payload = Code.verifyIdToken(GOOD_ID_TOKEN);
    expect(payload.email).toBe('owner@example.com');
    expect(mockFetch).not.toHaveBeenCalled();
  });

  it('rejects every email when the ALLOWED_EMAIL property is unset (fail-closed)', () => {
    mockGetProperty.mockImplementation((name) => (name === 'ALLOWED_EMAIL' ? null : KEYS[name] ?? null));
    expect(Code.verifyIdToken(GOOD_ID_TOKEN)).toBeNull();
  });

  it('accepts any email from a comma-separated ALLOWED_EMAIL list', () => {
    mockGetProperty.mockImplementation((name) =>
      name === 'ALLOWED_EMAIL' ? 'owner@example.com, second@example.com' : (KEYS[name] ?? null)
    );
    const payload = Code.verifyIdToken(makeIdToken({ email: 'second@example.com' }));
    expect(payload.email).toBe('second@example.com');
  });

  it('rejects other emails, unverified email, wrong issuer and wrong audience', () => {
    expect(Code.verifyIdToken(makeIdToken({ email: 'someone@example.com' }))).toBeNull();
    expect(Code.verifyIdToken(makeIdToken({ email_verified: false }))).toBeNull();
    expect(Code.verifyIdToken(makeIdToken({ iss: 'https://example.invalid' }))).toBeNull();
    expect(Code.verifyIdToken(makeIdToken({ aud: 'other' }))).toBeNull();
    mockGetProperty.mockImplementation((name) => (name === 'GOOGLE_CLIENT_ID' ? null : KEYS[name] ?? null));
    expect(Code.verifyIdToken(GOOD_ID_TOKEN)).toBeNull();
  });

  it('rejects expired, not-yet-valid, future-issued and non-RS256 tokens', () => {
    const now = Math.floor(Date.now() / 1000);
    expect(Code.verifyIdToken(makeIdToken({ exp: now - 3600 }))).toBeNull();
    expect(Code.verifyIdToken(makeIdToken({ nbf: now + 3600 }))).toBeNull();
    expect(Code.verifyIdToken(makeIdToken({ iat: now + 3600 }))).toBeNull();
    expect(Code.verifyIdToken(makeIdToken({}, { alg: 'HS256' }))).toBeNull();
    expect(Code.verifyIdToken(makeIdToken({}, { kid: '' }))).toBeNull();
  });

  it('rejects a tampered signature and malformed tokens', () => {
    const [head, body, signature] = GOOD_ID_TOKEN.split('.');
    const tampered = [head, body, (signature[0] === 'a' ? 'b' : 'a') + signature.slice(1)].join('.');
    expect(Code.verifyIdToken(tampered)).toBeNull();
    expect(Code.verifyIdToken('a.b.c')).toBeNull();
    expect(Code.verifyIdToken('!!!!.x.y')).toBeNull();
    expect(Code.verifyIdToken('bad')).toBeNull();
    expect(Code.verifyIdToken('')).toBeNull();
    expect(Code.verifyIdToken(null)).toBeNull();
  });

  it('fetches and caches the JWKS once for an unknown kid, then stays local', () => {
    const store = { ...KEYS, GOOGLE_JWKS_JSON: JSON.stringify({ keys: [] }) };
    mockGetProperty.mockImplementation((name) => store[name] ?? null);
    global.PropertiesService = {
      getScriptProperties: () => ({
        getProperty: mockGetProperty,
        setProperty: (name, value) => { store[name] = String(value); },
      }),
    };
    mockFetch.mockReturnValue(fetchResponse(200, TEST_JWKS));
    expect(Code.verifyIdToken(GOOD_ID_TOKEN).email).toBe('owner@example.com');
    expect(mockFetch).toHaveBeenCalledTimes(1);
    expect(mockFetch.mock.calls[0][0]).toBe('https://www.googleapis.com/oauth2/v3/certs');
    expect(store.GOOGLE_JWKS_JSON).toBe(TEST_JWKS);
    mockFetch.mockImplementation(() => { throw new Error('UrlFetch must not be called'); });
    expect(Code.verifyIdToken(GOOD_ID_TOKEN).email).toBe('owner@example.com');
  });

  it('fails closed for an unknown kid when the JWKS fetch fails', () => {
    mockGetProperty.mockImplementation((name) =>
      name === 'GOOGLE_JWKS_JSON' ? JSON.stringify({ keys: [] }) : (KEYS[name] ?? null));
    mockFetch.mockImplementation(() => { throw new Error('quota exhausted'); });
    expect(Code.verifyIdToken(GOOD_ID_TOKEN)).toBeNull();
    mockFetch.mockReturnValue(fetchResponse(503, {}));
    expect(Code.verifyIdToken(GOOD_ID_TOKEN)).toBeNull();
    mockGetProperty.mockImplementation((name) =>
      name === 'GOOGLE_JWKS_JSON' ? 'not json' : (KEYS[name] ?? null));
    mockFetch.mockReturnValue(fetchResponse(200, 'not json'));
    expect(Code.verifyIdToken(GOOD_ID_TOKEN)).toBeNull();
  });

  it('uses the embedded JWKS snapshot before fetching (known embedded kid)', () => {
    mockGetProperty.mockImplementation((name) =>
      name === 'GOOGLE_JWKS_JSON' ? null : (KEYS[name] ?? null));
    mockFetch.mockImplementation(() => { throw new Error('UrlFetch must not be called'); });
    // Signed by the test key, so verification fails, but the embedded
    // snapshot supplies the key without any UrlFetch.
    const token = makeIdToken({}, { kid: '943a3a5d7d919625a454e489b75c29adab57acba' });
    expect(Code.verifyIdToken(token)).toBeNull();
    expect(mockFetch).not.toHaveBeenCalled();
  });
});
describe('doPost', () => {
  const event = (obj) => ({ postData: { contents: JSON.stringify(obj) } });

  it('returns unauthorized for a bad token', () => {
    mockFetch.mockReturnValue(fetchResponse(400, {}));
    const out = Code.doPost(event({ idToken: 'bad', text: 'hi' }));
    expect(JSON.parse(out.text)).toEqual({ ok: false, error: 'unauthorized' });
  });

  it('posts and verifies for the allowed user', () => {
    mockFetch
      .mockReturnValueOnce(fetchResponse(201, { data: { id: '555', text: 'hi' } }))
      .mockReturnValueOnce(fetchResponse(200, { data: { id: '555', text: 'hi' } }));
    const out = Code.doPost(event({ idToken: GOOD_ID_TOKEN, text: 'hi' }));
    const body = JSON.parse(out.text);
    expect(body.ok).toBe(true);
    expect(body.id).toBe('555');
    expect(body.url).toBe('https://x.com/freddiefujiwara/status/555');
    expect(body.verifiedText).toBe('hi');
  });
});

describe('spreadsheet logging', () => {
  it('logs the full API response of a post to the log sheet', () => {
    mockFetch.mockReturnValue(fetchResponse(201, { data: { id: '123', text: 'hello' } }));
    Code.postTweet('hello');
    expect(appendedRows).toHaveLength(1);
    const [time, action, detail] = appendedRows[0];
    expect(action).toBe('fetch');
    const parsed = JSON.parse(detail);
    expect(parsed.method).toBe('POST');
    expect(parsed.url).toBe('https://api.twitter.com/2/tweets');
    expect(parsed.status).toBe(201);
    expect(parsed.response).toContain('"id":"123"');
    expect(typeof time).toBe('string');
  });

  it('does not log DM response bodies to the log sheet', () => {
    mockFetch.mockReturnValue(
      fetchResponse(200, { data: [{ id: '1', text: 'secret dm body' }] })
    );
    Code.signedGet('/dm_events', { max_results: '5' }, {
      apiKey: 'k',
      apiKeySecret: 's',
      accessToken: 't',
      accessTokenSecret: 'ts',
    });
    expect(appendedRows).toHaveLength(1);
    const [, action, detail] = appendedRows[0];
    expect(action).toBe('fetch');
    const parsed = JSON.parse(detail);
    expect(parsed.status).toBe(200);
    expect(parsed.response).toBe('(not logged: DM endpoint)');
    expect(detail).not.toContain('secret dm body');
  });

  it('strips the query string from logged URLs', () => {
    mockFetch.mockReturnValue(fetchResponse(200, { data: { id: '1', text: 'x' } }));
    Code.signedGet('/tweets/1', { secret: 'SECRET_TOKEN_VALUE' }, {
      consumerKey: 'ck',
      consumerSecret: 'cs',
      accessToken: 'at',
      accessTokenSecret: 'ats',
    });
    const detail = JSON.parse(appendedRows[0][2]);
    expect(detail.url).toBe('https://api.twitter.com/2/tweets/1');
    expect(appendedRows[0][2]).not.toContain('SECRET_TOKEN_VALUE');
  });

  it('creates the log sheet with a header when missing', () => {
    sheetExists = false;
    mockFetch.mockReturnValue(fetchResponse(201, { data: { id: '1', text: 'x' } }));
    Code.postTweet('x');
    expect(appendedRows[0]).toEqual(['time', 'action', 'detail']);
    expect(appendedRows).toHaveLength(2);
  });

  it('never breaks posting when logging fails', () => {
    global.SpreadsheetApp = {
      getActiveSpreadsheet: () => {
        throw new Error('no spreadsheet');
      },
    };
    mockFetch.mockReturnValue(fetchResponse(201, { data: { id: '7', text: 'ok' } }));
    expect(Code.postTweet('ok').id).toBe('7');
  });
});

describe('doGet', () => {
  it('returns a health payload', () => {
    const out = Code.doGet();
    const body = JSON.parse(out.text);
    expect(body.ok).toBe(true);
    expect(body.service).toBe('tweet-gas');
  });
});

describe('doPost share sessions', () => {
  const event = (obj) => ({ postData: { contents: JSON.stringify(obj) } });
  const post = (obj) => JSON.parse(Code.doPost(event(obj)).text);
  const shareHashOf = (token) =>
    crypto.createHash('sha256').update(String(token), 'utf8').digest('hex');

  // Auth is local (seeded JWKS), so fetches are X API only.
  function mockAllFetches() {
    mockFetch.mockImplementation((url, options) => {
      if (options && options.method === 'post') {
        return fetchResponse(201, { data: { id: '555', text: 'hi' } });
      }
      return fetchResponse(200, { data: { id: '555', text: 'hi' } });
    });
  }

  const issueToken = () => {
    mockAllFetches();
    const result = post({ idToken: GOOD_ID_TOKEN, action: 'issue_share' });
    expect(result.ok).toBe(true);
    return result.share_token;
  };

  it('requires an ID token to issue a share session', () => {
    mockFetch.mockReturnValue(fetchResponse(400, {}));
    expect(post({ idToken: 'bad', action: 'issue_share' })).toEqual({
      ok: false,
      error: 'unauthorized',
    });
  });

  it('requires an ID token to revoke share sessions', () => {
    mockFetch.mockReturnValue(fetchResponse(400, {}));
    expect(post({ idToken: 'bad', action: 'revoke_share' })).toEqual({
      ok: false,
      error: 'unauthorized',
    });
  });

  it('issues a 30-day share session and stores only its hash', () => {
    const before = Date.now();
    mockAllFetches();
    const result = post({ idToken: GOOD_ID_TOKEN, action: 'issue_share' });
    expect(result.ok).toBe(true);
    expect(result.ttl_seconds).toBe(30 * 24 * 60 * 60);
    expect(result.share_token).toMatch(/^[0-9a-f]{64}$/);
    expect(Date.parse(result.expires_at) - before).toBeGreaterThan(29 * 24 * 60 * 60 * 1000);
    expect(Date.parse(result.expires_at) - before).toBeLessThanOrEqual(
      30 * 24 * 60 * 60 * 1000 + 5000
    );
    expect(shareValues).toHaveLength(2);
    expect(shareValues[1][0]).toBe(shareHashOf(result.share_token));
    expect(shareValues[1][0]).not.toBe(result.share_token);
    expect(shareValues[1][4]).toBe(0);
  });

  it('creates the share sheet with headers when it does not exist yet', () => {
    shareValues = [];
    shareSheetExists = false;
    mockAllFetches();
    const result = post({ idToken: GOOD_ID_TOKEN, action: 'issue_share' });
    expect(result.ok).toBe(true);
    expect(shareValues[0]).toEqual(SHARE_HEADERS);
    expect(shareValues).toHaveLength(2);
  });

  it('revokes the previous session when a new one is issued', () => {
    const first = issueToken();
    const second = issueToken();
    expect(first).not.toBe(second);
    expect(shareValues[1][3]).not.toBe('');
    expect(shareValues[2][3]).toBe('');
    expect(post({ share_token: first, text: 'hi' })).toEqual({
      ok: false,
      error: 'unauthorized',
    });
  });

  it('posts with a valid share token and counts the access', () => {
    const token = issueToken();
    mockAllFetches();
    const result = post({ share_token: token, text: 'hi' });
    expect(result.ok).toBe(true);
    expect(result.id).toBe('555');
    expect(result.url).toBe('https://x.com/freddiefujiwara/status/555');
    expect(result._share.expires_at).toBe(shareValues[1][2]);
    expect(shareValues[1][4]).toBe(1);
    expect(shareValues[1][5]).not.toBe('');
  });

  it('validates a share token without posting', () => {
    const token = issueToken();
    mockAllFetches();
    const result = post({ share_token: token, action: 'validate_share' });
    expect(result).toEqual({
      ok: true,
      _share: { expires_at: shareValues[1][2] },
    });
    // Issue-time auth is local; no X post fetch for the share link.
    const postCalls = mockFetch.mock.calls.filter(
      ([url]) => String(url) === 'https://api.twitter.com/2/tweets'
    );
    expect(postCalls).toHaveLength(0);
  });

  it('rejects an expired share token', () => {
    const token = 'expired-token';
    shareValues.push([
      shareHashOf(token),
      new Date(Date.now() - 3600_000).toISOString(),
      new Date(Date.now() - 1800_000).toISOString(),
      '',
      0,
      '',
    ]);
    expect(post({ share_token: token, text: 'hi' })).toEqual({
      ok: false,
      error: 'unauthorized',
    });
  });

  it('rejects a revoked share token', () => {
    const token = 'revoked-token';
    shareValues.push([
      shareHashOf(token),
      new Date().toISOString(),
      new Date(Date.now() + 1800_000).toISOString(),
      new Date().toISOString(),
      0,
      '',
    ]);
    expect(post({ share_token: token, text: 'hi' })).toEqual({
      ok: false,
      error: 'unauthorized',
    });
  });

  it('rejects an unknown share token', () => {
    expect(post({ share_token: 'no-such-token', text: 'hi' })).toEqual({
      ok: false,
      error: 'unauthorized',
    });
  });

  it('revokes the active session via the revoke action', () => {
    const token = issueToken();
    mockAllFetches();
    expect(post({ idToken: GOOD_ID_TOKEN, action: 'revoke_share' })).toEqual({
      ok: true,
      revoked: true,
    });
    expect(post({ share_token: token, text: 'hi' })).toEqual({
      ok: false,
      error: 'unauthorized',
    });
  });
});

describe('doPost owner sessions', () => {
  const event = (obj) => ({ postData: { contents: JSON.stringify(obj) } });
  const post = (obj) => JSON.parse(Code.doPost(event(obj)).text);
  const hashOf = (token) =>
    crypto.createHash('sha256').update(String(token), 'utf8').digest('hex');

  function mockAllFetches() {
    mockFetch.mockImplementation((url, options) => {
      if (options && options.method === 'post') {
        return fetchResponse(201, { data: { id: '555', text: 'hi' } });
      }
      return fetchResponse(200, { data: { id: '555', text: 'hi' } });
    });
  }

  const exchange = () => {
    mockAllFetches();
    const result = post({ idToken: GOOD_ID_TOKEN, action: 'exchange_session' });
    expect(result.ok).toBe(true);
    return result.session_token;
  };

  it('requires an ID token to exchange for an owner session', () => {
    mockFetch.mockReturnValue(fetchResponse(400, {}));
    expect(post({ idToken: 'bad', action: 'exchange_session' })).toEqual({
      ok: false,
      error: 'unauthorized',
    });
  });

  it('issues a 30-day owner session and stores only its hash', () => {
    const token = exchange();
    const result = post({ idToken: GOOD_ID_TOKEN, action: 'exchange_session' });
    expect(result.ttl_seconds).toBe(30 * 24 * 60 * 60);
    expect(token).toMatch(/^[0-9a-f]{64}$/);
    expect(ownerValues).toHaveLength(3);
    expect(ownerValues[2][0]).toBe(hashOf(result.session_token));
    expect(ownerValues[2][0]).not.toBe(result.session_token);
  });

  it('posts with a valid owner session token', () => {
    const token = exchange();
    mockAllFetches();
    const result = post({ session_token: token, text: 'hi' });
    expect(result.ok).toBe(true);
    expect(result.id).toBe('555');
    expect(ownerValues[1][4]).toBe(1);
  });

  it('rejects an unknown owner session token', () => {
    expect(post({ session_token: 'no-such-token', text: 'hi' })).toEqual({
      ok: false,
      error: 'unauthorized',
    });
  });

  it('keeps the previous owner session valid when a new one is exchanged', () => {
    const first = exchange();
    const second = exchange();
    expect(first).not.toBe(second);
    expect(ownerValues[1][3]).toBe('');
    expect(ownerValues[2][3]).toBe('');
    mockAllFetches();
    expect(post({ session_token: first, text: 'hi' }).ok).toBe(true);
    mockAllFetches();
    expect(post({ session_token: second, text: 'hi' }).ok).toBe(true);
  });

  it('revokes the owner session via the revoke_session action', () => {
    const token = exchange();
    expect(post({ session_token: token, action: 'revoke_session' })).toEqual({
      ok: true,
      revoked: true,
    });
    expect(post({ session_token: token, text: 'hi' })).toEqual({
      ok: false,
      error: 'unauthorized',
    });
  });

  it('accepts an owner session as proof for issuing a share link', () => {
    const token = exchange();
    const result = post({ session_token: token, action: 'issue_share' });
    expect(result.ok).toBe(true);
    expect(result.share_token).toMatch(/^[0-9a-f]{64}$/);
  });
});

describe('staging environment separation', () => {
  it('postTweet returns a dry-run result without credentials or an X API call when DRY_RUN=1', () => {
    mockGetProperty.mockImplementation((name) => (name === 'DRY_RUN' ? '1' : null));
    const result = Code.postTweet('hello staging');
    expect(result).toEqual({ id: 'dry-run', text: 'hello staging', url: null, dry_run: true });
    expect(mockFetch).not.toHaveBeenCalled();
  });

  it('postTweet still posts normally when DRY_RUN is unset', () => {
    mockFetch.mockReturnValue(fetchResponse(201, { data: { id: '123', text: 'hello' } }));
    const result = Code.postTweet('hello');
    expect(result.id).toBe('123');
    expect(result.dry_run).toBeUndefined();
  });

  it('logToSheet opens the spreadsheet by SPREADSHEET_ID when set', () => {
    const byIdSheet = { appendRow: vi.fn() };
    const openById = vi.fn(() => ({ getSheetByName: () => byIdSheet, insertSheet: () => byIdSheet }));
    global.SpreadsheetApp = {
      getActiveSpreadsheet: () => {
        throw new Error('must not use the container spreadsheet');
      },
      openById,
    };
    mockGetProperty.mockImplementation((name) => (name === 'SPREADSHEET_ID' ? 'stg-file-id' : null));
    Code.logToSheet('test', { ok: true });
    expect(openById).toHaveBeenCalledWith('stg-file-id');
    expect(byIdSheet.appendRow).toHaveBeenCalled();
  });

  it('doPost in dry-run mode posts nothing and reports dry_run', () => {
    const event = (obj) => ({ postData: { contents: JSON.stringify(obj) } });
    mockGetProperty.mockImplementation((name) => (name === 'DRY_RUN' ? 'true' : (KEYS[name] ?? null)));
    mockFetch.mockImplementation((url) => {
      throw new Error('unexpected fetch: ' + url);
    });
    const out = Code.doPost(event({ idToken: GOOD_ID_TOKEN, text: 'hello dry' }));
    expect(JSON.parse(out.text)).toMatchObject({
      ok: true,
      id: 'dry-run',
      dry_run: true,
      postedText: 'hello dry',
    });
    const xCalls = mockFetch.mock.calls.filter(([url]) => String(url).includes('api.twitter.com'));
    expect(xCalls).toHaveLength(0);
  });
});

// --- Machine sync token / SNS snapshot --------------------------------

describe('sns_snapshot sync action', () => {
  const event = (obj) => ({ postData: { contents: JSON.stringify(obj) } });
  const post = (obj) => JSON.parse(Code.doPost(event(obj)).text);

  const PROPS = {
    ...KEYS,
    SYNC_TOKEN: 'sync-secret',
  };

  const ME = {
    data: {
      id: '1234567890',
      username: 'freddiefujiwara',
      public_metrics: { followers_count: 321, following_count: 45 },
    },
  };
  const TWEETS = {
    data: [
      {
        id: '2001',
        created_at: '2026-11-09T10:00:00.000Z',
        text: '川口のブログを更新しました',
        public_metrics: {
          impression_count: 500,
          like_count: 12,
          retweet_count: 3,
          reply_count: 2,
        },
      },
      {
        id: '2002',
        created_at: '2026-11-08T10:00:00.000Z',
        text: '表示回数だけ無い投稿',
        public_metrics: { like_count: 1, retweet_count: 0, reply_count: 0 },
      },
    ],
  };

  beforeEach(() => {
    mockGetProperty.mockImplementation((name) => PROPS[name] ?? null);
  });

  it('rejects a wrong sync token with 401 and never calls the X API', () => {
    const out = post({ sync_token: 'wrong', action: 'sns_snapshot' });
    expect(out).toMatchObject({ ok: false, status: 401, error: 'sync token invalid' });
    expect(mockFetch).not.toHaveBeenCalled();
  });

  it('rejects every other action for the sync token with 403', () => {
    const out = post({ sync_token: 'sync-secret', text: '投稿されてはいけない' });
    expect(out).toMatchObject({ ok: false, status: 403 });
    expect(mockFetch).not.toHaveBeenCalled();
  });

  it('rejects the sync action while SYNC_TOKEN is unset', () => {
    mockGetProperty.mockImplementation((name) => KEYS[name] ?? null);
    const out = post({ sync_token: 'sync-secret', action: 'sns_snapshot' });
    expect(out).toMatchObject({ ok: false, status: 401 });
  });

  it('returns followers and post metrics for a valid sync call', () => {
    mockFetch.mockImplementation((url) => {
      const u = String(url);
      if (u.startsWith('https://api.twitter.com/2/users/me')) {
        return fetchResponse(200, ME);
      }
      if (u.startsWith('https://api.twitter.com/2/users/1234567890/tweets')) {
        return fetchResponse(200, TWEETS);
      }
      throw new Error('unexpected fetch: ' + u);
    });
    const out = post({ sync_token: 'sync-secret', action: 'sns_snapshot' });
    expect(out.ok).toBe(true);
    expect(out._sync).toBe(true);
    expect(out.x.followers).toBe(321);
    expect(out.x.username).toBe('freddiefujiwara');
    expect(out.x.recent_posts).toHaveLength(2);
    expect(out.x.recent_posts[0]).toEqual({
      id: '2001',
      posted_at: '2026-11-09T10:00:00.000Z',
      text: '川口のブログを更新しました',
      views: 500,
      likes: 12,
      reposts: 3,
      replies: 2,
    });
    // A metric the API did not report stays null, never 0.
    expect(out.x.recent_posts[1].views).toBeNull();
    expect(out.x_error).toBeNull();
    expect(out.posts_error).toBeNull();
    // The profile and posts requests are signed (OAuth Authorization
    // header present). The usage calls also made during the snapshot
    // use Basic/Bearer instead and are covered by their own tests.
    const signedCalls = mockFetch.mock.calls.filter(([url]) =>
      String(url).includes('/users/')
    );
    expect(signedCalls.length).toBe(2);
    for (const [, options] of signedCalls) {
      expect(options.headers.Authorization).toMatch(/^OAuth /);
    }
  });

  it('keeps the followers when the posts fetch fails', () => {
    mockFetch.mockImplementation((url) => {
      const u = String(url);
      if (u.startsWith('https://api.twitter.com/2/users/me')) {
        return fetchResponse(200, ME);
      }
      return fetchResponse(429, {
        errors: [{ code: 88, message: 'Rate limit exceeded' }],
      });
    });
    const out = post({ sync_token: 'sync-secret', action: 'sns_snapshot' });
    expect(out.ok).toBe(true);
    expect(out.x.followers).toBe(321);
    expect(out.x.recent_posts).toBeNull();
    expect(out.x_error).toBeNull();
    expect(out.posts_error).toContain('HTTP 429');
    expect(out.posts_error).toContain('Rate limit exceeded');
  });

  it('reports a profile failure on both error fields', () => {
    mockFetch.mockImplementation(() =>
      fetchResponse(401, { title: 'Unauthorized', detail: 'bad token' })
    );
    const out = post({ sync_token: 'sync-secret', action: 'sns_snapshot' });
    expect(out.ok).toBe(true);
    expect(out.x.followers).toBeNull();
    expect(out.x.recent_posts).toBeNull();
    expect(out.x_error).toContain('HTTP 401');
    expect(out.posts_error).toBe(out.x_error);
  });

  it('returns nulls without fetching under DRY_RUN', () => {
    mockGetProperty.mockImplementation((name) =>
      name === 'DRY_RUN' ? '1' : (PROPS[name] ?? null)
    );
    const out = post({ sync_token: 'sync-secret', action: 'sns_snapshot' });
    expect(out.ok).toBe(true);
    expect(out.dry_run).toBe(true);
    expect(out.x).toEqual({ followers: null, username: null, recent_posts: null });
    expect(mockFetch).not.toHaveBeenCalled();
  });
});

// --- SNS snapshot log merge --------------------------------------------

describe('extractLoggedPostIds', () => {
  const row = (action, detail) => [
    '2026-11-24T00:00:00.000Z',
    action,
    typeof detail === 'string' ? detail : JSON.stringify(detail),
  ];

  it('takes successful doPost ids, newest first, deduplicated', () => {
    const rows = [
      ['time', 'action', 'detail'],
      row('doPost', { ok: true, id: '1001' }),
      row('doPost', { ok: true, id: '1001' }),
      row('fetch', { ok: true }),
      row('doPost', { ok: true, id: '1002' }),
    ];
    expect(Code.extractLoggedPostIds(rows)).toEqual(['1002', '1001']);
  });

  it('skips failures, dry runs, replies and broken rows', () => {
    const rows = [
      row('doPost', { ok: false, error: 'boom' }),
      row('doPost', { ok: true, id: 'dry-run', dry_run: true }),
      row('reply_comment', { ok: true, id: '1003' }),
      row('doPost', 'not json'),
      row('doPost', { ok: true }),
    ];
    expect(Code.extractLoggedPostIds(rows)).toEqual([]);
  });
});

describe('mergeSnapshotPosts', () => {
  const post = (id, posted_at) => ({
    id,
    posted_at,
    text: '',
    views: null,
    likes: null,
    reposts: null,
    replies: null,
  });

  it('unions, dedupes (timeline wins), sorts newest first and caps', () => {
    const timeline = [
      post('2', '2026-11-09T10:00:00.000Z'),
      post('1', '2026-11-08T10:00:00.000Z'),
    ];
    const extra = [
      post('3', '2026-11-10T10:00:00.000Z'),
      post('2', '2026-11-09T10:00:00.000Z'),
    ];
    const merged = Code.mergeSnapshotPosts(timeline, extra, 2);
    expect(merged.map((p) => p.id)).toEqual(['3', '2']);
    expect(merged[1]).toBe(timeline[0]);
  });
});

describe('sns_snapshot log merge (integration)', () => {
  const event = (obj) => ({ postData: { contents: JSON.stringify(obj) } });
  const post = (obj) => JSON.parse(Code.doPost(event(obj)).text);

  const PROPS = {
    ...KEYS,
    SYNC_TOKEN: 'sync-secret',
  };

  const ME = {
    data: {
      id: '1234567890',
      username: 'freddiefujiwara',
      public_metrics: { followers_count: 321, following_count: 45 },
    },
  };
  const TWEETS = {
    data: [
      {
        id: '2001',
        created_at: '2026-11-09T10:00:00.000Z',
        text: 'タイムラインの投稿',
        public_metrics: {
          impression_count: 500,
          like_count: 12,
          retweet_count: 3,
          reply_count: 2,
        },
      },
    ],
  };
  const LOGGED = {
    data: [
      {
        id: '2003',
        created_at: '2026-11-10T10:00:00.000Z',
        text: 'ピン留めの告知',
        public_metrics: {
          impression_count: 42,
          like_count: 1,
          retweet_count: 0,
          reply_count: 0,
        },
      },
    ],
  };

  let logRows = [];
  let lookupCalls = 0;

  beforeEach(() => {
    mockGetProperty.mockImplementation((name) => PROPS[name] ?? null);
    lookupCalls = 0;
    logRows = [
      ['time', 'action', 'detail'],
      [
        '2026-11-10T10:00:01.000Z',
        'doPost',
        JSON.stringify({ ok: true, id: '2003' }),
      ],
    ];
    const logSheet = {
      appendRow: () => {},
      getDataRange: () => ({ getValues: () => logRows }),
    };
    global.SpreadsheetApp = {
      getActiveSpreadsheet: () => ({
        getSheetByName: (name) => (name === 'log' ? logSheet : mockSheet),
        insertSheet: () => logSheet,
      }),
    };
    mockFetch.mockImplementation((url) => {
      const u = String(url);
      if (u.startsWith('https://api.twitter.com/2/users/me')) {
        return fetchResponse(200, ME);
      }
      if (u.startsWith('https://api.twitter.com/2/users/1234567890/tweets')) {
        return fetchResponse(200, TWEETS);
      }
      if (u.startsWith('https://api.twitter.com/2/tweets?')) {
        lookupCalls += 1;
        return fetchResponse(200, LOGGED);
      }
      throw new Error('unexpected fetch: ' + u);
    });
  });

  it('unions a logged post the timeline omitted into recent_posts', () => {
    const out = post({ sync_token: 'sync-secret', action: 'sns_snapshot' });
    expect(out.ok).toBe(true);
    expect(out.posts_error).toBeNull();
    expect(out.x.recent_posts.map((p) => p.id)).toEqual(['2003', '2001']);
    expect(out.x.recent_posts[0]).toMatchObject({ text: 'ピン留めの告知', views: 42 });
    expect(lookupCalls).toBe(1);
  });

  it('makes no lookup call when every logged post is in the timeline', () => {
    logRows = [
      ['time', 'action', 'detail'],
      [
        '2026-11-09T10:00:01.000Z',
        'doPost',
        JSON.stringify({ ok: true, id: '2001' }),
      ],
    ];
    const out = post({ sync_token: 'sync-secret', action: 'sns_snapshot' });
    expect(out.ok).toBe(true);
    expect(out.x.recent_posts.map((p) => p.id)).toEqual(['2001']);
    expect(lookupCalls).toBe(0);
  });
});

// --- X API usage (credits + daily consumption) -------------------------

describe('buildUsageCredits', () => {
  it('parses balances and free grants', () => {
    const out = Code.buildUsageCredits({
      total_balance: 41.65,
      prepaid_balance: 25.0,
      free_balance: 16.65,
      free_grants: [
        { amount: 20.0, expires_at: '2026-12-19T02:14:28.000Z', extra: 'ignored' },
      ],
    });
    expect(out).toEqual({
      credit_balance_usd: 41.65,
      prepaid_balance_usd: 25.0,
      free_balance_usd: 16.65,
      free_expires_at: null,
      free_grants: [{ amount_usd: 20.0, expires_at: '2026-12-19T02:14:28.000Z' }],
    });
  });

  it('keeps absent values null and reads a top-level expires_at', () => {
    const out = Code.buildUsageCredits({
      total_balance: '12.5',
      expires_at: '2027-01-01T00:00:00.000Z',
    });
    expect(out.credit_balance_usd).toBe(12.5);
    expect(out.prepaid_balance_usd).toBeNull();
    expect(out.free_balance_usd).toBeNull();
    expect(out.free_expires_at).toBe('2027-01-01T00:00:00.000Z');
    expect(out.free_grants).toBeNull();
  });

  it('survives a missing data object', () => {
    expect(Code.buildUsageCredits(null).credit_balance_usd).toBeNull();
    expect(Code.buildUsageCredits(undefined).free_grants).toBeNull();
  });
});

describe('buildUsageDaily', () => {
  it('sums the per-app counts of the current shape and sorts by date', () => {
    const out = Code.buildUsageDaily({
      project_cap: 3000000,
      daily_project_usage: [
        {
          date: '2026-11-12',
          usage: [
            { app_id: '111', tweets_consumed: 30 },
            { app_id: '222', tweets_consumed: 12 },
          ],
        },
        { date: '2026-11-11', usage: [{ app_id: '111', tweets_consumed: 7 }] },
      ],
    });
    expect(out).toEqual([
      { date: '2026-11-11', tweets_consumed: 7 },
      { date: '2026-11-12', tweets_consumed: 42 },
    ]);
  });

  it('reads the legacy shape (daily_project_usage.usage with string counts)', () => {
    const out = Code.buildUsageDaily({
      daily_project_usage: {
        usage: [
          { date: '2026-11-10', usage: '55' },
          { date: '2026-11-09', usage: '3' },
        ],
      },
    });
    expect(out).toEqual([
      { date: '2026-11-09', tweets_consumed: 3 },
      { date: '2026-11-10', tweets_consumed: 55 },
    ]);
  });

  it('normalizes ISO timestamp dates to YYYY-MM-DD', () => {
    const out = Code.buildUsageDaily({
      daily_project_usage: [
        {
          date: '2026-11-10T00:00:00.000Z',
          usage: [{ app_id: '111', tweets_consumed: 11 }],
        },
      ],
    });
    expect(out).toEqual([{ date: '2026-11-10', tweets_consumed: 11 }]);
  });

  it('returns null when no daily breakdown is present', () => {
    expect(Code.buildUsageDaily({})).toBeNull();
    expect(Code.buildUsageDaily(null)).toBeNull();
  });
});

describe('sns_snapshot usage half', () => {
  const event = (obj) => ({ postData: { contents: JSON.stringify(obj) } });
  const post = (obj) => JSON.parse(Code.doPost(event(obj)).text);
  const PROPS = { ...KEYS, SYNC_TOKEN: 'sync-secret' };
  const BEARER = 'BEARER-SECRET-XYZ';

  const ME = {
    data: {
      id: '1234567890',
      username: 'freddiefujiwara',
      public_metrics: { followers_count: 321, following_count: 45 },
    },
  };
  const TWEETS = { data: [] };
  const CREDITS = {
    data: {
      total_balance: 41.65,
      prepaid_balance: 25.0,
      free_balance: 16.65,
      free_grants: [{ amount: 20.0, expires_at: '2026-12-19T02:14:28.000Z' }],
    },
  };
  const USAGE_TWEETS = {
    data: {
      project_cap: 3000000,
      project_usage: '25',
      daily_project_usage: [
        { date: '2026-11-13', usage: [{ app_id: '111', tweets_consumed: 120 }] },
        { date: '2026-11-12', usage: [{ app_id: '111', tweets_consumed: 98 }] },
      ],
    },
  };

  const router = (overrides = {}) => (url) => {
    const u = String(url);
    if (u === 'https://api.twitter.com/oauth2/token') {
      return overrides.token
        ? overrides.token()
        : fetchResponse(200, { access_token: BEARER, token_type: 'bearer' });
    }
    if (u.startsWith('https://api.twitter.com/2/usage/credits')) {
      return overrides.credits ? overrides.credits() : fetchResponse(200, CREDITS);
    }
    if (u.startsWith('https://api.twitter.com/2/usage/tweets')) {
      return overrides.usageTweets
        ? overrides.usageTweets()
        : fetchResponse(200, USAGE_TWEETS);
    }
    if (u.startsWith('https://api.twitter.com/2/users/me')) {
      return fetchResponse(200, ME);
    }
    if (u.startsWith('https://api.twitter.com/2/users/1234567890/tweets')) {
      return fetchResponse(200, TWEETS);
    }
    throw new Error('unexpected fetch: ' + u);
  };

  beforeEach(() => {
    mockGetProperty.mockImplementation((name) => PROPS[name] ?? null);
  });

  it('adds the credit balance and daily consumption to the snapshot', () => {
    mockFetch.mockImplementation(router());
    const out = post({ sync_token: 'sync-secret', action: 'sns_snapshot' });
    expect(out.ok).toBe(true);
    expect(out.x.followers).toBe(321);
    expect(out.usage_error).toBeNull();
    expect(out.x_usage).toEqual({
      credit_balance_usd: 41.65,
      prepaid_balance_usd: 25.0,
      free_balance_usd: 16.65,
      free_expires_at: null,
      free_grants: [{ amount_usd: 20.0, expires_at: '2026-12-19T02:14:28.000Z' }],
      daily_posts: [
        { date: '2026-11-12', tweets_consumed: 98 },
        { date: '2026-11-13', tweets_consumed: 120 },
      ],
      project_cap: 3000000,
      cycle_posts_consumed: 25,
    });
  });

  it('mints the bearer token with Basic auth and reads usage with it', () => {
    mockFetch.mockImplementation(router());
    post({ sync_token: 'sync-secret', action: 'sns_snapshot' });
    const tokenCall = mockFetch.mock.calls.find(
      ([url]) => String(url) === 'https://api.twitter.com/oauth2/token'
    );
    expect(tokenCall).toBeTruthy();
    const [, tokenOptions] = tokenCall;
    expect(tokenOptions.method).toBe('post');
    expect(tokenOptions.payload).toBe('grant_type=client_credentials');
    expect(tokenOptions.headers.Authorization).toBe(
      'Basic ' + Buffer.from('ck:cs').toString('base64')
    );
    const usageCalls = mockFetch.mock.calls.filter(([url]) =>
      String(url).includes('/usage/')
    );
    expect(usageCalls).toHaveLength(2);
    for (const [, options] of usageCalls) {
      expect(options.headers.Authorization).toBe(`Bearer ${BEARER}`);
    }
    const tweetsCall = usageCalls.find(([url]) => String(url).includes('/usage/tweets'));
    expect(String(tweetsCall[0])).toContain('days=90');
    // The daily breakdown only comes back when asked for by name.
    expect(String(tweetsCall[0])).toContain('usage.fields=daily_project_usage');
  });

  it('never writes the bearer token into the sheet log', () => {
    mockFetch.mockImplementation(router());
    post({ sync_token: 'sync-secret', action: 'sns_snapshot' });
    expect(JSON.stringify(appendedRows)).not.toContain(BEARER);
  });

  it('keeps the credits when the daily usage call fails', () => {
    mockFetch.mockImplementation(
      router({
        usageTweets: () =>
          fetchResponse(429, { errors: [{ code: 88, message: 'Rate limit exceeded' }] }),
      })
    );
    const out = post({ sync_token: 'sync-secret', action: 'sns_snapshot' });
    expect(out.ok).toBe(true);
    expect(out.x_usage.credit_balance_usd).toBe(41.65);
    expect(out.x_usage.daily_posts).toBeNull();
    expect(out.usage_error).toContain('usage tweets');
    expect(out.usage_error).toContain('HTTP 429');
    expect(out.x.followers).toBe(321);
  });

  it('returns x_usage null when no bearer token can be minted', () => {
    mockFetch.mockImplementation(
      router({ token: () => fetchResponse(403, { errors: [{ message: 'Forbidden' }] }) })
    );
    const out = post({ sync_token: 'sync-secret', action: 'sns_snapshot' });
    expect(out.ok).toBe(true);
    expect(out.x_usage).toBeNull();
    expect(out.usage_error).toContain('bearer token');
    expect(out.x.followers).toBe(321);
  });
});

// --- DM access probe -------------------------------------------------

describe('probeDmAccess', () => {
  const DM_BODY = {
    data: [
      {
        id: 'dm-event-1',
        event_type: 'JoinConversation',
        text: 'SECRET DM TEXT',
        sender_id: '4242424242',
        dm_conversation_id: 'conv-987654321',
      },
    ],
    meta: { result_count: 1 },
  };

  it('calls dm_events once, signed, and returns only status/ok/count on 200', () => {
    mockFetch.mockReturnValue(fetchResponse(200, DM_BODY));
    const result = Code.probeDmAccess();
    expect(result).toEqual({ status: 200, ok: true, count: 1 });
    expect(mockFetch).toHaveBeenCalledTimes(1);
    const [url, options] = mockFetch.mock.calls[0];
    expect(url).toBe('https://api.x.com/2/dm_events?max_results=1');
    expect(options.method).toBe('get');
    expect(options.headers.Authorization).toMatch(/^OAuth /);
  });

  it('never leaks DM content into the result, the Logger or the log sheet', () => {
    mockFetch.mockReturnValue(fetchResponse(200, DM_BODY));
    const result = Code.probeDmAccess();
    const surfaces =
      JSON.stringify(result) +
      JSON.stringify(appendedRows) +
      JSON.stringify(Logger.log.mock.calls);
    expect(surfaces).not.toContain('SECRET DM TEXT');
    expect(surfaces).not.toContain('4242424242');
    expect(surfaces).not.toContain('conv-987654321');
    expect(surfaces).not.toContain('dm-event-1');
  });

  it('extracts only the error title/detail on 403', () => {
    mockFetch.mockReturnValue(
      fetchResponse(403, {
        title: 'Forbidden',
        detail: 'This endpoint is not accessible with the current app permission',
        resource_id: 'must-not-be-copied',
      })
    );
    const result = Code.probeDmAccess();
    expect(result).toEqual({
      status: 403,
      ok: false,
      title: 'Forbidden',
      detail: 'This endpoint is not accessible with the current app permission',
    });
    expect(JSON.stringify(result)).not.toContain('must-not-be-copied');
  });

  it('falls back to errors[0].message when title/detail are absent', () => {
    mockFetch.mockReturnValue(
      fetchResponse(403, { errors: [{ code: 200, message: 'Forbidden.' }] })
    );
    const result = Code.probeDmAccess();
    expect(result).toEqual({ status: 403, ok: false, detail: 'Forbidden.' });
  });

  it('never calls the X API under DRY_RUN', () => {
    mockGetProperty.mockImplementation((name) => (name === 'DRY_RUN' ? '1' : null));
    const result = Code.probeDmAccess();
    expect(result).toEqual({ dry_run: true });
    expect(mockFetch).not.toHaveBeenCalled();
  });
});

describe('summarizeDmProbeResponse', () => {
  it('omits count when a 200 body has no data array', () => {
    expect(Code.summarizeDmProbeResponse(200, '{"meta":{"result_count":0}}')).toEqual({
      status: 200,
      ok: true,
    });
  });

  it('tolerates a non-JSON error body', () => {
    expect(Code.summarizeDmProbeResponse(500, 'oops')).toEqual({
      status: 500,
      ok: false,
    });
  });
});
