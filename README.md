# tweet-gas

A Google Apps Script (GAS) project that posts tweets to X (@freddiefujiwara).

## What it does

- Posts a tweet with the X API (`POST /2/tweets`).
- Signs each request with OAuth 1.0a (HMAC-SHA1). The code makes the signature by itself.
- Serves the X numbers (follower count + recent post metrics) to social-gas through the `sns_snapshot` action, authorized by a machine sync token — the same GAS-to-GAS pattern alarm-gas uses for the time-table sync. The X keys stay in this project; social-gas never holds them.
- Serves the UrlFetch daily consumption counts (`action=urlfetch_stats`) behind a dedicated stats-only token (`URLFETCH_STATS_TOKEN`), so a collector can poll them without a live owner session. Owner ID token / owner session reads keep working; the stats token opens nothing else and fails closed while unset.
- Only one person can use the web app. The request must have a Google ID token, and the email in the token must be the authorized user's email address. The ID token (JWT) is verified locally with Google's published RS256 keys — `tokeninfo` is never called. Keys come from the `GOOGLE_JWKS_JSON` script property, then an embedded public-key snapshot (2026-12-28); UrlFetch is spent only when a token arrives with an unknown `kid` (key rotation), in which case the fresh JWKS is fetched once and cached back to `GOOGLE_JWKS_JSON`. If that fetch fails, sign-in fails closed, so a known key keeps working even while the UrlFetch quota is exhausted.
- After posting, it gets the tweet one more time by ID and checks the text.
- It writes all API responses to the `log` sheet of the spreadsheet.

## Logs

Each API call adds one row to the `log` sheet:

- `time`: when the call happened
- `action`: what happened (`fetch` or `doPost`)
- `detail`: a JSON string with the HTTP method, the URL, the status code, and the full response text

The URL query string is not saved, so a credential can never ride into the log in a URL. If writing a log fails, posting still works.

## Script Properties

The API keys are not in the code. Set them in the Apps Script project settings.

| Key | Value |
| --- | --- |
| `X_CONSUMER_KEY` | Consumer Key from the X developer console |
| `X_CONSUMER_SECRET` | Consumer Secret from the X developer console |
| `X_ACCESS_TOKEN` | Access Token (Read and write) |
| `X_ACCESS_TOKEN_SECRET` | Access Token Secret |
| `SYNC_TOKEN` | Machine sync token for social-gas (the same value as social-gas's `TWEET_GAS_SYNC_TOKEN`). Unlocks the read-only `sns_snapshot` action only |
| `URLFETCH_STATS_TOKEN` | Dedicated stats-only token for the UrlFetch counts. Send it as GET `?action=urlfetch_stats&token=<URLFETCH_STATS_TOKEN>` or as the `token` field in a POST `urlfetch_stats` body. Unlocks nothing else; fails closed while unset. Set it per project (staging and production) after deploy; never commit its value |
| `GOOGLE_CLIENT_ID` | Required. The ID token's audience must be this client; sign-in fails closed while unset |
| `ALLOWED_EMAIL` | Required. Comma-separated email addresses allowed to sign in; fails closed while unset |
| `GOOGLE_JWKS_JSON` | (optional, managed by the app) Cached Google JWKS used for local ID-token verification. Seeded automatically on the first unknown-`kid` fetch; the embedded snapshot covers sign-ins before that |
| `SPREADSHEET_ID` | (optional, staging) Open this spreadsheet by ID instead of the container spreadsheet |
| `DRY_RUN` | (optional, staging) `1` / `true` = never call the X API; posting returns a synthetic dry-run result (no X credentials needed) |

## Setup

1. Make a GAS project bound to a spreadsheet, and set its Script ID in `.clasp.json`.
2. Set the Script Properties above.
3. Add the `CLASPRC_JSON` secret to this GitHub repository.
4. Add `.github/workflows/node.js.yml` by hand in the GitHub web UI. It is the same workflow as in time-table-gas.
5. Push to main. CI runs the tests, builds the code, pushes it to Apps Script, and makes a new deployment.
6. Copy the web app `/exec` URL to `config.js` in the `tweet` frontend repository.

## Test it

- Run `postTestTweet()` in the Apps Script editor. It posts a test tweet with the current time, and writes the tweet URL to the log.
- Open the `/exec` URL with GET. It returns `{"ok":true,"service":"tweet-gas",...}`. The one GET exception is `?action=urlfetch_stats&token=<URLFETCH_STATS_TOKEN>`, which returns the UrlFetch counts as `{ "ok": true, "counts": { ... } }`.

## Development

```bash
npm install
npm test
npm run build
```

- `npm test` runs the tests. The signature code is tested with the official RFC 5849 test vector.
- `npm run build` makes `dist/Code.gs` from `src/Code.js`.
