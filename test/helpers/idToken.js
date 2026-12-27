// Test-only Google ID token minting: a throwaway RSA key stands in
// for Google's signing key, tests mint real RS256 ID tokens, and the
// public half is seeded as the GOOGLE_JWKS_JSON script property,
// exactly like production after a key fetch. Dummy data only.
import { generateKeyPairSync, sign } from 'node:crypto';

const { publicKey, privateKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
export const TEST_KID = 'test-key-1';
export const TEST_CLIENT_ID = 'test-client-id';
export const TEST_JWK = {
  ...publicKey.export({ format: 'jwk' }),
  kid: TEST_KID,
  alg: 'RS256',
  use: 'sig',
};
export const TEST_JWKS = JSON.stringify({ keys: [TEST_JWK] });

const base64Url = (value) =>
  Buffer.from(typeof value === 'string' ? value : JSON.stringify(value), 'utf8')
    .toString('base64url');

export function makeIdToken(claims = {}, header = {}) {
  const now = Math.floor(Date.now() / 1000);
  const signingInput = [
    base64Url({ alg: 'RS256', typ: 'JWT', kid: TEST_KID, ...header }),
    base64Url({
      iss: 'https://accounts.google.com',
      aud: TEST_CLIENT_ID,
      sub: 'user-sub-1',
      email: 'owner@example.com',
      email_verified: true,
      iat: now,
      exp: now + 3600,
      ...claims,
    }),
  ].join('.');
  const signature = sign('sha256', Buffer.from(signingInput, 'utf8'), privateKey)
    .toString('base64url');
  return signingInput + '.' + signature;
}

export const GOOD_ID_TOKEN = makeIdToken();
