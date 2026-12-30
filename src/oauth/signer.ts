import { importJWK, jwtVerify, SignJWT, type JWK, type JWTPayload } from 'jose';

const ALGORITHM = 'ES256';

/** What a signed value is for. One kind is never accepted in place of another. */
export type Purpose = 'access' | 'refresh' | 'client' | 'sign-in' | 'accounts';

const TYPES: Record<Purpose, string> = {
  access: 'at+jwt',
  refresh: 'cec-refresh+jwt',
  client: 'cec-client+jwt',
  'sign-in': 'cec-sign-in+jwt',
  accounts: 'cec-accounts+jwt',
};

export interface Signer {
  sign(purpose: Purpose, claims: JWTPayload, lifetimeSeconds?: number): Promise<string>;
  /** The claims, or undefined when the value is not ours, is for something else or has expired. */
  verify(purpose: Purpose, token: string): Promise<JWTPayload | undefined>;
}

/**
 * Signs with the copy's Key Vault key. The key is read from the vault once, when the app starts, and
 * used in memory: asking Key Vault to sign each token would be an outbound call from the token
 * endpoint, which this project rules out.
 */
export async function createSigner(issuer: string, resource: string, key: JWK): Promise<Signer> {
  if (key.kty !== 'EC' || key.crv !== 'P-256' || !key.d) {
    throw new Error('The signing key must be a private EC P-256 key in JWK form');
  }
  const privateKey = await importJWK(key, ALGORITHM);
  const publicKey = await importJWK({ kty: key.kty, crv: key.crv, x: key.x, y: key.y }, ALGORITHM);
  const audienceFor = (purpose: Purpose) => (purpose === 'access' ? resource : issuer);

  return {
    sign(purpose, claims, lifetimeSeconds) {
      const now = Math.floor(Date.now() / 1000);
      const token = new SignJWT(claims)
        .setProtectedHeader({ alg: ALGORITHM, typ: TYPES[purpose] })
        .setIssuer(issuer)
        .setAudience(audienceFor(purpose))
        .setIssuedAt(now);
      if (lifetimeSeconds !== undefined) token.setExpirationTime(now + lifetimeSeconds);
      return token.sign(privateKey);
    },
    async verify(purpose, token) {
      try {
        const { payload } = await jwtVerify(token, publicKey, {
          algorithms: [ALGORITHM],
          typ: TYPES[purpose],
          issuer,
          audience: audienceFor(purpose),
        });
        return payload;
      } catch {
        return undefined;
      }
    },
  };
}
