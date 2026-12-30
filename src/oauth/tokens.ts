import { createHash, randomBytes, randomUUID } from 'node:crypto';
import type { GrantStore } from './grant-store.js';
import type { Signer } from './signer.js';

export const ACCESS_SECONDS = 3600;
/** 30 days, starting again on each use. */
const REFRESH_SECONDS = 30 * 24 * 3600;
const CODE_SECONDS = 60;

export interface TokenResponse {
  access_token: string;
  token_type: 'Bearer';
  expires_in: number;
  refresh_token: string;
}

export interface CodeRequest {
  clientId: string;
  codeChallenge: string;
  subject: string;
}

const refreshExpiry = () => Date.now() + REFRESH_SECONDS * 1000;

/** Claude's one-time codes, 1-hour access tokens and refresh tokens that change on every use. */
export class TokenIssuer {
  readonly #signer: Signer;
  readonly #store: GrantStore;

  constructor(signer: Signer, store: GrantStore) {
    this.#signer = signer;
    this.#store = store;
  }

  issueCode(request: CodeRequest): string {
    const code = randomBytes(32).toString('base64url');
    this.#store.saveCode(code, { ...request, expiresAt: Date.now() + CODE_SECONDS * 1000 });
    return code;
  }

  /** undefined means invalid_grant. */
  async redeemCode(code: string, clientId: string, verifier: string): Promise<TokenResponse | undefined> {
    const grant = this.#store.takeCode(code);
    const challenge = createHash('sha256').update(verifier).digest('base64url');
    if (!grant || grant.clientId !== clientId || grant.codeChallenge !== challenge) return undefined;
    const familyId = randomUUID();
    const tokenId = randomUUID();
    const tokens = await this.#sign(clientId, grant.subject, familyId, tokenId);
    this.#store.startFamily(familyId, tokenId, refreshExpiry());
    return tokens;
  }

  /**
   * undefined means invalid_grant. A retry within 60 seconds gets a freshly signed token with the same ID as
   * the first reply's. A replayed token ends its grant, so Claude must sign in again.
   */
  async refresh(token: string, clientId: string): Promise<TokenResponse | undefined> {
    const claims = await this.#signer.verify('refresh', token);
    if (!claims?.sub || !claims.jti || claims.client_id !== clientId || typeof claims.family !== 'string') {
      return undefined;
    }
    const tokenId = this.#store.rotate(claims.family, claims.jti, randomUUID(), refreshExpiry());
    return tokenId === undefined ? undefined : this.#sign(clientId, claims.sub, claims.family, tokenId);
  }

  /** Who the bearer is, or undefined when the access token is not good. */
  async subjectOf(accessToken: string): Promise<string | undefined> {
    return (await this.#signer.verify('access', accessToken))?.sub;
  }

  async #sign(clientId: string, subject: string, family: string, tokenId: string): Promise<TokenResponse> {
    const [access, refresh] = await Promise.all([
      this.#signer.sign('access', { sub: subject, client_id: clientId, jti: randomUUID() }, ACCESS_SECONDS),
      this.#signer.sign('refresh', { sub: subject, client_id: clientId, family, jti: tokenId }, REFRESH_SECONDS),
    ]);
    return { access_token: access, token_type: 'Bearer', expires_in: ACCESS_SECONDS, refresh_token: refresh };
  }
}
