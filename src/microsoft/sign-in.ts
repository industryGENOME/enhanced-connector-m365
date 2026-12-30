import { createRemoteJWKSet, customFetch, jwtVerify, type JWTVerifyGetKey } from 'jose';
import type { RenewedSignIn, SignedInAccount } from '../accounts/store.js';
import type { Account } from '../config.js';
import type { PermissionRow } from './permissions.js';

const LOGIN = 'https://login.microsoftonline.com';
const TIMEOUT_MS = 8000;
/** Microsoft's fixed tenant for personal accounts. Their id_tokens name it, not `consumers`. */
const PERSONAL_TENANT = '9188040d-6c67-4c5b-b112-36a304b66dad';

export interface MicrosoftRequest {
  state: string;
  nonce: string;
  codeChallenge: string;
}

/** Why a sign-in did not finish. Safe to log: never carries a token, a code or Microsoft's own text. */
export class SignInError extends Error {}

/** The person signed in with a Microsoft account this copy is not set up for. */
export class AccountNotAllowedError extends SignInError {}

/** Microsoft no longer accepts a stored sign-in: only the person can mend that, by signing in again. */
export class SignInRefusedError extends SignInError {}

/** The OAuth error codes that ask for the person. Others, such as invalid_client, are not theirs to mend. */
const NEEDS_THE_PERSON = ['invalid_grant', 'interaction_required', 'login_required', 'consent_required'];

const callbackAddress = (origin: string) => `${origin}/microsoft/callback`;

/** The scopes of one account type, exactly as the register lists them, nothing added; for files alone, fewer. */
function scopesFor(account: Account, rows: readonly PermissionRow[]): string {
  const own = rows.filter((row) => row.account === account.type && (!account.filesOnly || row.forFiles));
  const missing = own.filter((row) => !row.scope).map((row) => row.id);
  if (own.length === 0 || missing.length > 0) {
    throw new SignInError(`no Microsoft scope supplied for ${missing.join(', ') || account.type}`);
  }
  return own.map((row) => row.scope).join(' ');
}

export function microsoftAuthorizeUrl(
  origin: string,
  account: Account,
  rows: readonly PermissionRow[],
  request: MicrosoftRequest,
): URL {
  const url = new URL(`${LOGIN}/${account.tenant}/oauth2/v2.0/authorize`);
  url.search = new URLSearchParams({
    client_id: account.clientId,
    response_type: 'code',
    response_mode: 'query',
    redirect_uri: callbackAddress(origin),
    scope: scopesFor(account, rows),
    state: request.state,
    nonce: request.nonce,
    code_challenge: request.codeChallenge,
    code_challenge_method: 'S256',
    prompt: 'select_account',
  }).toString();
  return url;
}

export interface MicrosoftClient {
  /** Trades Microsoft's code for a checked sign-in to this account. */
  redeem(account: Account, code: string, codeVerifier: string, nonce: string): Promise<SignedInAccount>;
  /** Trades this account's stored refresh token for an access token to these scopes and a new refresh token. */
  renew(account: Account, refreshToken: string, scopes: readonly string[]): Promise<RenewedSignIn>;
}

export function createMicrosoftClient(
  origin: string,
  fetchFn: typeof fetch,
  clientAssertion: (account: Account) => Promise<string>,
): MicrosoftClient {
  const keySets = new Map<string, JWTVerifyGetKey>();
  const keysFor = (tenant: string) => {
    const known = keySets.get(tenant);
    if (known) return known;
    const keys = createRemoteJWKSet(new URL(`${LOGIN}/${tenant}/discovery/v2.0/keys`), {
      [customFetch]: fetchFn,
    });
    keySets.set(tenant, keys);
    return keys;
  };

  /** One request to the account's own token endpoint, with the managed identity's proof. */
  async function askForTokens(account: Account, form: Record<string, string>): Promise<Response> {
    const assertion = await clientAssertion(account).catch(() => {
      throw new SignInError('the managed identity gave no assertion');
    });
    return fetchFn(`${LOGIN}/${account.tenant}/oauth2/v2.0/token`, {
      method: 'POST',
      headers: { 'content-type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        ...form,
        client_id: account.clientId,
        client_assertion_type: 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer',
        client_assertion: assertion,
      }).toString(),
      // The form holds a code or a refresh token, which must reach nobody else.
      redirect: 'error',
      signal: AbortSignal.timeout(TIMEOUT_MS),
    });
  }

  return {
    async renew(account, stored, scopes) {
      const response = await askForTokens(account, {
        grant_type: 'refresh_token',
        refresh_token: stored,
        scope: scopes.join(' '),
      });
      // Not JSON when something in between answered. Only the error's code is looked at, never its text.
      const answer = (await response.json().catch(() => ({}))) as Record<string, unknown>;
      if (!response.ok) {
        const reason = `Microsoft's token endpoint answered ${response.status}`;
        throw NEEDS_THE_PERSON.includes(String(answer.error)) ? new SignInRefusedError(reason) : new SignInError(reason);
      }
      const { access_token: accessToken, refresh_token: refreshToken, expires_in: expiresIn } = answer;
      if (typeof accessToken !== 'string') throw new SignInError('Microsoft returned no access token');
      if (typeof refreshToken !== 'string') throw new SignInError('Microsoft returned no refresh token');
      return { accessToken, refreshToken, ...(typeof expiresIn === 'number' && expiresIn > 0 ? { expiresIn } : {}) };
    },

    async redeem(account, code, codeVerifier, nonce) {
      const response = await askForTokens(account, {
        grant_type: 'authorization_code',
        code,
        code_verifier: codeVerifier,
        redirect_uri: callbackAddress(origin),
      });
      if (!response.ok) throw new SignInError(`Microsoft's token endpoint answered ${response.status}`);

      const { id_token: idToken, refresh_token: refreshToken } = (await response.json()) as Record<string, unknown>;
      if (typeof idToken !== 'string') throw new SignInError('Microsoft returned no id_token');
      const tenantId = account.type === 'personal' ? PERSONAL_TENANT : account.tenant;
      const { payload } = await jwtVerify(idToken, keysFor(account.tenant), {
        algorithms: ['RS256'],
        issuer: `${LOGIN}/${tenantId}/v2.0`,
        audience: account.clientId,
        requiredClaims: ['exp', 'iat'],
      }).catch((error: unknown) => {
        // The name tells a bad token from a failure to fetch Microsoft's keys, and carries no content.
        throw new SignInError(`the id_token did not verify (${error instanceof Error ? error.name : 'unknown'})`);
      });
      if (payload.nonce !== nonce) throw new SignInError('the id_token is for another sign-in');
      if (payload.tid !== tenantId) throw new SignInError('the account is from another tenant');
      if (typeof payload.oid !== 'string') throw new SignInError('the id_token names no account');
      // The personal registration lets any personal account sign in; only the configured one passes here.
      if (account.type === 'personal' && payload.oid !== account.allowedObjectId) {
        throw new AccountNotAllowedError('the personal account is not the configured one');
      }
      if (typeof refreshToken !== 'string') throw new SignInError('Microsoft returned no refresh token');
      const { preferred_username: signInName } = payload;
      return {
        alias: account.alias,
        type: account.type,
        identity: `${tenantId}.${payload.oid}`,
        signInName: typeof signInName === 'string' ? signInName : account.label,
        refreshToken,
      };
    },
  };
}
