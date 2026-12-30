import { createHash, randomBytes } from 'node:crypto';
import { Hono, type Context } from 'hono';
import { getCookie, setCookie } from 'hono/cookie';
import type { BrowserSession } from '../accounts/session.js';
import { signaturePathOf } from '../accounts/signature-routes.js';
import type { AccountStore, SignedInAccount } from '../accounts/store.js';
import { CLAUDE_CALLBACK, CONNECTOR_NAME, type Account, type Config } from '../config.js';
import { isRequestLink, type Requests } from '../guardrails/requests.js';
import type { PermissionRow } from '../microsoft/permissions.js';
import {
  AccountNotAllowedError,
  microsoftAuthorizeUrl,
  SignInError,
  type MicrosoftClient,
} from '../microsoft/sign-in.js';
import { chooseAccountPage, notFinishedPage, refusedRequestPage, wrongAccountPage } from '../pages.js';
import { requestGonePage } from '../request-page.js';
import { isKnownClient, registerClient } from './clients.js';
import type { Signer } from './signer.js';
import type { TokenIssuer } from './tokens.js';

const COOKIE = '__Host-cec-sign-in';
const SIGN_IN_SECONDS = 600;
/** As written into the sign-in cookie, so the cookie stays under the 4 KB a browser stores. */
const MAX_PARAMETER_BYTES = 1024;

/** What started the sign-in, plus the Microsoft step once an account is chosen. */
interface SignInState {
  /** Claude's request, checked. Absent when the person came from the Linked accounts page. */
  claude?: { clientId: string; codeChallenge: string; state?: string | undefined } | undefined;
  microsoft?: { alias: string; state: string; nonce: string; verifier: string } | undefined;
  /** The account whose signature page the person opened without being signed in. Its name, never an address. */
  signatureOf?: string;
  /** What the address of an approval page ends with, where the person opened it without being signed in. */
  approval?: string;
}

export interface OAuthDeps {
  config: Config;
  resource: string;
  signer: Signer;
  tokens: TokenIssuer;
  microsoft: MicrosoftClient;
  permissions: readonly PermissionRow[];
  fetch: typeof fetch;
  accounts: AccountStore;
  session: BrowserSession;
  /** Only on a copy with the card, where a sign-in can lead back to the approval page. */
  requests?: Requests;
}

const random = () => randomBytes(32).toString('base64url');

export function oauthRoutes(deps: OAuthDeps): Hono {
  const { config, resource, signer, tokens, accounts, session, requests } = deps;
  const app = new Hono();

  // ── Discovery ──────────────────────────────────────────────────────────────

  const resourceMetadata = (c: Context) =>
    c.json({
      resource,
      resource_name: CONNECTOR_NAME,
      authorization_servers: [config.origin],
      bearer_methods_supported: ['header'],
    });
  app.get('/.well-known/oauth-protected-resource/mcp', resourceMetadata);
  app.get('/.well-known/oauth-protected-resource', resourceMetadata);

  app.get('/.well-known/oauth-authorization-server', (c) =>
    c.json({
      issuer: config.origin,
      authorization_endpoint: `${config.origin}/oauth/authorize`,
      token_endpoint: `${config.origin}/oauth/token`,
      registration_endpoint: `${config.origin}/oauth/register`,
      response_types_supported: ['code'],
      response_modes_supported: ['query'],
      grant_types_supported: ['authorization_code', 'refresh_token'],
      code_challenge_methods_supported: ['S256'],
      token_endpoint_auth_methods_supported: ['none'],
      client_id_metadata_document_supported: true,
      authorization_response_iss_parameter_supported: true,
    }),
  );

  app.post('/oauth/register', async (c) => {
    const result = await registerClient(signer, await c.req.json().catch(() => undefined));
    return result.ok
      ? c.json(result.client, 201)
      : c.json({ error: result.error, error_description: result.description }, 400);
  });

  // ── Consent and the Microsoft sign-in ──────────────────────────────────────

  // The state lives in a signed cookie, so a request nobody has signed in for stores nothing, and only
  // the browser that saw the consent page can finish the sign-in.
  const saveState = async (c: Context, state: SignInState) =>
    setCookie(c, COOKIE, await signer.sign('sign-in', { state }, SIGN_IN_SECONDS), {
      path: '/',
      httpOnly: true,
      secure: true,
      sameSite: 'Lax',
      maxAge: SIGN_IN_SECONDS,
    });
  const readState = async (c: Context) =>
    (await signer.verify('sign-in', getCookie(c, COOKIE) ?? ''))?.state as SignInState | undefined;

  const showChoice = async (c: Context, { claude }: SignInState) => {
    const person = await session.personOf(c);
    const linked = person ? accounts.list(person).map((account) => account.alias) : [];
    return c.html(chooseAccountPage(config, claude && new URL(CLAUDE_CALLBACK).host, linked));
  };
  const refuseRequest = (c: Context) => c.html(refusedRequestPage(config.copyLabel), 400);
  const notFinished = (c: Context, reason: string) => {
    console.error(`Sign-in did not finish: ${reason}`);
    return c.html(notFinishedPage(config.copyLabel, true), 400);
  };

  const returnToClaude = (c: Context, claudeState: string | undefined, result: Record<string, string>) => {
    const url = new URL(CLAUDE_CALLBACK);
    for (const [name, value] of Object.entries(result)) url.searchParams.set(name, value);
    if (claudeState !== undefined) url.searchParams.set('state', claudeState);
    url.searchParams.set('iss', config.origin);
    return c.redirect(url.toString(), 302);
  };

  app.get('/oauth/authorize', async (c) => {
    const query = c.req.query();
    const { client_id: clientId, code_challenge: codeChallenge, state: claudeState } = query;
    const tooLong = Object.values(query).some((value) => Buffer.byteLength(JSON.stringify(value ?? '')) > MAX_PARAMETER_BYTES);
    if (tooLong || !clientId || query.redirect_uri !== CLAUDE_CALLBACK) return refuseRequest(c);
    if (!(await isKnownClient(signer, deps.fetch, clientId))) return refuseRequest(c);

    const refuse = (error: string) => returnToClaude(c, claudeState, { error });
    if (query.response_type !== 'code') return refuse('unsupported_response_type');
    if (query.code_challenge_method !== 'S256' || !/^[\w-]{43}$/.test(codeChallenge ?? '')) {
      return refuse('invalid_request');
    }
    if (query.resource !== undefined && query.resource !== resource) return refuse('invalid_target');

    const state = { claude: { clientId, codeChallenge: codeChallenge as string, state: claudeState } };
    await saveState(c, state);
    return showChoice(c, state);
  });

  const goToMicrosoft = async (c: Context, state: SignInState, account: Account) => {
    const microsoft = { alias: account.alias, state: random(), nonce: random(), verifier: random() };
    let url: URL;
    try {
      url = microsoftAuthorizeUrl(config.origin, account, deps.permissions, {
        state: microsoft.state,
        nonce: microsoft.nonce,
        codeChallenge: createHash('sha256').update(microsoft.verifier).digest('base64url'),
      });
    } catch (error) {
      if (error instanceof SignInError) return notFinished(c, error.message);
      throw error;
    }
    await saveState(c, { ...state, microsoft });
    return c.redirect(url.toString(), 303);
  };

  /** The choice of an account. It is skipped for an approval that waits: that is for one account alone. */
  const chooseOrGo = (c: Context, state: SignInState) => {
    const alias = state.approval === undefined ? undefined : requests?.aliasOfWaiting(state.approval);
    const account = alias === undefined ? undefined : config.accounts.find((candidate) => candidate.alias === alias);
    return account ? goToMicrosoft(c, state, account) : showChoice(c, state);
  };

  app.get('/accounts/link', async (c) => {
    const approval = c.req.query('approval');
    if (requests && isRequestLink(approval)) {
      await saveState(c, { approval });
      return chooseOrGo(c, { approval });
    }
    const wanted = c.req.query('signature') ?? '';
    await saveState(c, signaturePathOf(config, wanted) ? { signatureOf: wanted } : {});
    return showChoice(c, {});
  });

  app.get('/connect', async (c) => {
    const state = await readState(c);
    return state ? chooseOrGo(c, state) : refuseRequest(c);
  });

  app.get('/connect/cancel', async (c) => c.html(notFinishedPage(config.copyLabel, Boolean(await readState(c)))));

  app.post('/connect/sign-in', async (c) => {
    const state = await readState(c);
    const { alias } = await c.req.parseBody();
    const account = config.accounts.find((candidate) => candidate.alias === alias);
    if (!state || !account) return refuseRequest(c);
    return goToMicrosoft(c, state, account);
  });

  app.get('/microsoft/callback', async (c) => {
    const saved = await readState(c);
    const { state, code } = c.req.query();
    // Nothing is left of the request: it expired on Microsoft's page, or never came here.
    if (!saved) return refuseRequest(c);
    if (!saved.microsoft || state !== saved.microsoft.state) {
      return notFinished(c, 'the answer does not match a sign-in started in this browser');
    }
    const { alias, nonce, verifier } = saved.microsoft;
    const account = config.accounts.find((candidate) => candidate.alias === alias);
    if (!account || !code) return notFinished(c, 'Microsoft sent no code');

    let signIn: SignedInAccount;
    try {
      signIn = await deps.microsoft.redeem(account, code, verifier, nonce);
    } catch (error) {
      if (error instanceof AccountNotAllowedError) return c.html(wrongAccountPage(config.copyLabel), 403);
      // Only our own reasons are logged; anything else could carry Microsoft's text.
      return notFinished(c, error instanceof SignInError ? error.message : 'Microsoft could not be reached');
    }
    const { claude } = saved;
    let person: string | undefined;
    try {
      person = await accounts.link(await session.personOf(c), signIn, claude !== undefined);
    } catch {
      // The cause is left out of the log: the call that failed carried the token.
      return notFinished(c, 'the sign-in could not be stored');
    }
    // Nobody Claude reaches has this account, so it can only be linked from Connect, as this page says.
    if (!person) return refuseRequest(c);
    // Drops the Microsoft step, so this answer cannot be used a second time.
    await saveState(c, { claude });
    await session.open(c, person);
    if (!claude) {
      const { approval } = saved;
      if (requests && isRequestLink(approval)) {
        // Only to this very person's own, which tells what became of it where it has ended. Anything else gets the page of
        // one that is not there.
        return requests.byLink(person, approval) ? c.redirect(`/approvals/${approval}`, 303) : c.html(requestGonePage(config.copyLabel), 404);
      }
      // Only to the signature page of an account that is this person's own.
      const own = accounts.list(person).find((linked) => linked.alias === saved.signatureOf);
      return c.redirect((own && signaturePathOf(config, own.alias)) ?? '/accounts', 303);
    }
    const { clientId, codeChallenge } = claude;
    return returnToClaude(c, claude.state, { code: tokens.issueCode({ clientId, codeChallenge, subject: person }) });
  });

  // ── Tokens ─────────────────────────────────────────────────────────────────

  app.post('/oauth/token', async (c) => {
    const form = await c.req.parseBody();
    const field = (name: string) => (typeof form[name] === 'string' ? form[name] : '');
    const clientId = field('client_id');
    const refuse = (error: string) => c.json({ error }, 400);
    if (field('resource') && field('resource') !== resource) return refuse('invalid_target');

    if (field('grant_type') === 'authorization_code') {
      if (field('redirect_uri') !== CLAUDE_CALLBACK) return refuse('invalid_grant');
      const issued = await tokens.redeemCode(field('code'), clientId, field('code_verifier'));
      return issued ? c.json(issued) : refuse('invalid_grant');
    }
    if (field('grant_type') === 'refresh_token') {
      const issued = await tokens.refresh(field('refresh_token'), clientId);
      return issued ? c.json(issued) : refuse('invalid_grant');
    }
    return refuse('unsupported_grant_type');
  });

  return app;
}
