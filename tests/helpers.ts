import { createHash, randomBytes, randomUUID } from 'node:crypto';
import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { exportJWK, generateKeyPair, SignJWT } from 'jose';
import type { SecretStore } from '../src/accounts/key-vault.js';
import { createApp } from '../src/app.js';
import { CLAUDE_CALLBACK, type Config } from '../src/config.js';
import type { PermissionRow } from '../src/microsoft/permissions.js';
import type { AccountTool } from '../src/tools.js';
import { MicrosoftLimit } from './sample-limit.js';
import { LockedStore } from './sample-store.js';

export const ORIGIN = 'https://cec.sample.test';
export const TENANT = '11111111-1111-4111-8111-111111111111';
export const WORK_CLIENT = '22222222-2222-4222-8222-222222222222';
export const OBJECT_ID = '33333333-3333-4333-8333-333333333333';
/** Microsoft's own fixed tenant for personal accounts: it issues their id_tokens. */
export const PERSONAL_TENANT = '9188040d-6c67-4c5b-b112-36a304b66dad';
export const PERSONAL_CLIENT = '44444444-4444-4444-8444-444444444444';
export const PERSONAL_OBJECT_ID = '00000000-0000-0000-5555-555555555555';
/** Each stands in for the address a person signs in with; no address is made up. */
export const WORK_NAME = 'sample work sign-in name';
export const PERSONAL_NAME = 'sample personal sign-in name';
export const GRAPH = 'https://graph.microsoft.com/v1.0';
/** What Microsoft's stub calls the message it makes. */
export const DRAFT_ID = 'sample-message-id-1';
/** What Microsoft's stub calls the event it makes. */
export const EVENT_ID = 'sample-event-id-1';
export const CIMD_URL = 'https://claude.ai/oauth/sample-client-metadata';

export const config: Config = {
  origin: ORIGIN,
  copyLabel: 'Standard copy',
  connectorTitle: 'Enhanced Connector for Microsoft 365',
  connectorScope:
    'This connector serves only the Microsoft accounts linked to it as "work" and "personal", and no other account.',
  accounts: [
    { alias: 'work', type: 'work', label: 'Work account', tenant: TENANT, clientId: WORK_CLIENT },
    {
      alias: 'personal',
      type: 'personal',
      label: 'Personal Microsoft account',
      tenant: 'consumers',
      clientId: PERSONAL_CLIENT,
      allowedObjectId: PERSONAL_OBJECT_ID,
    },
  ],
  sendEnabled: false,
  invitesEnabled: false,
  teamsEnabled: false,
  mailReadEnabled: false,
  approvalBoxEnabled: false,
  sharingLinksEnabled: false,
  approvalCardEnabled: false,
  approvalCardAssumed: false,
  filesEnabled: false,
  fileSavingEnabled: false,
  calendarEnabled: false,
  cancelEnabled: false,
  mailboxEnabled: false,
  teamsReadEnabled: false,
  contactsEnabled: false,
  tasksEnabled: false,
};

/**
 * The standard copy as it is: `personal` is for files alone. Each call gives accounts of its own, so a test
 * may change one while the app runs. In `config` above it is a second account like the first, for the tests about two.
 */
export const filesOnlyConfig = (): Config => ({
  ...config,
  accounts: config.accounts.map((account) => (account.alias === 'personal' ? { ...account, filesOnly: true } : { ...account })),
});

/** Made-up scopes: they prove the mechanism, not the register's real GP rows (T-A6 does that). */
export const samplePermissions: PermissionRow[] = [
  { id: 'GP-01', account: 'work', scope: 'openid' },
  { id: 'GP-02', account: 'work', scope: 'Sample.Work.One' },
  { id: 'GP-24', account: 'personal', scope: 'openid', forFiles: true },
  { id: 'GP-25', account: 'personal', scope: 'Sample.Personal.One', forFiles: true },
];

export const claudeMetadata = {
  client_id: CIMD_URL,
  client_name: 'Claude',
  redirect_uris: [CLAUDE_CALLBACK],
  grant_types: ['authorization_code', 'refresh_token'],
  response_types: ['code'],
  token_endpoint_auth_method: 'none',
};

const signing = await generateKeyPair('ES256', { extractable: true });
const signingKey = await exportJWK(signing.privateKey);
const microsoft = await generateKeyPair('RS256', { extractable: true });
const microsoftJwk = { ...(await exportJWK(microsoft.publicKey)), kid: 'sample-key', use: 'sig', alg: 'RS256' };

/** One outbound call, as Microsoft would see it. */
export interface OutboundCall {
  method: string;
  url: string;
  body: string;
  headers: Headers;
  /** Whether the app gave the call a time limit. */
  limited: boolean;
  /** By which the app can end the call. */
  signal?: AbortSignal | null;
  /** What was sent, when it was bytes and not text. */
  bytes?: Uint8Array;
  /** What the app does when the answer sends it on to another address. */
  redirect?: string;
  /** How many lines the locked copy of the audit log had by then. */
  lines?: number;
}

export interface Harness {
  app: Awaited<ReturnType<typeof createApp>>;
  /** Every outbound call the app made. */
  calls: OutboundCall[];
  /** Claims Microsoft's stub puts in the next id_token. */
  idToken: Record<string, unknown>;
  stateDir: string;
  /** The Key Vault stub: secret name to value. */
  vault: Map<string, string>;
  /** What the app asked of the Key Vault stub, in order: `get`, `set` or `delete`. */
  vaultCalls: string[];
  /** Where the app keeps its temporary copies of files. */
  tempDir: string;
  /** Microsoft's limits on requests to a mailbox, Teams and Planner. Every answer of Microsoft Graph comes through it. */
  limit: MicrosoftLimit;
  /** The locked copy of the audit log. Its calls are not among `calls`, which are those to Microsoft and Claude. */
  store: LockedStore;
  /** Changes what Microsoft Graph answers, whatever stands in for it. */
  amend?: (call: OutboundCall, answer: Response) => Promise<Response>;
}

export interface HarnessOptions {
  /** Another copy's accounts. The stubs answer for the sample work tenant and for personal accounts. */
  config?: Config;
  stateDir?: string;
  tempDir?: string;
  permissions?: readonly PermissionRow[];
  cimd?: () => Response;
  secrets?: SecretStore;
  /** The locked copy of the audit log, where a test has one from before. */
  store?: LockedStore;
  /** Test-only tools, besides the app's own: cec_list_accounts and those the switches below turn on. */
  tools?: readonly AccountTool[];
  auditRetentionYears?: number;
  /** Switches sending on, as CEC_SEND_ENABLED does. */
  sendEnabled?: boolean;
  /** Switches invites on, as CEC_INVITES_ENABLED does. */
  invitesEnabled?: boolean;
  /** Switches Teams messages on, as CEC_TEAMS_ENABLED does. */
  teamsEnabled?: boolean;
  /** Switches reading mail on, as CEC_MAIL_READ_ENABLED does. */
  mailReadEnabled?: boolean;
  /** Switches the approval box on, as CEC_APPROVAL_BOX_ENABLED does. */
  approvalBoxEnabled?: boolean;
  /** Switches sharing links on, as CEC_SHARING_LINKS_ENABLED does. */
  sharingLinksEnabled?: boolean;
  /** Switches the approval card on, as CEC_APPROVAL_CARD_ENABLED does. */
  approvalCardEnabled?: boolean;
  /** Takes every client as able to show a card, as CEC_APPROVAL_CARD_ASSUMED does. */
  approvalCardAssumed?: boolean;
  /** Switches the file tools on, as CEC_FILES_ENABLED does. */
  filesEnabled?: boolean;
  /** Switches the file tools for saving on alone, as CEC_FILE_SAVING_ENABLED does. */
  fileSavingEnabled?: boolean;
  /** Switches the calendar tools on, as CEC_CALENDAR_ENABLED does. */
  calendarEnabled?: boolean;
  /** Switches cancelling on, as CEC_CANCEL_ENABLED does. */
  cancelEnabled?: boolean;
  /** Switches the mailbox tools on, as CEC_MAILBOX_ENABLED does. */
  mailboxEnabled?: boolean;
  /** Switches reading Teams on, as CEC_TEAMS_READ_ENABLED does. */
  teamsReadEnabled?: boolean;
  /** Switches the contact tools on, as CEC_CONTACTS_ENABLED does. */
  contactsEnabled?: boolean;
  /** Switches the task tools on, as CEC_TASKS_ENABLED does. */
  tasksEnabled?: boolean;
  /** The name the work account signs in with, where a test needs one with a domain. */
  workName?: string;
  /** The same for the personal account. */
  personalName?: string;
  /** Microsoft's answer when the app renews a stored sign-in. Undefined gives the usual one. */
  renewal?: (call: OutboundCall) => Response | undefined | Promise<Response | undefined>;
  /** Microsoft Graph's answer. Undefined gives the usual one. */
  graph?: (call: OutboundCall) => Response | undefined;
  /** The answer of the addresses Microsoft keeps files at, outside Microsoft Graph. */
  fileHost?: (call: OutboundCall) => Response | undefined;
}

export async function harness(options: HarnessOptions = {}): Promise<Harness> {
  const calls: Harness['calls'] = [];
  const idToken: Record<string, unknown> = {};
  const stateDir = options.stateDir ?? mkdtempSync(join(tmpdir(), 'cec-state-'));
  // Of its own, because the app empties it when it starts, and other tests run at the same time.
  const tempDir = options.tempDir ?? join(mkdtempSync(join(tmpdir(), 'cec-temp-')), 'files');
  const limit = new MicrosoftLimit();
  const store = options.store ?? new LockedStore();
  const hooks: Pick<Harness, 'amend'> = {};
  const fetchStub: typeof fetch = async (input, init) => {
    const url = input instanceof Request ? input.url : String(input);
    const body = init?.body;
    const bytes = body instanceof Uint8Array ? Uint8Array.from(body) : body instanceof ReadableStream ? new Uint8Array(await new Response(body).arrayBuffer()) : undefined;
    const call: OutboundCall = {
      method: init?.method ?? 'GET',
      url,
      body: bytes ? '' : String(init?.body ?? ''),
      headers: new Headers(init?.headers),
      limited: init?.signal instanceof AbortSignal,
      signal: init?.signal,
      bytes,
      redirect: init?.redirect,
    };
    if (new URL(url).hostname.endsWith('.blob.core.windows.net')) return store.answer(call);
    call.lines = store.lines().length;
    calls.push(call);
    if (url === CIMD_URL) return options.cimd?.() ?? Response.json(claudeMetadata);
    if (url.startsWith(`${GRAPH}/`)) {
      const given = limit.take(call, () => {
        const answer = options.graph?.(call);
        if (answer) return answer;
        if (url === `${GRAPH}/me/messages`) return Response.json({ id: DRAFT_ID, isDraft: true }, { status: 201 });
        if (url === `${GRAPH}/me/messages/${DRAFT_ID}/send`) return new Response(null, { status: 202 });
        if (url === `${GRAPH}/me/events`) return Response.json({ id: EVENT_ID, isOrganizer: true }, { status: 201 });
        throw new Error(`Unexpected outbound call to ${url}`);
      });
      return hooks.amend ? hooks.amend(call, await given) : given;
    }
    const file = options.fileHost?.(call);
    if (file) return file;
    const [, authority, path] = /^https:\/\/login\.microsoftonline\.com\/([^/]+)\/(.+)$/.exec(url) ?? [];
    const isWork = authority === TENANT;
    if (!isWork && authority !== 'consumers') throw new Error(`Unexpected outbound call to ${url}`);
    if (path === 'discovery/v2.0/keys') return Response.json({ keys: [microsoftJwk] });
    if (path === 'oauth2/v2.0/token') {
      const form = new URLSearchParams(call.body);
      if (form.get('grant_type') === 'refresh_token') {
        const answer = await options.renewal?.(call);
        if (answer) return answer;
        return Response.json({
          token_type: 'Bearer',
          scope: form.get('scope'),
          expires_in: 3599,
          ext_expires_in: 3599,
          access_token: `sample-microsoft-mail-pass-${isWork ? 'work' : 'personal'}`,
          refresh_token: `${form.get('refresh_token')}-renewed`,
        });
      }
      const tid = isWork ? TENANT : PERSONAL_TENANT;
      const person = isWork
        ? { oid: OBJECT_ID, preferred_username: options.workName ?? WORK_NAME }
        : { oid: PERSONAL_OBJECT_ID, preferred_username: options.personalName ?? PERSONAL_NAME };
      const signed = await new SignJWT({ tid, ver: '2.0', ...person, ...idToken })
        .setProtectedHeader({ alg: 'RS256', kid: 'sample-key', typ: 'JWT' })
        .setIssuer(`https://login.microsoftonline.com/${tid}/v2.0`)
        .setAudience(isWork ? WORK_CLIENT : PERSONAL_CLIENT)
        .setSubject('sample-subject')
        .setIssuedAt()
        .setExpirationTime('1h')
        .sign(microsoft.privateKey);
      return Response.json({
        token_type: 'Bearer',
        scope: 'Sample.Work.One',
        expires_in: 3599,
        ext_expires_in: 3599,
        access_token: 'sample-microsoft-access-token',
        refresh_token: `sample-microsoft-refresh-token-${isWork ? 'work' : 'personal'}`,
        id_token: signed,
      });
    }
    throw new Error(`Unexpected outbound call to ${url}`);
  };
  const vault = new Map<string, string>();
  const vaultCalls: string[] = [];
  const app = await createApp({
    config: {
      ...(options.config ?? config),
      auditRetentionYears: options.auditRetentionYears,
      sendEnabled: options.sendEnabled ?? false,
      invitesEnabled: options.invitesEnabled ?? false,
      teamsEnabled: options.teamsEnabled ?? false,
      mailReadEnabled: options.mailReadEnabled ?? false,
      approvalBoxEnabled: options.approvalBoxEnabled ?? false,
      sharingLinksEnabled: options.sharingLinksEnabled ?? false,
      approvalCardEnabled: options.approvalCardEnabled ?? false,
      approvalCardAssumed: options.approvalCardAssumed ?? false,
      filesEnabled: options.filesEnabled ?? false,
      fileSavingEnabled: options.fileSavingEnabled ?? false,
      calendarEnabled: options.calendarEnabled ?? false,
      cancelEnabled: options.cancelEnabled ?? false,
      mailboxEnabled: options.mailboxEnabled ?? false,
      teamsReadEnabled: options.teamsReadEnabled ?? false,
      contactsEnabled: options.contactsEnabled ?? false,
      tasksEnabled: options.tasksEnabled ?? false,
    },
    tools: options.tools ?? [],
    signingKey,
    stateDir,
    tempDir,
    permissions: options.permissions ?? samplePermissions,
    fetch: fetchStub,
    clientAssertion: async () => 'sample-client-assertion',
    auditCopyPass: () => store.pass(),
    secrets: options.secrets ?? {
      get: async (name) => {
        vaultCalls.push('get');
        const value = vault.get(name);
        if (value === undefined) throw new Error('sample vault failure');
        return value;
      },
      set: async (name, value) => {
        vaultCalls.push('set');
        vault.set(name, value);
      },
      delete: async (name) => {
        vaultCalls.push('delete');
        vault.delete(name);
      },
    },
  });
  return Object.assign(hooks, { app, calls, idToken, stateDir, vault, vaultCalls, tempDir, limit, store });
}

export function pkce() {
  const verifier = randomBytes(32).toString('base64url');
  return { verifier, challenge: createHash('sha256').update(verifier).digest('base64url') };
}

export const get = async (h: Harness, path: string, headers: Record<string, string> = {}) =>
  h.app.request(path.startsWith('http') ? path : `${ORIGIN}${path}`, { headers });

export const postForm = async (
  h: Harness,
  path: string,
  form: Record<string, string>,
  headers: Record<string, string> = {},
) =>
  h.app.request(`${ORIGIN}${path}`, {
    method: 'POST',
    headers: {
      'content-type': 'application/x-www-form-urlencoded',
      // What a browser adds to a form on our own page. Claude's server, which posts to /oauth, sends none.
      ...(path.startsWith('/oauth/') ? {} : { 'sec-fetch-site': 'same-origin' }),
      ...headers,
    },
    body: new URLSearchParams(form).toString(),
  });

export const register = async (h: Harness, metadata: Record<string, unknown> = {}) =>
  h.app.request(`${ORIGIN}/oauth/register`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ client_name: 'Claude', redirect_uris: [CLAUDE_CALLBACK], ...metadata }),
  });

/** Reads a JSON body; an answer that is not JSON gives {} so the test's own expectation fails. */
const json = async <T>(response: Response) => (await response.json().catch(() => ({}))) as T;

export async function registeredClientId(h: Harness): Promise<string> {
  return (await json<{ client_id?: string }>(await register(h))).client_id ?? 'not-registered';
}

export function authorizePath(params: Record<string, string | undefined>): string {
  const all: Record<string, string | undefined> = {
    response_type: 'code',
    redirect_uri: CLAUDE_CALLBACK,
    code_challenge_method: 'S256',
    resource: `${ORIGIN}/mcp`,
    state: 'claude-state',
    ...params,
  };
  const query = new URLSearchParams();
  for (const [key, value] of Object.entries(all)) if (value !== undefined) query.set(key, value);
  return `/oauth/authorize?${query}`;
}

export const cookieFrom = (response: Response) => (response.headers.get('set-cookie') ?? '').split(';')[0] ?? '';

export const locationOf = (response: Response) => new URL(response.headers.get('location') ?? 'about:blank');

/** Opens the consent page and picks the account; stops where the browser would go to Microsoft. */
export async function startSignIn(h: Harness, clientId: string, challenge: string) {
  const consent = await get(h, authorizePath({ client_id: clientId, code_challenge: challenge }));
  const start = await postForm(h, '/connect/sign-in', { alias: 'work' }, { cookie: cookieFrom(consent) });
  const microsoftUrl = locationOf(start);
  h.idToken.nonce = microsoftUrl.searchParams.get('nonce');
  return { cookie: cookieFrom(start), microsoftUrl, state: microsoftUrl.searchParams.get('state') ?? '' };
}

/** The whole sign-in, up to the code Claude receives. */
export async function signIn(h: Harness, clientId: string) {
  const { verifier, challenge } = pkce();
  const { cookie, state } = await startSignIn(h, clientId, challenge);
  const query = new URLSearchParams({ code: 'sample-code', state });
  const location = locationOf(await get(h, `/microsoft/callback?${query}`, { cookie }));
  return { verifier, location, code: location.searchParams.get('code') ?? '' };
}

export interface TokenBody {
  access_token: string;
  refresh_token: string;
  expires_in: number;
  token_type: string;
}

export const redeem = async (h: Harness, clientId: string, code: string, verifier: string) =>
  postForm(h, '/oauth/token', {
    grant_type: 'authorization_code',
    client_id: clientId,
    redirect_uri: CLAUDE_CALLBACK,
    code,
    code_verifier: verifier,
  });

export async function connectedClient(h: Harness, clientId?: string) {
  const id = clientId ?? (await registeredClientId(h));
  const { code, verifier } = await signIn(h, id);
  const response = await redeem(h, id, code, verifier);
  return { clientId: id, status: response.status, tokens: await json<TokenBody>(response) };
}

export const refresh = async (h: Harness, clientId: string, token: string) =>
  postForm(h, '/oauth/token', { grant_type: 'refresh_token', client_id: clientId, refresh_token: token });

export const mcp = async (h: Harness, method: string, params: unknown, token?: string) =>
  h.app.request(`${ORIGIN}/mcp`, {
    method: 'POST',
    headers: {
      'content-type': 'application/json',
      accept: 'application/json, text/event-stream',
      ...(token ? { authorization: `Bearer ${token}` } : {}),
    },
    body: JSON.stringify({ jsonrpc: '2.0', id: randomUUID(), method, params }),
  });

export const initializeParams = {
  protocolVersion: '2025-11-25',
  capabilities: {},
  clientInfo: { name: 'sample-client', version: '1.0.0' },
};
