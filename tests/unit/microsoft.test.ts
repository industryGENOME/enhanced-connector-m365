import { afterEach, expect, test, vi } from 'vitest';
import type { Account } from '../../src/config.js';
import { PERMISSION_ROWS, type PermissionRow } from '../../src/microsoft/permissions.js';
import { microsoftAuthorizeUrl } from '../../src/microsoft/sign-in.js';
import {
  config,
  get,
  harness,
  ORIGIN,
  pkce,
  registeredClientId,
  samplePermissions,
  signIn,
  startSignIn,
  TENANT,
  WORK_CLIENT,
} from '../helpers.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const work = config.accounts[0] as Account;
const personal: Account = {
  alias: 'personal',
  type: 'personal',
  label: 'Personal Microsoft account',
  tenant: 'consumers',
  clientId: 'sample-personal-client',
};
const requested = (account: Account, rows: readonly PermissionRow[]) => {
  const url = microsoftAuthorizeUrl(ORIGIN, account, rows, { state: 's', nonce: 'n', codeChallenge: 'c' });
  return (url.searchParams.get('scope') ?? '').split(' ');
};
const ids = (from: number, to: number) =>
  Array.from({ length: to - from + 1 }, (_, i) => `GP-${String(from + i).padStart(2, '0')}`);

/**
 * The scope of each GP row, copied from the register's table ("Graph permissions by account", AD-06) and
 * not from src/microsoft/permissions.ts, or T-A6 could not catch a wrong scope there.
 */
const REGISTER: Record<string, string> = {
  'GP-01': 'openid',
  'GP-02': 'profile',
  'GP-03': 'offline_access',
  'GP-04': 'email',
  'GP-05': 'User.Read',
  'GP-06': 'User.ReadBasic.All',
  'GP-07': 'Mail.ReadWrite',
  'GP-08': 'Mail.Send',
  'GP-09': 'MailboxSettings.ReadWrite',
  'GP-10': 'Contacts.ReadWrite',
  'GP-11': 'Calendars.ReadWrite',
  'GP-12': 'Calendars.Read.Shared',
  'GP-13': 'Files.ReadWrite.All',
  'GP-14': 'Sites.Read.All',
  'GP-15': 'Tasks.ReadWrite',
  'GP-16': 'Tasks.ReadWrite.Shared',
  'GP-17': 'GroupMember.Read.All',
  'GP-18': 'Team.ReadBasic.All',
  'GP-19': 'Channel.ReadBasic.All',
  'GP-20': 'ChannelMessage.Read.All',
  'GP-21': 'ChannelMessage.Send',
  'GP-22': 'Chat.ReadWrite',
  'GP-23': 'Chat.Create',
  'GP-24': 'openid',
  'GP-25': 'profile',
  'GP-26': 'offline_access',
  'GP-27': 'email',
  'GP-28': 'User.Read',
  'GP-29': 'Mail.ReadWrite',
  'GP-30': 'Mail.Send',
  'GP-31': 'MailboxSettings.ReadWrite',
  'GP-32': 'Contacts.ReadWrite',
  'GP-33': 'Calendars.ReadWrite',
  'GP-34': 'Files.ReadWrite',
  'GP-35': 'Tasks.ReadWrite',
};

test('T-A6: a work sign-in asks for exactly GP-01 to GP-23 and that of a personal account not for files alone for exactly GP-24 to GP-35', () => {
  const missing = PERMISSION_ROWS.filter((row) => !row.scope).map((row) => row.id);
  expect(missing, 'GP rows with no Microsoft scope supplied').toEqual([]);
  expect(Object.keys(REGISTER).sort()).toEqual(ids(1, 35));
  for (const [account, rows] of [
    [work, ids(1, 23)],
    [personal, ids(24, 35)],
  ] as const) {
    expect(requested(account, PERMISSION_ROWS).sort()).toEqual(rows.map((id) => REGISTER[id]).sort());
  }
});

test('A5: a sign-in asks for the scopes of its own account type and nothing else', () => {
  expect(requested(work, samplePermissions)).toEqual(['openid', 'Sample.Work.One']);
  expect(requested(personal, samplePermissions)).toEqual(['openid', 'Sample.Personal.One']);
});

test('A5: a sign-in refuses, before any Microsoft call, while any of its GP rows is missing', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const rows = samplePermissions.map((row) => (row.id === 'GP-02' ? { ...row, scope: null } : row));
  expect(() => requested(work, rows)).toThrow(/GP-02/);
  const h = await harness({ permissions: rows });
  const { microsoftUrl } = await startSignIn(h, await registeredClientId(h), pkce().challenge);
  expect(microsoftUrl.href).toBe('about:blank');
  expect(h.calls).toEqual([]);
});

test('A5: the browser goes to the account’s own tenant and registration, with PKCE', async () => {
  const h = await harness();
  const { microsoftUrl } = await startSignIn(h, await registeredClientId(h), pkce().challenge);
  expect(microsoftUrl.origin + microsoftUrl.pathname).toBe(
    `https://login.microsoftonline.com/${TENANT}/oauth2/v2.0/authorize`,
  );
  expect(Object.fromEntries(microsoftUrl.searchParams)).toMatchObject({
    client_id: WORK_CLIENT,
    response_type: 'code',
    redirect_uri: `${ORIGIN}/microsoft/callback`,
    code_challenge_method: 'S256',
  });
});

test('A5: the code is redeemed with the managed identity assertion and never a client secret', async () => {
  const h = await harness();
  const { code, location } = await signIn(h, await registeredClientId(h));
  expect(code).not.toBe('');
  expect(location.searchParams.get('state')).toBe('claude-state');
  expect(location.searchParams.get('iss')).toBe(ORIGIN);
  const form = new URLSearchParams(h.calls.find((call) => call.url.endsWith('/oauth2/v2.0/token'))?.body);
  expect(form.get('client_assertion')).toBe('sample-client-assertion');
  expect(form.get('client_assertion_type')).toBe('urn:ietf:params:oauth:client-assertion-type:jwt-bearer');
  expect(form.has('client_secret')).toBe(false);
});

test('A5: another tenant, a replayed id_token or another browser yields no code', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const callback = (state: string) => `/microsoft/callback?${new URLSearchParams({ code: 'sample-code', state })}`;
  const h = await harness();
  const client = await registeredClientId(h);

  const tenant = await startSignIn(h, client, pkce().challenge);
  h.idToken.tid = '99999999-9999-4999-8999-999999999999';
  const wrongTenant = await get(h, callback(tenant.state), { cookie: tenant.cookie });
  delete h.idToken.tid;

  const nonce = await startSignIn(h, client, pkce().challenge);
  h.idToken.nonce = 'someone-elses';
  const wrongNonce = await get(h, callback(nonce.state), { cookie: nonce.cookie });

  const browser = await startSignIn(h, client, pkce().challenge);
  const noCookie = await get(h, callback(browser.state));
  const wrongState = await get(h, callback('made-up'), { cookie: browser.cookie });

  for (const [response, heading] of [
    [wrongTenant, "Sign-in didn't finish"],
    [wrongNonce, "Sign-in didn't finish"],
    [wrongState, "Sign-in didn't finish"],
    [noCookie, "This request can't be used"],
  ] as const) {
    expect(response.status).toBe(400);
    expect(response.headers.get('location')).toBeNull();
    expect(await response.text()).toContain(`<h1>${heading}</h1>`);
  }
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/sample-microsoft|sample-code|eyJ/);
});

test('A5: cancelling on Microsoft’s page shows the signed-off page and yields no code', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const h = await harness();
  const { cookie, state } = await startSignIn(h, await registeredClientId(h), pkce().challenge);
  const query = new URLSearchParams({ error: 'access_denied', error_description: '<b>sample</b>', state });
  const response = await get(h, `/microsoft/callback?${query}`, { cookie });
  expect(response.headers.get('location')).toBeNull();
  const html = await response.text();
  expect(html).toContain("Sign-in didn't finish");
  expect(html).not.toContain('sample</b>');
});
