import { afterEach, expect, test, vi } from 'vitest';
import { CLAUDE_CALLBACK } from '../../src/config.js';
import {
  authorizePath,
  cookieFrom,
  get,
  harness,
  locationOf,
  pkce,
  postForm,
  redeem,
  register,
  registeredClientId,
  signIn,
  startSignIn,
} from '../helpers.js';

afterEach(() => {
  vi.useRealTimers();
});

test('T-A3: an authorization request without S256 PKCE is refused', async () => {
  const h = await harness();
  const client_id = await registeredClientId(h);
  const { challenge } = pkce();
  for (const bad of [
    { code_challenge: undefined },
    { code_challenge: challenge, code_challenge_method: 'plain' },
    { code_challenge: challenge, code_challenge_method: undefined },
    { code_challenge: 'too-short' },
  ]) {
    const response = await get(h, authorizePath({ client_id, ...bad }));
    expect(response.status).toBe(302);
    const location = locationOf(response);
    expect(location.origin + location.pathname).toBe(CLAUDE_CALLBACK);
    expect(location.searchParams.get('error')).toBe('invalid_request');
    expect(location.searchParams.get('state')).toBe('claude-state');
    expect(location.searchParams.has('code')).toBe(false);
    expect(cookieFrom(response)).toBe('');
  }
});

test('T-A3: any redirect other than the claude.ai callback is refused, without redirecting there', async () => {
  const h = await harness();
  const client_id = await registeredClientId(h);
  for (const redirect_uri of [
    'https://attacker.sample.test/callback',
    `${CLAUDE_CALLBACK}/`,
    `${CLAUDE_CALLBACK}?next=x`,
    'http://claude.ai/api/mcp/auth_callback',
    'https://claude.com/api/mcp/auth_callback',
    'http://localhost:6274/callback',
    undefined,
  ]) {
    const response = await get(h, authorizePath({ client_id, code_challenge: pkce().challenge, redirect_uri }));
    expect(response.status).toBe(400);
    expect(response.headers.get('location')).toBeNull();
  }
});

test('T-A8: an expired or invalid request gets the page with the AD-36 wording exactly', async () => {
  const h = await harness();
  const client_id = await registeredClientId(h);
  const { cookie, state } = await startSignIn(h, client_id, pkce().challenge);
  const invalid = await get(h, authorizePath({ client_id: 'made-up', code_challenge: pkce().challenge }));
  vi.useFakeTimers({ toFake: ['Date'] });
  vi.setSystemTime(Date.now() + 601 * 1000);
  const expired = [
    await get(h, '/connect', { cookie }),
    await postForm(h, '/connect/sign-in', { alias: 'work' }, { cookie }),
    await get(h, `/microsoft/callback?${new URLSearchParams({ code: 'sample-code', state })}`, { cookie }),
  ];
  for (const response of [invalid, ...expired]) {
    expect(response.status).toBe(400);
    expect(response.headers.get('location')).toBeNull();
    // As a reader sees it: the page may write an apostrophe as its HTML code.
    const html = (await response.text()).replaceAll('&#39;', "'");
    expect(/<title>(.*)<\/title>/.exec(html)?.[1]).toBe("This request can't be used");
    expect(/<main><div class="card">([\s\S]*)<\/div><\/main>/.exec(html)?.[1]?.trim()).toBe(
      "<h1>This request can't be used</h1>\n" +
        "<p>It has expired, or it didn't come from Claude in the expected form. No account was linked. " +
        'Return to Claude and press Connect to try again.</p>',
    );
  }
  expect(h.calls).toEqual([]);
});

test('A2: registration refuses any other redirect and any client secret', async () => {
  const h = await harness();
  const other = await register(h, { redirect_uris: [CLAUDE_CALLBACK, 'https://attacker.sample.test/callback'] });
  expect(other.status).toBe(400);
  expect(await other.json()).toMatchObject({ error: 'invalid_redirect_uri' });
  const secret = await register(h, { token_endpoint_auth_method: 'client_secret_post' });
  expect(secret.status).toBe(400);
  expect(await secret.json()).toMatchObject({ error: 'invalid_client_metadata' });
});

test('A2: an unknown client, another resource or another response type is refused', async () => {
  const h = await harness();
  const client_id = await registeredClientId(h);
  const code_challenge = pkce().challenge;
  const errorOf = async (params: Record<string, string>) =>
    locationOf(await get(h, authorizePath({ client_id, code_challenge, ...params }))).searchParams.get('error');
  expect((await get(h, authorizePath({ client_id: 'made-up', code_challenge }))).status).toBe(400);
  expect(await errorOf({ resource: 'https://other.sample.test/mcp' })).toBe('invalid_target');
  expect(await errorOf({ response_type: 'token' })).toBe('unsupported_response_type');
});

test('A2: a code works once, only for its client and only with the right verifier', async () => {
  const h = await harness();
  const client = await registeredClientId(h);

  const wrong = await signIn(h, client);
  expect((await redeem(h, client, wrong.code, pkce().verifier)).status).toBe(400);

  const other = await signIn(h, client);
  expect((await redeem(h, 'made-up', other.code, other.verifier)).status).toBe(400);

  const good = await signIn(h, client);
  expect((await redeem(h, client, good.code, good.verifier)).status).toBe(200);
  const again = await redeem(h, client, good.code, good.verifier);
  expect(again.status).toBe(400);
  expect(await again.json()).toMatchObject({ error: 'invalid_grant' });
});

test('A3: the consent page shows the redirect host, the account and its fixed name', async () => {
  const h = await harness();
  const client_id = await registeredClientId(h);
  const page = await get(h, authorizePath({ client_id, code_challenge: pkce().challenge }));
  expect(page.status).toBe(200);
  const html = await page.text();
  expect(html).toContain('Claude is asking to connect. When you finish, you return to <strong>claude.ai</strong>.');
  expect(html).toContain('Link a Microsoft account');
  expect(html).toContain('Work account');
  expect(html).toContain('Name in Claude: work');
  expect(html).toContain('Enhanced Connector for Microsoft 365 <span>· Standard copy</span>');
  expect(page.headers.get('content-security-policy')).toContain("frame-ancestors 'none'");
  const cookie = page.headers.get('set-cookie') ?? '';
  expect(cookie).toMatch(/^__Host-/);
  for (const attribute of ['HttpOnly', 'Secure', 'SameSite=Lax', 'Path=/']) expect(cookie).toContain(attribute);
});

test('A3: cancelling shows the signed-off page and links nothing', async () => {
  const h = await harness();
  const client_id = await registeredClientId(h);
  const consent = await get(h, authorizePath({ client_id, code_challenge: pkce().challenge }));
  const page = await get(h, '/connect/cancel', { cookie: cookieFrom(consent) });
  const html = await page.text();
  expect(html).toContain("Sign-in didn't finish");
  expect(html).toContain('No account was linked. Return to Claude and press Connect to try again.');
  expect(h.calls).toEqual([]);
});

test('A3: the account step refuses unless the consent page was opened in this browser', async () => {
  const h = await harness();
  const response = await postForm(h, '/connect/sign-in', { alias: 'work' });
  expect(response.status).toBe(400);
});
