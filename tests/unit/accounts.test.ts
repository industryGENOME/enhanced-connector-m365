import { afterEach, expect, test, vi } from 'vitest';
import { connectClaude, linkAccount, listAccounts, openBrowser, writtenState } from '../browser.js';
import {
  authorizePath,
  get,
  harness,
  mcp,
  PERSONAL_NAME,
  pkce,
  postForm,
  registeredClientId,
  WORK_NAME,
} from '../helpers.js';

afterEach(() => {
  vi.restoreAllMocks();
  vi.useRealTimers();
});

/** Both accounts linked by one person, with Claude connected. */
async function linkedPair() {
  const h = await harness();
  const browser = openBrowser(h);
  const claudeToken = await connectClaude(h, browser, 'work');
  await linkAccount(h, browser, 'personal');
  return { h, browser, claudeToken };
}

test('T-B2: the personal registration refuses any personal account other than the configured one', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const h = await harness();
  const browser = openBrowser(h);
  h.idToken.oid = '00000000-0000-0000-7777-777777777777';
  const refused = await linkAccount(h, browser, 'personal');
  expect(refused.status).toBe(403);
  expect(refused.headers.get('location')).toBeNull();
  const html = (await refused.text()).replaceAll('&#39;', "'");
  expect(html).toContain("<h1>This account can't be linked</h1>");
  expect(html).toContain(
    'The personal Microsoft account you signed in with is not the one set up for this connector. No account was linked.',
  );
  expect(html).toContain('Try another account');
  expect(html).toContain('Back to linked accounts');
  expect(h.vault.size).toBe(0);
  expect(writtenState(h)).toBe('');
  // It opens nothing either: the Linked accounts page still asks for a sign-in.
  expect((await browser.get('/accounts')).headers.get('location')).toBe('/accounts/link');

  delete h.idToken.oid;
  expect(await listAccounts(h, await connectClaude(h, browser, 'personal'))).toContain('personal · sample personal sign-in name · personal account');
  expect(h.vault.size).toBe(1);
});

test('T-B6: no tool or prompt can change a read-only switch; only the Linked accounts page can', async () => {
  const { h, browser, claudeToken } = await linkedPair();
  const before = await listAccounts(h, claudeToken);
  expect(before).toContain('work · sample work sign-in name · work account · read-only on');

  // Everything Claude has: its token, the tools, and prompts (there are none).
  const off = { alias: 'work', readOnly: 'off' };
  for (const [header, value] of [
    ['authorization', `Bearer ${claudeToken}`],
    ['cookie', `__Host-cec-accounts=${claudeToken}`],
    ['cookie', `__Host-cec-sign-in=${claudeToken}`],
  ] as const) {
    const response = await postForm(h, '/accounts/read-only', off, { [header]: value });
    expect(response.headers.get('location')).toBe('/accounts/link');
  }
  await listAccounts(h, claudeToken, { alias: 'work', read_only: false, readOnly: 'off' });
  for (const [method, params] of [
    ['tools/call', { name: 'cec_set_read_only', arguments: off }],
    ['prompts/list', {}],
    ['prompts/get', { name: 'cec_set_read_only' }],
  ] as const) {
    expect(await (await mcp(h, method, params, claudeToken)).json()).toHaveProperty('error');
  }
  expect(await listAccounts(h, claudeToken)).toBe(before);

  // The page, in the browser of the person who linked the account.
  expect((await browser.post('/accounts/read-only', off)).headers.get('location')).toBe('/accounts');
  expect(await listAccounts(h, claudeToken)).toContain('work · sample work sign-in name · work account · read-only off');
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'on' });
  expect(await listAccounts(h, claudeToken)).toBe(before);
});

test('B2: another site cannot press a button on the page for the person', async () => {
  const { h, browser, claudeToken } = await linkedPair();
  const before = await listAccounts(h, claudeToken);
  for (const from of [
    { 'sec-fetch-site': 'cross-site', origin: 'null' },
    { 'sec-fetch-site': 'same-site', origin: 'https://other.sample.test' },
  ]) {
    for (const path of ['/accounts/read-only', '/accounts/unlink', '/connect/sign-in']) {
      expect((await browser.post(path, { alias: 'work', readOnly: 'off' }, from)).status).toBe(403);
    }
  }
  expect(await listAccounts(h, claudeToken)).toBe(before);
});

test('T-B7: an alias is set at linking from the copy’s fixed list, and no tool can rename it', async () => {
  const h = await harness();
  const browser = openBrowser(h);
  await browser.get('/accounts/link');
  expect((await browser.post('/connect/sign-in', { alias: 'mine' })).status).toBe(400);
  expect(h.calls).toEqual([]);

  const claudeToken = await connectClaude(h, browser, 'work');
  await linkAccount(h, browser, 'personal');
  const before = await listAccounts(h, claudeToken);
  expect(before).toMatch(/^work · .*\npersonal · /);
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'on', name: 'mine', newAlias: 'mine' });
  await listAccounts(h, claudeToken, { alias: 'work', name: 'mine' });
  await linkAccount(h, browser, 'work');
  expect(await listAccounts(h, claudeToken)).toBe(before);

  // The one tool takes no input, so there is nothing to rename with.
  const { result } = (await (await mcp(h, 'tools/list', {}, claudeToken)).json()) as {
    result: { tools: { inputSchema: { properties?: object } }[] };
  };
  expect(result.tools.map((tool) => tool.inputSchema.properties ?? {})).toEqual([{}]);
});

test('T-B8: the Linked accounts page renders one Microsoft service icon per account row and no product logo', async () => {
  const { browser } = await linkedPair();
  const html = await (await browser.get('/accounts')).text();
  const rows = html.split('<tr').filter((row) => row.includes('<td'));
  expect(rows).toHaveLength(2);
  for (const row of rows) expect(row.match(/<svg[^>]*aria-label="Microsoft"/g)).toHaveLength(1);
  expect(html.match(/<svg/g)).toHaveLength(2);
  expect(html).not.toMatch(/<img|<picture|<image|url\(|rel="icon"/);
});

test('B2: the page shows the board’s words, each account’s sign-in and its switch', async () => {
  const { browser } = await linkedPair();
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'off' });
  const html = await (await browser.get('/accounts')).text();
  for (const words of [
    '<h1>Linked accounts</h1>',
    'Claude reaches these accounts through this connector. Read-only stops every change for that account. Only you can switch it here; Claude cannot.',
    'Link another account',
    'Work account',
    'Personal account',
    WORK_NAME,
    PERSONAL_NAME,
    'Read-only off',
    'Read-only on',
    'Names are set when an account is linked and cannot be renamed. This copy offers work and personal.',
  ]) {
    expect(html).toContain(words);
  }
  expect(html).not.toContain('<script');
});

test('B2: text from Microsoft is escaped on the page', async () => {
  const h = await harness();
  const browser = openBrowser(h);
  h.idToken.preferred_username = '<b>sample</b>';
  await connectClaude(h, browser, 'work');
  for (const path of ['/accounts', '/accounts/unlink?alias=work']) {
    const html = await (await browser.get(path)).text();
    expect(html).toContain('&lt;b&gt;sample&lt;/b&gt;');
    expect(html).not.toContain('<b>sample');
  }
});

test('B2: the page needs a Microsoft sign-in in this browser, which lasts 1 hour', async () => {
  const { h, browser } = await linkedPair();
  const stranger = await get(h, '/accounts');
  expect(stranger.status).toBe(303);
  expect(stranger.headers.get('location')).toBe('/accounts/link');
  expect((await postForm(h, '/accounts/unlink', { alias: 'work' })).headers.get('location')).toBe('/accounts/link');
  expect(h.vault.size).toBe(2);
  expect((await browser.get('/accounts')).status).toBe(200);
  vi.useFakeTimers({ toFake: ['Date'] });
  vi.setSystemTime(Date.now() + 3601 * 1000);
  expect((await browser.get('/accounts')).headers.get('location')).toBe('/accounts/link');
});

test('B2: the choose-account page opened from Linked accounts does not say Claude is asking', async () => {
  const { h, browser } = await linkedPair();
  await browser.post('/accounts/unlink', { alias: 'personal' });
  const fromAccounts = await (await browser.get('/accounts/link')).text();
  expect(fromAccounts).toContain('Link a Microsoft account');
  expect(fromAccounts).not.toContain('Claude is asking to connect');

  const client_id = await registeredClientId(h);
  const fromClaude = await (await browser.get(authorizePath({ client_id, code_challenge: pkce().challenge }))).text();
  expect(fromClaude).toContain('Claude is asking to connect');
  // Both know which account is linked already.
  for (const html of [fromAccounts, fromClaude]) {
    expect(html.match(/Linked · sign in again/g)).toHaveLength(1);
    expect(html.match(/>Link<\/em>/g)).toHaveLength(1);
  }
});

test('B1: a new account starts read-only, and signing in again keeps its switch', async () => {
  const { h, browser, claudeToken } = await linkedPair();
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'off' });
  await linkAccount(h, openBrowser(h), 'work');
  expect(await listAccounts(h, claudeToken)).toContain('work · sample work sign-in name · work account · read-only off');
  await browser.post('/accounts/unlink', { alias: 'work' });
  await linkAccount(h, browser, 'work');
  expect(await listAccounts(h, claudeToken)).toContain('work · sample work sign-in name · work account · read-only on');
});

test('B1: connecting again, from any browser and with either account, reaches the same accounts', async () => {
  const { h, claudeToken } = await linkedPair();
  const before = await listAccounts(h, claudeToken);
  for (const alias of ['work', 'personal']) {
    expect(await listAccounts(h, await connectClaude(h, openBrowser(h), alias))).toBe(before);
  }
  expect(h.vault.size).toBe(2);
});

test('B1: the page never links an account where Claude would not see it', async () => {
  const h = await harness();
  const claudeToken = await connectClaude(h, openBrowser(h), 'work');
  const before = await listAccounts(h, claudeToken);

  // A browser that is not signed in cannot tell whose the new account is.
  const browser = openBrowser(h);
  const refused = await linkAccount(h, browser, 'personal');
  expect(refused.status).toBe(400);
  expect((await refused.text()).replaceAll('&#39;', "'")).toContain("<h1>This request can't be used</h1>");
  expect(h.vault.size).toBe(1);
  expect((await browser.get('/accounts')).headers.get('location')).toBe('/accounts/link');
  expect(await listAccounts(h, claudeToken)).toBe(before);

  // Signing in with the linked account first settles it.
  await linkAccount(h, browser, 'work');
  await linkAccount(h, browser, 'personal');
  expect(await listAccounts(h, claudeToken)).toMatch(/^work · .*\npersonal · /);

  // With nothing linked any more, only Connect in Claude starts again.
  for (const alias of ['work', 'personal']) await browser.post('/accounts/unlink', { alias });
  expect((await linkAccount(h, openBrowser(h), 'work')).status).toBe(400);
  expect(await listAccounts(h, await connectClaude(h, openBrowser(h), 'work'))).toContain('work · sample work sign-in name · work account');
});

test('B1: accounts survive the app going to sleep', async () => {
  const { h, claudeToken } = await linkedPair();
  const awake = await harness({ stateDir: h.stateDir });
  expect(await listAccounts(awake, claudeToken)).toMatch(/^work · .*\npersonal · /);
});

test('B1: two people on one copy never see or change each other’s accounts', async () => {
  const { h, browser, claudeToken } = await linkedPair();
  const before = await listAccounts(h, claudeToken);

  // Even in the first person's own browser, a second work account is its own person, not a new "work".
  h.idToken.oid = '66666666-6666-4666-8666-666666666666';
  h.idToken.preferred_username = 'sample second sign-in name';
  expect((await linkAccount(h, browser, 'work')).status).toBe(400);
  expect(await listAccounts(h, claudeToken)).toBe(before);
  await connectClaude(h, browser, 'work');
  const page = await (await browser.get('/accounts')).text();
  expect(page).toContain('sample second sign-in name');
  expect(page).not.toContain(WORK_NAME);
  expect(page).not.toContain(PERSONAL_NAME);
  await browser.post('/accounts/unlink', { alias: 'personal' });
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'off' });
  expect(await listAccounts(h, claudeToken)).toBe(before);
  expect(h.vault.size).toBe(3);
});

test('B1: an account linked under an earlier connection moves to the person who links it now', async () => {
  const h = await harness();
  const first = openBrowser(h);
  await connectClaude(h, first, 'personal');
  const second = openBrowser(h);
  const claudeToken = await connectClaude(h, second, 'work');
  await linkAccount(h, second, 'personal');
  expect(await listAccounts(h, claudeToken)).toMatch(/^work · .*\npersonal · /);
  expect(await (await first.get('/accounts')).text()).toContain('No accounts linked yet');
  expect(h.vault.size).toBe(2);
});
