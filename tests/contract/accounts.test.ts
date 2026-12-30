import { afterEach, expect, test, vi } from 'vitest';
import { chooseAccount, connectClaude, linkAccount, listAccounts, openBrowser, writtenState } from '../browser.js';
import { authorizePath, harness, PERSONAL_NAME, pkce, registeredClientId } from '../helpers.js';

afterEach(() => {
  vi.restoreAllMocks();
});

test('T-B1: linking stores the Microsoft refresh token as one Key Vault secret and never in a table or log', async () => {
  const logs = (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) =>
    vi.spyOn(console, level).mockImplementation(() => undefined),
  );
  const h = await harness();
  const browser = openBrowser(h);

  const claudeToken = await connectClaude(h, browser, 'work');
  expect([...h.vault.values()]).toEqual(['sample-microsoft-refresh-token-work']);
  await linkAccount(h, browser, 'personal');
  expect([...h.vault.values()]).toEqual([
    'sample-microsoft-refresh-token-work',
    'sample-microsoft-refresh-token-personal',
  ]);
  // Signing in again puts the new token in the same secret.
  const names = [...h.vault.keys()];
  await linkAccount(h, browser, 'work');
  expect([...h.vault.keys()]).toEqual(names);

  // The account records are the "table": they name the secret and hold no token.
  const seen = [
    writtenState(h),
    JSON.stringify(logs.map((log) => log.mock.calls)),
    ...[...browser.jar.values(), claudeToken].map((jwt) => Buffer.from(jwt.split('.')[1] ?? '', 'base64url').toString()),
    await listAccounts(h, claudeToken),
    await (await browser.get('/accounts')).text(),
  ].join('\n');
  expect(seen).toContain(names[0]);
  expect(seen).not.toContain('sample-microsoft');
});

test('T-B4: unlinking after confirm deletes the account record and its Key Vault secret', async () => {
  const h = await harness();
  const browser = openBrowser(h);
  const claudeToken = await connectClaude(h, browser, 'work');
  await linkAccount(h, browser, 'personal');

  // The confirm page alone changes nothing.
  const confirm = await (await browser.get('/accounts/unlink?alias=personal')).text();
  expect(confirm.replaceAll('&quot;', '"')).toContain('Unlink "personal"?');
  expect(confirm).toContain(
    `Claude will no longer reach ${PERSONAL_NAME}. The stored sign-in is deleted. Nothing in the mailbox changes. You can link it again later.`,
  );
  expect(h.vault.size).toBe(2);

  const done = await browser.post('/accounts/unlink', { alias: 'personal' });
  expect(done.status).toBe(303);
  expect(done.headers.get('location')).toBe('/accounts');
  expect([...h.vault.values()]).toEqual(['sample-microsoft-refresh-token-work']);
  expect(writtenState(h)).not.toContain(PERSONAL_NAME);
  expect(await listAccounts(h, claudeToken)).not.toContain('personal');

  await browser.post('/accounts/unlink', { alias: 'work' });
  expect(h.vault.size).toBe(0);
  expect(await listAccounts(h, claudeToken)).toMatch(/^No accounts linked yet/);
  const empty = await (await browser.get('/accounts')).text();
  expect(empty).toContain('No accounts linked yet');
  expect(empty).toContain('Link an account');
});

test('B1: an account whose secret cannot be deleted stays linked, so unlinking can be tried again', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const h = await harness({
    secrets: {
      get: async () => '',
      set: async () => undefined,
      delete: async () => Promise.reject(new Error('sample vault failure')),
    },
  });
  const browser = openBrowser(h);
  const claudeToken = await connectClaude(h, browser, 'work');
  expect((await browser.post('/accounts/unlink', { alias: 'work' })).status).toBe(500);
  expect(await listAccounts(h, claudeToken)).toContain('work · sample work sign-in name · work account');
});

test('B1: a sign-in whose token cannot be stored links nothing and does not finish', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const h = await harness({
    secrets: {
      get: async () => '',
      set: async (_name, value) => Promise.reject(new Error(`sample vault failure with ${value}`)),
      delete: async () => undefined,
    },
  });
  const browser = openBrowser(h);
  await browser.get(authorizePath({ client_id: await registeredClientId(h), code_challenge: pkce().challenge }));
  const response = await chooseAccount(h, browser, 'work');
  expect(response.status).toBe(400);
  expect(await response.text()).toContain('No account was linked.');
  expect(writtenState(h)).toBe('');
  expect(JSON.stringify(errors.mock.calls)).not.toContain('sample-microsoft');
});
