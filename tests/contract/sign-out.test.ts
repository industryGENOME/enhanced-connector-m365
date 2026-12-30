import { expect, test } from 'vitest';
import { listAccounts, openBrowser, writtenState } from '../browser.js';
import { ORIGIN } from '../helpers.js';
import { connectedFinding } from '../sample-finding.js';
import { signaturesOf } from '../sample-formatted.js';

const COOKIE = '__Host-cec-accounts';
const goesTo = (response: Response) => [response.status, response.headers.get('location')];

test('T-K17: Sign out ends the sign-in of this browser, and the page then asks for a new one', async () => {
  const { h, browser } = await connectedFinding();
  const page = await (await browser.get('/accounts')).text();
  expect(page).toContain('<form method="post" action="/accounts/sign-out"><button class="button">Sign out</button></form>');

  browser.jar.set('sample-other', 'kept');
  const answer = await browser.post('/accounts/sign-out', {});
  expect(goesTo(answer)).toEqual([303, '/accounts/signed-out']);
  // That one cookie and nothing else, with what a browser wants before it lets go of it.
  expect(answer.headers.getSetCookie()).toHaveLength(1);
  const cleared = answer.headers.get('set-cookie') ?? '';
  expect(cleared).toMatch(new RegExp(`^${COOKIE}=;`));
  for (const part of ['Max-Age=0', 'Path=/', 'Secure']) expect(cleared).toContain(part);
  expect(browser.jar.get(COOKIE)).toBe('');

  h.calls.length = 0;
  const said = await browser.get('/accounts/signed-out');
  expect(said.status).toBe(200);
  const text = await said.text();
  expect(text).toContain('<h1>You are signed out</h1>');
  expect(text).toMatch(/Nothing was unlinked/);
  expect(text).toContain('<a class="button primary" href="/accounts/link">Sign in</a>');
  expect(text).not.toContain('Signed in as');
  // It does not go to Microsoft by itself.
  expect(text).not.toMatch(/http-equiv|<script|microsoftonline/i);
  expect(h.calls).toEqual([]);

  for (const path of ['/accounts', '/accounts/unlink?alias=work']) expect(goesTo(await browser.get(path)), path).toEqual([303, '/accounts/link']);
  expect(goesTo(await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'on' }))).toEqual([303, '/accounts/link']);
  expect(goesTo(await browser.get('/accounts/signature?alias=work'))).toEqual([303, '/accounts/link?signature=work']);
});

test('T-K17: every linked account, stored sign-in, signature and read-only setting is as before, and Claude’s calls still work', async () => {
  const { h, token, browser, find } = await connectedFinding();
  await signaturesOf(h, 'work').save('sample signature words', 'Office');
  const vault = [...h.vault];
  expect(vault).toHaveLength(2);
  const accounts = await listAccounts(h, token);
  expect(accounts).toMatch(/work · .* read-only off.*\npersonal · .* read-only on/);
  const before = writtenState(h);

  h.vaultCalls.length = 0;
  await browser.post('/accounts/sign-out', {});
  await browser.get('/accounts/signed-out');
  expect(writtenState(h)).toBe(before);
  expect([...h.vault]).toEqual(vault);
  expect(h.vaultCalls).toEqual([]);
  expect(signaturesOf(h, 'work').list()).toHaveLength(1);
  expect(await listAccounts(h, token)).toBe(accounts);
  expect((await find({ alias: 'work', words: 'offer' })).isError).toBe(false);
});

test('T-K17: a form from another site is refused and signs nobody out', async () => {
  const { h, browser } = await connectedFinding();
  for (const headers of [
    { 'sec-fetch-site': 'cross-site', origin: 'https://other.sample.test' },
    { 'sec-fetch-site': 'same-site', origin: 'https://other.sample.test' },
    { 'sec-fetch-site': '', origin: 'null' },
  ]) {
    const refused = await browser.post('/accounts/sign-out', {}, headers);
    expect(refused.status).toBe(403);
    expect(refused.headers.getSetCookie()).toEqual([]);
    expect((await browser.get('/accounts')).status).toBe(200);
  }
  // A link can do nothing either.
  expect((await browser.get('/accounts/sign-out')).status).toBe(404);
  // Signed in still, so the page that says otherwise is not shown.
  expect(goesTo(await browser.get('/accounts/signed-out'))).toEqual([303, '/accounts']);
  // Somebody who was not signed in ends up on the same page.
  expect(goesTo(await openBrowser(h).post('/accounts/sign-out', {}))).toEqual([303, '/accounts/signed-out']);
  expect((await h.app.request(`${ORIGIN}/accounts/signed-out`)).status).toBe(200);
});

test('K1-5: with no account linked any more the button is still there', async () => {
  const { browser } = await connectedFinding();
  for (const alias of ['work', 'personal']) await browser.post('/accounts/unlink', { alias });
  const page = await (await browser.get('/accounts')).text();
  expect(page).toContain('No accounts linked yet');
  expect(page).toContain('action="/accounts/sign-out"');
});
