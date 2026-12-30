import { afterEach, expect, test, vi } from 'vitest';
import { chooseAccount, connectClaude, linkAccount, openBrowser, type Browser } from '../browser.js';
import { authorizePath, filesOnlyConfig, harness, pkce, registeredClientId, type HarnessOptions } from '../helpers.js';
import { SIGNATURE_PATH } from '../sample-signature.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const PAGE = `${SIGNATURE_PATH}?alias=work`;
const goesTo = (response: Response) => [response.status, response.headers.get('location')];

/** A person with `work` and `personal` linked. The browser given back is another one, which is not signed in. */
async function signedOut(options: HarnessOptions = {}) {
  const h = await harness({ sendEnabled: true, ...options });
  const first = openBrowser(h);
  await connectClaude(h, first, 'work');
  await linkAccount(h, first, 'personal');
  return { h, browser: openBrowser(h) };
}

/** Opens a page and follows where it leads, as a browser does, up to the choice of an account. */
async function follow(browser: Browser, path: string) {
  let response = await browser.get(path);
  for (let steps = 0; response.status === 303 && steps < 5; steps += 1) response = await browser.get(response.headers.get('location') ?? '');
  expect(await response.text()).toContain('<h1>Link a Microsoft account</h1>');
}

/** What the sign-in cookie holds. */
function stateIn(browser: Browser) {
  const claims = (browser.jar.get('__Host-cec-sign-in') ?? '').split('.')[1] ?? '';
  return (JSON.parse(Buffer.from(claims, 'base64url').toString()) as { state: unknown }).state;
}

test('T-K15: after the sign-in the person gets to the signature page that was asked for, and it opens', async () => {
  for (const alias of ['work', 'personal']) {
    const { h, browser } = await signedOut();
    await follow(browser, `${SIGNATURE_PATH}?alias=${alias}`);
    const done = await chooseAccount(h, browser, 'work');
    expect(goesTo(done)).toEqual([303, `${SIGNATURE_PATH}?alias=${alias}`]);
    const page = await browser.get(done.headers.get('location') ?? '');
    expect(page.status).toBe(200);
    expect((await page.text()).replaceAll('&quot;', '"')).toContain(`<h1>Signatures of "${alias}"</h1>`);
  }
});

test('T-K15: the sign-in cookie holds the name of the account alone, and only until the sign-in is done', async () => {
  const { h, browser } = await signedOut();
  await follow(browser, `${PAGE}&name=Office&done=saved&next=https://evil.sample.test/`);
  expect(stateIn(browser)).toEqual({ signatureOf: 'work' });
  expect((await chooseAccount(h, browser, 'work')).headers.get('location')).toBe(PAGE);
  expect(stateIn(browser)).toEqual({});
  // The next sign-in in this browser was not asked for by that page.
  expect(goesTo(await chooseAccount(h, browser, 'work'))).toEqual([303, '/accounts']);
  expect(goesTo(await linkAccount(h, browser, 'work'))).toEqual([303, '/accounts']);
});

test('T-K15: an outside address, another path or a name that is none leads to the Linked accounts page', async () => {
  const { h } = await signedOut();
  for (const wanted of [
    'https://evil.sample.test/',
    '//evil.sample.test',
    '/\\evil.sample.test',
    '/accounts/unlink?alias=work',
    '../unlink',
    'work&next=https://evil.sample.test/',
    'work\r\nLocation: https://evil.sample.test/',
    ' work',
    'WORK',
    'nothing',
    'constructor',
    '',
  ]) {
    for (const path of [`${SIGNATURE_PATH}?alias=`, '/accounts/link?signature=']) {
      const browser = openBrowser(h);
      await follow(browser, path + encodeURIComponent(wanted));
      expect(stateIn(browser), path + wanted).toEqual({});
      expect(goesTo(await chooseAccount(h, browser, 'work')), path + wanted).toEqual([303, '/accounts']);
    }
  }
  const browser = openBrowser(h);
  await follow(browser, '/accounts/link?next=https://evil.sample.test/&alias=work&redirect=/health');
  expect(goesTo(await chooseAccount(h, browser, 'work'))).toEqual([303, '/accounts']);
});

test('T-K15: an account that is not linked to that person leads to the Linked accounts page, also when another person has it', async () => {
  const { h, browser } = await signedOut();
  // Somebody else, with an `work` of their own and no `personal`.
  h.idToken.oid = '99999999-9999-4999-8999-999999999999';
  await connectClaude(h, openBrowser(h), 'work');
  await follow(browser, `${SIGNATURE_PATH}?alias=personal`);
  expect(stateIn(browser)).toEqual({ signatureOf: 'personal' });
  expect(goesTo(await chooseAccount(h, browser, 'work'))).toEqual([303, '/accounts']);
});

test('T-K15: an account for files alone, and any account with sending off, leads to the Linked accounts page', async () => {
  const files = await signedOut({ config: filesOnlyConfig() });
  const off = await signedOut({ sendEnabled: false });
  for (const [{ h, browser }, alias] of [
    [files, 'personal'],
    [off, 'work'],
  ] as const) {
    await follow(browser, `/accounts/link?signature=${alias}`);
    expect(stateIn(browser)).toEqual({});
    expect(goesTo(await chooseAccount(h, browser, 'work'))).toEqual([303, '/accounts']);
  }
});

test('T-K15: it is kept for another try after a sign-in that did not finish, and not for a sign-in of Claude', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const { h, browser } = await signedOut();
  await follow(browser, PAGE);
  await browser.post('/connect/sign-in', { alias: 'work' });
  expect((await browser.get('/microsoft/callback?error=access_denied')).status).toBe(400);
  await follow(browser, '/connect');
  expect((await chooseAccount(h, browser, 'work')).headers.get('location')).toBe(PAGE);

  const other = openBrowser(h);
  await follow(other, PAGE);
  await other.get(authorizePath({ client_id: await registeredClientId(h), code_challenge: pkce().challenge }));
  expect((await chooseAccount(h, other, 'work')).headers.get('location')).toMatch(/^https:\/\/claude\.ai\/api\/mcp\/auth_callback\?code=/);
});
