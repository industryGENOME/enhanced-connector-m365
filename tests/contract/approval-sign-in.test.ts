import { afterEach, expect, test, vi } from 'vitest';
import { chooseAccount, connectClaude, openBrowser, type Browser } from '../browser.js';
import { authorizePath, locationOf, pkce, registeredClientId, TENANT, type Harness } from '../helpers.js';
import { changesAt, connectedMailBox, LONG_BODY, pathOfPage } from '../sample-box.js';
import { quiet } from '../sample-hostile.js';
import { EMAIL } from '../sample-mail.js';
import { connectedPage, pathIn, requestIn, wordsOf } from '../sample-page.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const NOT_THERE = /This approval is not there any more\s+Ask Claude for it again if you still want it\./;
const CHOICE = '<h1>Link a Microsoft account</h1>';
const goesTo = (response: Response) => [response.status, response.headers.get('location')];
const idOf = (path: string) => path.split('/').at(-1) ?? '';

/** What the sign-in cookie holds. */
function stateIn(browser: Browser) {
  const claims = (browser.jar.get('__Host-cec-sign-in') ?? '').split('.')[1] ?? '';
  return (JSON.parse(Buffer.from(claims, 'base64url').toString()) as { state: Record<string, unknown> }).state;
}

/** Comes back from Microsoft, which the browser was sent to. */
async function backFrom(h: Harness, browser: Browser, toMicrosoft: Response) {
  const url = locationOf(toMicrosoft);
  h.idToken.nonce = url.searchParams.get('nonce');
  return browser.get(`/microsoft/callback?${new URLSearchParams({ code: 'sample-code', state: url.searchParams.get('state') ?? '' })}`);
}
const signInLink = (html: string) => /href="(\/accounts\/link[^"]*)"/.exec(html)?.[1]?.replaceAll('&amp;', '&') ?? '/no-link';
/** Opens the approval without being signed in, and presses Sign in. */
const pressSignIn = async (browser: Browser, path: string) => browser.get(signInLink(await (await browser.get(path)).text()));

test('T-P6: a sign-in from an approval goes straight to Microsoft, ends on that approval and approves nothing', async () => {
  quiet();
  const { h, ask } = await connectedPage();
  const path = pathIn(await ask());
  const browser = openBrowser(h);
  const first = await browser.get(path);
  expect(first.status).toBe(401);
  const html = await first.text();
  expect(wordsOf(html)).toMatch(/Sign in to see what is waiting for you\s+You come back here by yourself\./);
  expect(html).not.toContain(EMAIL.subject);
  expect(html).not.toContain('refresh');

  const toMicrosoft = await browser.get(signInLink(html));
  expect(toMicrosoft.status).toBe(303);
  const url = locationOf(toMicrosoft);
  expect(url.href).toMatch(new RegExp(`^https://login\\.microsoftonline\\.com/${TENANT}/`));
  expect(url.searchParams.get('prompt')).toBe('select_account');
  // No address, and nothing else that a sign-in did not have before.
  const usual = ['client_id', 'code_challenge', 'code_challenge_method', 'nonce', 'prompt', 'redirect_uri', 'response_mode', 'response_type', 'scope', 'state'];
  expect([...url.searchParams.keys()].toSorted()).toEqual(usual);
  expect(url.href).not.toContain(idOf(path));
  const { microsoft, ...rest } = stateIn(browser);
  expect(rest).toEqual({ approval: idOf(path) });
  expect(microsoft).toMatchObject({ alias: 'work' });

  expect(goesTo(await backFrom(h, browser, toMicrosoft))).toEqual([303, path]);
  expect(await (await browser.get(path)).text()).toContain('<h1>Send this email?</h1>');
  expect(changesAt(h)).toEqual([]);
  // It is kept for that one sign-in alone.
  expect(stateIn(browser)).toEqual({});
  expect(goesTo(await chooseAccount(h, browser, 'work'))).toEqual([303, '/accounts']);
});

test('T-P6: a changed or foreign target leads nowhere but to the Linked accounts page', async () => {
  quiet();
  const { h, ask } = await connectedPage();
  const asked = await ask();
  const id = idOf(pathIn(asked));
  expect(id).toMatch(/^[\w-]{43}$/);
  for (const wanted of [
    'https://evil.sample.test/',
    '//evil.sample.test',
    `${id}/../../accounts`,
    `${id}?x=1`,
    ` ${id}`,
    `${id}\n`,
    `${id}x`,
    id.slice(1),
    'constructor',
    requestIn(asked),
    '',
    `${id}\r\nLocation: https://evil.sample.test/`,
  ]) {
    const browser = openBrowser(h);
    const choice = await browser.get(`/accounts/link?approval=${encodeURIComponent(wanted)}`);
    expect(await choice.text(), wanted).toContain(CHOICE);
    expect(stateIn(browser), wanted).toEqual({});
    expect(goesTo(await chooseAccount(h, browser, 'work')), wanted).toEqual([303, '/accounts']);
  }
  // Nor from another name, nor from the address of a page that is none.
  const browser = openBrowser(h);
  await browser.get(`/accounts/link?next=/approvals/${id}&redirect=/approvals/${id}`);
  expect(goesTo(await chooseAccount(h, browser, 'work'))).toEqual([303, '/accounts']);
  const odd = await (await openBrowser(h).get('/approvals/%22%3E%3Cscript%3E')).text();
  expect(signInLink(odd)).toBe('/accounts/link');
  expect(odd).not.toContain('<script');
});

test('T-P6: another person gets the page of one that is not there, and nothing of what waits', async () => {
  quiet();
  const { h, ask } = await connectedPage();
  const path = pathIn(await ask());
  h.idToken.oid = '66666666-6666-4666-8666-666666666666';
  await connectClaude(h, openBrowser(h), 'work');
  const browser = openBrowser(h);
  const back = await backFrom(h, browser, await pressSignIn(browser, path));
  expect(goesTo(back)).toEqual([404, null]);
  expect(wordsOf(await back.text())).toMatch(NOT_THERE);
  expect(wordsOf(await (await browser.get(path)).text())).toMatch(NOT_THERE);
  // Somebody this copy does not know is refused as before.
  h.idToken.oid = '77777777-7777-4777-8777-777777777777';
  const stranger = openBrowser(h);
  const refused = await backFrom(h, stranger, await pressSignIn(stranger, path));
  expect(refused.status).toBe(400);
  expect(await refused.text()).toContain("This request can't be used");
});

test('T-P6: a sign-in for an approval of one\'s own that has ended shows what became of it, after the choice of account', async () => {
  quiet();
  const { h, ask, press, status } = await connectedPage('invite');
  const [ended, meanwhile] = [await ask(), await ask({ subject: 'other' })];
  await press(pathIn(ended), 'dont-send');
  const browser = openBrowser(h);
  const html = await (await browser.get(pathIn(ended))).text();
  // Nobody can tell from the sign-in page whether there is one.
  expect(wordsOf(html)).toMatch(/Sign in to see what is waiting for you/);
  expect(await (await browser.get(signInLink(html))).text()).toContain(CHOICE);
  const back = await chooseAccount(h, browser, 'work');
  expect(goesTo(back)).toEqual([303, pathIn(ended)]);
  const declined = await (await browser.get(pathIn(ended))).text();
  expect(wordsOf(declined)).toMatch(/Not sent\s+Nothing was saved\./);
  expect(declined).not.toContain('<form method="post" action="/approvals');

  // One that ends while the person signs in.
  const other = openBrowser(h);
  const toMicrosoft = await pressSignIn(other, pathIn(meanwhile));
  await status(requestIn(meanwhile), { withdraw: true });
  expect(goesTo(await backFrom(h, other, toMicrosoft))).toEqual([303, pathIn(meanwhile)]);
  expect(wordsOf(await (await other.get(pathIn(meanwhile))).text())).toMatch(/Not sent\s+This was called off in the chat\./);
  expect(changesAt(h)).toEqual([]);
});

test('T-P6: it is kept for another try, and a sign-in of Claude, of the Linked accounts page or for a signature is as before', async () => {
  quiet();
  const { h, ask } = await connectedPage();
  const path = pathIn(await ask());
  const browser = openBrowser(h);
  await pressSignIn(browser, path);
  expect((await browser.get('/microsoft/callback?error=access_denied')).status).toBe(400);
  expect(goesTo(await backFrom(h, browser, await browser.get('/connect')))).toEqual([303, path]);

  const other = openBrowser(h);
  await pressSignIn(other, path);
  const consent = await other.get(authorizePath({ client_id: await registeredClientId(h), code_challenge: pkce().challenge }));
  expect(await consent.text()).toContain(CHOICE);
  expect((await chooseAccount(h, other, 'work')).headers.get('location')).toMatch(/^https:\/\/claude\.ai\/api\/mcp\/auth_callback\?code=/);

  const plain = openBrowser(h);
  expect(await (await plain.get('/accounts/link')).text()).toContain(CHOICE);
  expect(stateIn(plain)).toEqual({});
  expect(goesTo(await chooseAccount(h, plain, 'work'))).toEqual([303, '/accounts']);
  const signature = openBrowser(h);
  expect(await (await signature.get('/accounts/link?signature=work')).text()).toContain(CHOICE);
  expect(stateIn(signature)).toEqual({ signatureOf: 'work' });
  expect(goesTo(await chooseAccount(h, signature, 'work'))).toEqual([303, '/accounts/signature?alias=work']);
});

test('T-P6: on a copy without the card the target is not taken, and the page is as before', async () => {
  const { h, call } = await connectedMailBox();
  const path = pathOfPage(await call({ body: LONG_BODY }));
  const browser = openBrowser(h);
  const html = await (await browser.get(path)).text();
  expect(html).toContain('Then open the link in Claude again.');
  expect(signInLink(html)).toBe('/accounts/link');
  expect(await (await browser.get(`/accounts/link?approval=${idOf(path)}`)).text()).toContain(CHOICE);
  expect(stateIn(browser)).toEqual({});
  expect(goesTo(await chooseAccount(h, browser, 'work'))).toEqual([303, '/accounts']);
});
