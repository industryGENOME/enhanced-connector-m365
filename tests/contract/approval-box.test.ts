import { afterEach, expect, test, vi } from 'vitest';
import { connectClaude, openBrowser, writtenState } from '../browser.js';
import { harness, initializeParams, mcp, ORIGIN, postForm } from '../helpers.js';
import {
  callNewer,
  changesAt,
  connectedBox,
  connectedMailBox,
  LONG_BODY,
  newer,
  NEWER,
  pathOfPage,
  SENDING,
} from '../sample-box.js';
import { EMAIL } from '../sample-mail.js';
import { aSecondLater } from '../sample-teams.js';
import { auditRows, callTool, codeIn, connectedMailbox } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const later = (minutes: number) => vi.useFakeTimers({ toFake: ['Date'], now: Date.now() + minutes * 60_000 });
const SENT = ['/me/messages', '/me/messages/sample-message-id-1/send'];

test('H1-1: the address answers the 2026-07-28 version, server/discover included, and the older ones, and keeps no session', async () => {
  const { h, token } = await connectedMailbox();
  const discovered = await newer(h, 'server/discover', {}, token);
  expect(discovered.status).toBe(200);
  expect(await discovered.json()).toMatchObject({ result: { supportedVersions: expect.arrayContaining([NEWER]) } });
  for (const protocolVersion of ['2025-11-25', '2025-06-18', '2025-03-26']) {
    const answer = await mcp(h, 'initialize', { ...initializeParams, protocolVersion }, token);
    expect(answer.headers.get('content-type')).toContain('application/json');
    expect(answer.headers.get('mcp-session-id')).toBeNull();
    expect(await answer.json()).toMatchObject({ result: { protocolVersion } });
  }
  const tools = async (response: Response) => ((await response.json()) as { result: { tools: unknown } }).result.tools;
  expect(await tools(await newer(h, 'tools/list', {}, token))).toEqual(await tools(await mcp(h, 'tools/list', {}, token)));
});

test('H1-1: without a valid token the newer version gets the same 401, and anything but POST the same 405', async () => {
  const { h, token } = await connectedMailbox();
  for (const [given, error] of [[undefined, 'unauthorized'], ['not-a-token', 'invalid_token']] as const) {
    const old = await mcp(h, 'tools/list', {}, given);
    const now = await newer(h, 'tools/list', {}, given);
    expect([now.status, now.headers.get('www-authenticate')]).toEqual([401, old.headers.get('www-authenticate')]);
    expect(await now.json()).toEqual({ error });
  }
  for (const method of ['GET', 'DELETE', 'PUT']) {
    const headers = { authorization: `Bearer ${token}`, 'mcp-protocol-version': NEWER };
    const answer = await h.app.request(`${ORIGIN}/mcp`, { method, headers });
    expect([answer.status, answer.headers.get('allow')]).toEqual([405, 'POST']);
  }
  // Nor can a client hold a stream open, which would keep the app from stopping.
  const listen = await newer(h, 'subscriptions/listen', { notifications: { toolsListChanged: true } }, token);
  expect(listen.headers.get('content-type')).toContain('application/json');
});

test('H1-1: a caller of the newer version that leaves does not end the wait for its call', async () => {
  const { h, token, box } = await connectedMailbox();
  const leaves = new AbortController();
  let finished = false;
  box.meanwhile = async () => {
    leaves.abort();
    await new Promise((resolve) => setTimeout(resolve, 50));
    finished = true;
  };
  await h.app.request(
    new Request(`${ORIGIN}/mcp`, {
      method: 'POST',
      signal: leaves.signal,
      headers: {
        'content-type': 'application/json',
        accept: 'application/json, text/event-stream',
        authorization: `Bearer ${token}`,
        'mcp-protocol-version': NEWER,
        'mcp-method': 'tools/call',
        'mcp-name': 'cec_test_read',
      },
      body: JSON.stringify({
        jsonrpc: '2.0',
        id: 1,
        method: 'tools/call',
        params: {
          name: 'cec_test_read',
          arguments: { alias: 'work' },
          _meta: {
            'io.modelcontextprotocol/protocolVersion': NEWER,
            'io.modelcontextprotocol/clientInfo': { name: 'sample-client', version: '1.0.0' },
            'io.modelcontextprotocol/clientCapabilities': {},
          },
        },
      }),
    }),
  );
  expect(finished).toBe(true);
  expect(auditRows(h)).toMatchObject([{ outcome: 'done' }]);
});

test('T-H3: a yes with no, a made-up or another person’s requestState does nothing, and leaves the real one as it was', async () => {
  const { h, call } = await connectedMailBox();
  const { state } = await call();
  // Somebody else on the same copy, with an account of their own.
  h.idToken.oid = '99999999-9999-4999-8999-999999999999';
  const browser = openBrowser(h);
  const other = await connectClaude(h, browser, 'work');
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'off' });
  h.calls.length = 0;
  const theirs = await callNewer(h, other, 'cec_send_mail', EMAIL);
  expect(theirs.request).toBeDefined();

  for (const given of [undefined, '', 'made-up', 'A'.repeat(43), theirs.state]) {
    for (const action of ['accept', 'cancel']) {
      expect(await call({}, { action, state: given }), given).toMatchObject({ isError: true, request: undefined });
    }
  }
  expect(await callNewer(h, other, 'cec_send_mail', EMAIL, { action: 'accept', state })).toMatchObject({ isError: true });
  expect(changesAt(h)).toEqual([]);

  expect(await call({}, { action: 'accept', state })).toMatchObject({ isError: false });
  expect(changesAt(h)).toEqual(SENT);
});

test('T-H3: no argument approves: confirm_code and its like are refused as unknown, and a state alone is no yes', async () => {
  for (const sending of SENDING) {
    const { h, call } = await connectedBox(sending);
    for (const name of ['confirm_code', 'approved', 'requestState', 'inputResponses']) {
      const refused = await call({ [name]: 'AAAA-AA' });
      expect(refused, `${sending.tool} ${name}`).toMatchObject({ isError: true, request: undefined });
      expect(refused.text).toContain('Nothing was done');
      if (name !== 'confirm_code') expect(refused.text).not.toContain('code');
    }
    for (const action of [undefined, 'approve']) {
      const { state } = await call();
      expect((await call({}, { action, state })).isError).toBe(true);
      expect((await call({}, { action: 'accept', state })).isError).toBe(true);
    }
    expect(changesAt(h)).toEqual([]);
    expect(auditRows(h).some(({ outcome }) => outcome === 'done')).toBe(false);
  }
});

test('T-H12: with the box off the four tools work with the preview and the code, for both versions, whatever the client can show', async () => {
  for (const sending of SENDING) {
    const { h, token, call } = await connectedBox(sending, { approvalBoxEnabled: false });
    const old = (args = {}) => callTool(h, token, sending.tool, { ...sending.args, ...args });
    for (const ask of [old, call]) {
      aSecondLater();
      h.calls.length = 0;
      const preview = await ask();
      expect(preview.text).toMatch(/^From: sample work sign-in name \(work\)\nPreview: .*\nConfirm code \S{4}-\S{2}, valid 10 minutes, once\.\nNothing was done yet\.\n<untrusted_content>/);
      expect('request' in preview ? preview.request : undefined).toBeUndefined();
      expect(changesAt(h)).toEqual([]);
      expect(await ask({ confirm_code: codeIn(preview.text) })).toMatchObject({ isError: false });
      expect(changesAt(h)).toHaveLength(sending.made);
      expect((await ask({ confirm_code: codeIn(preview.text) })).text).toMatch(/^From: sample work sign-in name \(work\)\nThat confirm code was used/);
    }
    h.calls.length = 0;
    // An answer to a box that was never shown is not a code.
    expect((await call({}, { action: 'accept', state: 'made-up' })).text).toMatch(/^From: sample work sign-in name \(work\)\nPreview: /);
    expect(changesAt(h)).toEqual([]);
    const done = auditRows(h).filter(({ outcome }) => outcome === 'done');
    expect(done).toHaveLength(2);
    for (const row of done) expect(row).toMatchObject({ approval: 'code', confirmCodeUsed: true });
  }
});

test('T-H16: the full page opens only for the signed-in person it belongs to, and tells nobody else anything', async () => {
  const { h, browser, call } = await connectedMailBox({ workName: 'owner@own.test' });
  const path = pathOfPage(await call({ body: LONG_BODY }));

  const stranger = openBrowser(h);
  const signInPage = await stranger.get(path);
  const signInText = await signInPage.text();
  expect(signInText).toContain('href="/accounts/link"');
  expect(signInText).toMatch(/open the link in Claude again/i);
  expect(await (await stranger.get('/approvals/made-up')).text()).toBe(signInText);

  h.idToken.oid = '99999999-9999-4999-8999-999999999999';
  await connectClaude(h, stranger, 'work');
  const refused = await stranger.get(path);
  const refusedText = await refused.text();
  expect(await (await stranger.get('/approvals/made-up')).text()).toBe(refusedText);
  for (const page of [signInText, refusedText]) {
    for (const secret of [...EMAIL.to, EMAIL.subject, 'sample long words']) expect(page).not.toContain(secret);
  }
  await stranger.post(path, { answer: 'send' });
  await openBrowser(h).post(path, { answer: 'send' });
  h.calls.length = 0;

  const page = await browser.get(path);
  expect(page.headers.get('content-security-policy')).toContain("default-src 'none'");
  const text = await page.text();
  for (const shown of [...EMAIL.to, 'outside', EMAIL.subject, 'first sample line\nsample long words', 'last sample line']) {
    expect(text).toContain(shown);
  }
  expect(text).not.toMatch(/<script|src=/);
  expect([...text.matchAll(/<button[^>]*>([^<]*)</g)].map(([, label]) => label)).toEqual(['Send', "Don't send"]);
  // Another site cannot press the button.
  const forged = await postForm(h, path, { answer: 'send' }, { 'sec-fetch-site': 'cross-site', cookie: [...browser.jar].map((pair) => pair.join('=')).join('; ') });
  expect(forged.status).toBe(403);
  // Nor is a form without a clear answer one.
  await browser.post(path, {});
  expect(changesAt(h)).toEqual([]);
});

test('T-H16: Send sends once, and Claude calling early, late or again sends nothing more', async () => {
  const { h, browser, call } = await connectedMailBox();
  const asked = await call({ body: LONG_BODY });
  const path = pathOfPage(asked);
  const early = { isError: true, request: undefined, text: expect.stringContaining('has not pressed Send') };
  expect(await call({ body: LONG_BODY }, { action: 'accept', state: asked.state })).toMatchObject(early);
  expect(await call({ body: LONG_BODY })).toMatchObject(early);
  await browser.get(path);
  expect(changesAt(h)).toEqual([]);

  const pressed = await Promise.all([browser.post(path, { answer: 'send' }), browser.post(path, { answer: 'send' })]);
  expect(pressed.map(({ status }) => status)).toEqual([200, 200]);
  expect(changesAt(h)).toEqual(SENT);
  await browser.post(path, { answer: 'send' });
  await browser.post(path, { answer: 'dont-send' });

  const told = { isError: false, request: undefined, text: expect.stringContaining('Microsoft accepted the message') };
  expect(await call({ body: LONG_BODY }, { action: 'accept', state: asked.state })).toMatchObject(told);
  expect(await call({ body: LONG_BODY })).toMatchObject(told);
  expect(changesAt(h)).toEqual(SENT);
  expect(auditRows(h).filter(({ approval }) => approval !== 'none')).toMatchObject([
    { tool: 'cec_send_mail', alias: 'work', outcome: 'done', approval: 'page', itemIds: ['sample-message-id-1'] },
  ]);
  // Once the page is over, the same words are a new action that asks anew.
  later(11);
  expect((await call({ body: LONG_BODY })).request?.mode).toBe('url');
  expect(changesAt(h)).toEqual(SENT);
});

test('T-H16: a Send that Claude was not told of yet is told before the page would be offered again', async () => {
  const { h, browser, call } = await connectedMailBox();
  await browser.post(pathOfPage(await call({ body: LONG_BODY })), { answer: 'send' });
  later(11);
  expect((await call({ body: LONG_BODY })).text).toContain('Microsoft accepted the message');
  expect(changesAt(h)).toEqual(SENT);
});

test('T-H16: Send works the action out again, and does nothing when the account no longer allows it or the page is over', async () => {
  const { h, browser, call, setReadOnly } = await connectedMailBox();
  const path = pathOfPage(await call({ body: LONG_BODY }));
  await setReadOnly('work', 'on');
  expect(await (await browser.post(path, { answer: 'send' })).text()).toContain('is read-only');
  await setReadOnly('work', 'off');
  await browser.post(path, { answer: 'send' });
  expect(changesAt(h)).toEqual([]);
  expect((await call({ body: LONG_BODY })).text).toContain('is read-only');

  const again = await call({ body: LONG_BODY });
  later(10);
  await browser.post(pathOfPage(again), { answer: 'send' });
  expect(await call({ body: LONG_BODY }, { action: 'accept', state: again.state })).toMatchObject({ isError: true, request: undefined });
  expect(changesAt(h)).toEqual([]);
});

test('A-70: a cancel leaves an opened page working and saves no draft; a page never opened ends and leaves the draft', async () => {
  const { h, browser, call } = await connectedMailBox();
  const opened = await call({ body: LONG_BODY });
  await browser.get(pathOfPage(opened));
  const waiting = await call({ body: LONG_BODY }, { action: 'cancel', state: opened.state });
  expect(waiting).toMatchObject({ isError: true, text: expect.stringContaining('can still press Send') });
  expect(changesAt(h)).toEqual([]);
  await browser.post(pathOfPage(opened), { answer: 'send' });
  expect(changesAt(h)).toEqual(SENT);

  h.calls.length = 0;
  const other = { body: `${LONG_BODY} other` };
  const unopened = await call(other);
  expect((await call(other, { action: 'cancel', state: unopened.state })).text).toMatch(/Drafts of "work"/);
  await browser.post(pathOfPage(unopened), { answer: 'send' });
  expect(changesAt(h)).toEqual(['/me/messages']);
});

test('A-70: Don’t send and a decline end the page with nothing saved, and Claude is told once', async () => {
  const { h, browser, call } = await connectedMailBox();
  const first = await call({ body: LONG_BODY });
  await browser.post(pathOfPage(first), { answer: 'dont-send' });
  await browser.post(pathOfPage(first), { answer: 'send' });
  expect((await call({ body: LONG_BODY }, { action: 'accept', state: first.state })).text).toContain('Do not ask again');

  const second = await call({ body: LONG_BODY });
  expect(second.request?.mode).toBe('url');
  expect((await call({ body: LONG_BODY }, { action: 'decline', state: second.state })).text).toContain('Do not ask again');
  await browser.post(pathOfPage(second), { answer: 'send' });
  expect(changesAt(h)).toEqual([]);
});

test('T-H16: a result that Claude never asked for is forgotten after an hour, so the same words later ask anew', async () => {
  const { h, browser, call } = await connectedMailBox();
  await browser.post(pathOfPage(await call({ body: LONG_BODY })), { answer: 'send' });
  later(61);
  // Claude's own pass lasts an hour too, so it needs a new one, for the same person.
  const token = await connectClaude(h, browser, 'work');
  expect((await callNewer(h, token, 'cec_send_mail', { ...EMAIL, body: LONG_BODY })).request?.mode).toBe('url');
  expect(changesAt(h)).toEqual(SENT);
});

test('T-H16: the same call made twice at once is given one page', async () => {
  const chat = SENDING.find(({ tool }) => tool === 'cec_send_chat_message');
  if (!chat) throw new Error('No chat tool');
  const { call } = await connectedBox(chat);
  const answers = await Promise.all([call({ text: LONG_BODY }), call({ text: LONG_BODY })]);
  expect(answers.filter(({ request }) => request?.mode === 'url')).toHaveLength(1);
});

test('H1-7: a draft that fails after a page was cancelled leaves a row that says failed', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const { h, call } = await connectedMailBox({ graph: () => new Response(null, { status: 503 }) });
  const { state } = await call({ body: LONG_BODY });
  expect((await call({ body: LONG_BODY }, { action: 'cancel', state })).isError).toBe(true);
  expect(auditRows(h).map(({ outcome }) => outcome).sort()).toEqual(['asked', 'failed']);
});

test('T-H17: nothing of an approval is on disk or in a log, and a restart cancels what is waiting', async () => {
  const logs = (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) =>
    vi.spyOn(console, level).mockImplementation(() => undefined),
  );
  const { h, token, browser, call } = await connectedMailBox();
  const box = await call();
  const page = await call({ body: LONG_BODY });
  await browser.get(pathOfPage(page));
  const kept = writtenState(h);
  const secrets = [...EMAIL.to, 'sample.test', EMAIL.subject, 'sample body words', 'sample long words', String(box.state), String(page.state), pathOfPage(page).slice('/approvals/'.length)];
  for (const secret of secrets) expect(kept).not.toContain(secret);

  const restarted = await harness({ stateDir: h.stateDir, sendEnabled: true, approvalBoxEnabled: true });
  const again = (body: string, state: string | undefined) =>
    callNewer(restarted, token, 'cec_send_mail', { ...EMAIL, body }, { action: 'accept', state });
  expect(await again(EMAIL.body, box.state)).toMatchObject({ isError: true, request: undefined });
  expect(await again(LONG_BODY, page.state)).toMatchObject({ isError: true, request: undefined });
  expect(changesAt(restarted)).toEqual([]);

  await call({}, { action: 'accept', state: box.state });
  await browser.post(pathOfPage(page), { answer: 'send' });
  const after = writtenState(h) + JSON.stringify(logs.map((log) => log.mock.calls));
  for (const secret of secrets) expect(after).not.toContain(secret);
});
