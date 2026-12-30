import { afterEach, expect, test, vi } from 'vitest';
import { connectClaude, openBrowser, writtenState } from '../browser.js';
import { connectedClient, harness, initializeParams, mcp, type Harness } from '../helpers.js';
import { callNewer, changesAt, connectedBox, connectedMailBox, FORM_AND_LINK, LONG_BODY, newer, SENDING } from '../sample-box.js';
import { CARD, CARD_ADDRESS, CARD_AND_BOX, cardOf, connectedCard, keyOf, textOf, type Answer } from '../sample-card.js';
import { EMAIL } from '../sample-mail.js';
import { withoutPictures } from '../sample-pictures.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const later = (minutes: number) => vi.useFakeTimers({ toFake: ['Date'], now: Date.now() + minutes * 60_000 });
const SENT = ['/me/messages', '/me/messages/sample-message-id-1/send'];
const VALUE = /^[\w-]{43}$/;

interface Listed {
  tools: { name: string; description: string; annotations?: object; _meta?: object }[];
}
interface Started {
  capabilities: object;
  instructions: string;
}
const resultOf = async <T>(answer: Promise<Response>) => ((await (await answer).json()) as { result: T }).result;
const toolsFor = async (h: Harness, token: string, capabilities: object) =>
  (await resultOf<Listed>(newer(h, 'tools/list', {}, token, capabilities))).tools;

test('T-J1: the sending tool only prepares: nothing reaches Microsoft until a press with the value of the card', async () => {
  const { h, prepare, show, press } = await connectedCard();
  const prepared = await prepare({ cc: ['third.person@sample.test'] });
  expect(prepared.isError).toBeUndefined();
  expect(textOf(prepared)).toMatch(/^From: sample work sign-in name \(work\)\nA card is waiting for the person.* Nothing was sent/);
  expect(prepared).not.toHaveProperty('structuredContent');
  // Only the value is there: the card fetches the rest.
  expect(Object.keys(prepared._meta ?? {}).filter((name) => name.startsWith('cec/'))).toEqual(['cec/key']);
  const key = keyOf(prepared);
  expect(key).toMatch(VALUE);

  expect((await show(key)).structuredContent?.card).toMatchObject({
    title: 'Send this email?',
    buttons: ['send', 'draft', 'discard'],
    content: {
      from: 'sample work sign-in name (work)',
      people: [
        { label: 'To', list: EMAIL.to.map((name) => ({ name, isOutside: true })) },
        { label: 'Cc', list: [{ name: 'third.person@sample.test', isOutside: true }] },
      ],
      subject: EMAIL.subject,
      text: EMAIL.body,
    },
  });
  expect(h.calls).toEqual([]);
  expect(h.vaultCalls).toEqual([]);

  const pressed = await press(key, 'send');
  expect(changesAt(h)).toEqual(SENT);
  const made = h.calls.find(({ url }) => url.endsWith('/me/messages'));
  expect(JSON.parse(made?.body ?? '')).toMatchObject({ subject: EMAIL.subject, body: { contentType: 'Text', content: EMAIL.body } });
  expect(textOf(pressed)).toMatch(/^The person pressed Send on the card\. Microsoft accepted the message/);
  expect(pressed.structuredContent?.card).toMatchObject({ title: 'Sent', buttons: [] });
});

test('T-J1: what can be refused is refused before there is a card', async () => {
  const { h, prepare } = await connectedCard();
  for (const args of [{ to: ['no address'] }, { alias: 'personal' }, { alias: 'other' }, { confirm_code: 'x' }, { key: 'x' }]) {
    const refused = await prepare(args);
    expect(refused.isError, JSON.stringify(args)).toBe(true);
    expect(textOf(refused)).toContain('Nothing was done.');
    expect(keyOf(refused)).toBe('no-key');
  }
  expect(h.calls).toEqual([]);
});

test('T-J2: a press with no value, or one that is made up, used, replaced, expired or of another person, does nothing', async () => {
  const { h, prepare, show, press } = await connectedCard();
  for (const none of [undefined, '', 'guess', 7, null, ['a']]) {
    for (const refused of [await press(none, 'send'), await show(none)]) {
      expect(refused.isError).toBe(true);
      expect(refused).not.toHaveProperty('structuredContent');
    }
  }
  const replaced = keyOf(await prepare());
  const key = keyOf(await prepare());
  expect(await press(replaced, 'send')).toMatchObject({ isError: true, structuredContent: { card: { title: 'Replaced', buttons: [] } } });
  expect(await press(key, 'other')).toMatchObject({ isError: true });

  // Another person of the same copy, whose own sign-in is good.
  h.idToken.oid = '66666666-6666-4666-8666-666666666666';
  const other = cardOf(h, await connectClaude(h, openBrowser(h), 'work'));
  delete h.idToken.oid;
  h.calls.length = 0;
  for (const refused of [await other.press(key, 'send'), await other.press(key, 'discard'), await other.show(key)]) {
    expect(refused.isError).toBe(true);
    expect(refused).not.toHaveProperty('structuredContent');
  }
  expect(h.calls).toEqual([]);

  // It was left as it was, and works once.
  expect((await press(key, 'send')).isError).toBeUndefined();
  for (const button of ['send', 'draft', 'discard']) {
    expect(await press(key, button)).toMatchObject({ isError: true, structuredContent: { card: { title: 'Sent' } } });
  }
  const expired = keyOf(await prepare({ subject: 'other subject' }));
  later(30);
  expect(await press(expired, 'send')).toMatchObject({ isError: true, structuredContent: { card: { title: 'Expired', buttons: [] } } });
  expect(changesAt(h)).toEqual(SENT);
});

test('T-J2: the value is in no text, structuredContent, log, audit row or file, and each call has its row', async () => {
  const logs = (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) =>
    vi.spyOn(console, level).mockImplementation(() => undefined),
  );
  const { h, prepare, show, press } = await connectedCard({
    graph: ({ url }) => (url.endsWith('/send') ? new Response(null, { status: 503 }) : undefined),
  });
  const before = auditRows(h).length;
  const first = await prepare();
  const key = keyOf(first);
  const answers: Answer[] = [first, await show(key), await press(key, 'send'), await show(key), await press(key, 'send')];
  const draft = await prepare({ subject: 'other subject' });
  answers.push(draft, await press(keyOf(draft), 'draft'));
  const discard = await prepare({ subject: 'third subject' });
  answers.push(discard, await press(keyOf(discard), 'discard'));

  const heard = JSON.stringify(answers.map(({ content, structuredContent }) => [content, structuredContent]));
  const kept = writtenState(h) + JSON.stringify(logs.map((log) => log.mock.calls));
  for (const value of [first, draft, discard].map(keyOf)) {
    expect(value).toMatch(VALUE);
    expect(heard + kept).not.toContain(value);
  }
  const rows = auditRows(h).slice(before).map(({ tool, alias, outcome, approval, itemIds }) => [tool, alias, outcome, approval, itemIds]);
  const ID = 'sample-message-id-1';
  const expected = [
    ['cec_send_mail', 'work', 'asked', 'none', []],
    ['cec_card_show', 'work', 'done', 'none', []],
    ['cec_card_press', 'work', 'failed', 'card', [ID]],
    ['cec_card_show', null, 'done', 'none', []],
    ['cec_card_press', null, 'refused-code', 'none', []],
    ['cec_send_mail', 'work', 'asked', 'none', []],
    ['cec_card_press', 'work', 'saved-as-draft', 'none', [ID]],
    ['cec_send_mail', 'work', 'asked', 'none', []],
    ['cec_card_press', 'work', 'declined', 'none', []],
  ];
  // Rows of one millisecond have no order of their own.
  expect(rows.map((row) => JSON.stringify(row)).sort()).toEqual(expected.map((row) => JSON.stringify(row)).sort());
});

test('T-J6: a card opened again shows what became of it and when, with no button', async () => {
  const { prepare, show, press, h } = await connectedCard();
  const start = Date.now();
  const cards: string[] = [];
  for (const subject of ['one', 'two', 'three', 'four', 'five']) cards.push(keyOf(await prepare({ subject })));
  later(5);
  const pressedAt = Date.now();
  await press(cards[0], 'send');
  await press(cards[1], 'draft');
  await press(cards[2], 'discard');
  await prepare({ subject: 'four' });
  later(40);
  for (const [index, title, when] of [
    [0, 'Sent', pressedAt],
    [1, 'Saved as draft', pressedAt],
    [2, 'Discarded', pressedAt],
    [3, 'Replaced', pressedAt],
    [4, 'Expired', start + 30 * 60_000],
  ] as const) {
    const card = (await show(cards[index])).structuredContent?.card;
    expect(card).toMatchObject({ title, buttons: [] });
    expect(Math.abs((card?.at ?? 0) - when), title).toBeLessThan(5_000);
    // The email itself is not kept.
    expect(card).not.toHaveProperty('content');
  }
  // From another chat of the same person too.
  const { tokens } = await connectedClient(h);
  expect((await cardOf(h, tokens.access_token).show(cards[0])).structuredContent?.card).toMatchObject({ title: 'Sent' });
});

test('T-J6: after a crash during a send the card says that it had started and to check Sent Items', async () => {
  let release: () => void = () => undefined;
  const held = new Promise<undefined>((resolve) => {
    release = () => resolve(undefined);
  });
  const { h, token, prepare, show, press } = await connectedCard({ renewal: () => held });
  const key = keyOf(await prepare());
  const running = press(key, 'send');
  await vi.waitFor(() => expect(h.calls).not.toEqual([]));
  expect((await show(key)).structuredContent?.card).toMatchObject({ title: 'Being sent now', buttons: [] });

  // Another process on the same folder, as after a crash.
  const restarted = await harness({ stateDir: h.stateDir, sendEnabled: true, approvalBoxEnabled: true, approvalCardEnabled: true });
  const after = cardOf(restarted, token);
  expect((await after.show(key)).structuredContent?.card).toMatchObject({
    title: 'Not finished',
    buttons: [],
    detail: expect.stringMatching(/^Send had started.*Check Sent Items/),
  });
  expect((await after.press(key, 'send')).isError).toBe(true);
  expect(changesAt(restarted)).toEqual([]);
  release();
  await running;
});

test('T-J7: only a client that says it can show cards sees the card, its two tools and its page', async () => {
  const { h, token } = await connectedCard();
  const all = await toolsFor(h, token, CARD);
  const listed = (name: string) => all.find((tool) => tool.name === name);
  expect(listed('cec_send_mail')?._meta).toEqual({ ui: { resourceUri: CARD_ADDRESS, visibility: ['model'] } });
  expect(listed('cec_card_show')).toMatchObject({ annotations: { readOnlyHint: true }, _meta: { ui: { visibility: ['app'] } } });
  expect(listed('cec_card_press')).toMatchObject({
    annotations: { readOnlyHint: false, destructiveHint: true },
    _meta: { ui: { visibility: ['app'] } },
  });
  expect(await resultOf(newer(h, 'resources/list', {}, token, CARD))).toMatchObject({ resources: [{ uri: CARD_ADDRESS }] });
  expect(await resultOf(newer(h, 'resources/read', { uri: CARD_ADDRESS }, token, CARD))).toMatchObject({
    contents: [{ uri: CARD_ADDRESS, mimeType: 'text/html;profile=mcp-app' }],
  });
  expect(await (await newer(h, 'resources/read', { uri: 'ui://cec/other.html' }, token, CARD)).json()).toHaveProperty('error');

  const without = await connectedMailBox();
  const before = await toolsFor(without.h, without.token, FORM_AND_LINK);
  const ui = (declared: unknown) => ({ extensions: { 'io.modelcontextprotocol/ui': declared } });
  const cannot = [{}, FORM_AND_LINK, { extensions: {} }, ui({}), ui({ mimeTypes: ['text/html'] }), ui({ mimeTypes: 'text/html;profile=mcp-app' })];
  // With the switch on every client also has the tool that only saves drafts, and the one that tells what became
  // of a request on the page. The sending tool tells of the page and not of the box. All else is the same.
  const more = ['cec_draft_mail', 'cec_hand_over_picture', 'cec_approval_status'];
  const same = (tools: Listed['tools']) =>
    withoutPictures(tools)
      .filter(({ name }) => !more.includes(name))
      .map((tool) => (tool.name === 'cec_send_mail' ? { ...tool, description: '' } : tool));
  const forAll = await toolsFor(h, token, {});
  expect(forAll.map(({ name }) => name)).toEqual(expect.arrayContaining(more));
  expect(forAll.find(({ name }) => name === 'cec_send_mail')?.description).toMatch(/link to a page of this connector/);
  for (const capabilities of cannot) {
    const tools = await toolsFor(h, token, capabilities);
    expect(tools, JSON.stringify(capabilities)).toEqual(forAll);
    expect(same(tools)).toEqual(same(before));
    expect(await resultOf(newer(h, 'resources/list', {}, token, capabilities))).toMatchObject({ resources: [] });
  }
  expect((await resultOf<Listed>(mcp(h, 'tools/list', {}, token))).tools).toEqual(forAll);
});

test('T-J7: a client without cards gets the link to the page and never the box, whatever it can show and however long the text', async () => {
  for (const sending of SENDING) {
    const { h, call } = await connectedBox(sending, { approvalCardEnabled: true });
    for (const capabilities of [{}, FORM_AND_LINK]) {
      for (const args of sending.kind === 'email' ? [{}, { body: LONG_BODY }] : [{}]) {
        const asked = await call(args, { capabilities });
        expect(asked.request, sending.kind).toBeUndefined();
        expect(asked.text, sending.kind).toMatch(/^From: .*\nWaiting for the person's approval on the connector's page\. Nothing was sent/);
      }
    }
    expect(changesAt(h), sending.kind).toEqual([]);
  }
});

test('T-J7: with the switch off nothing changes for anyone, and with "assumed" every client gets the card', async () => {
  for (const approvalCardAssumed of [false, true]) {
    const { h, token } = await connectedMailBox({ approvalCardAssumed });
    const tools = await toolsFor(h, token, CARD);
    expect(tools).toEqual(await toolsFor(h, token, {}));
    expect(JSON.stringify(tools)).not.toMatch(/card/i);
    expect((await callNewer(h, token, 'cec_send_mail', EMAIL, { capabilities: CARD_AND_BOX })).request?.mode).toBe('form');
    expect(await (await newer(h, 'tools/call', { name: 'cec_card_press', arguments: {} }, token, CARD)).json()).toHaveProperty('error');
    expect(await (await newer(h, 'resources/read', { uri: CARD_ADDRESS }, token, CARD)).json()).toHaveProperty('error');
    const started = await resultOf<Started>(mcp(h, 'initialize', initializeParams, token));
    expect(started.capabilities).not.toHaveProperty('resources');
    expect(started.instructions).not.toMatch(/card/i);
  }

  const { h, token, prepare } = await connectedCard({ approvalCardAssumed: true });
  expect(keyOf(await prepare({}, {}))).toMatch(VALUE);
  expect(keyOf(await resultOf<Answer>(mcp(h, 'tools/call', { name: 'cec_send_mail', arguments: EMAIL }, token)))).toMatch(VALUE);
  const started = await resultOf<Started>(mcp(h, 'initialize', initializeParams, token));
  expect(started.capabilities).toHaveProperty('resources');
  expect(started.instructions).toMatch(/never press .* screen or a browser/i);
});
