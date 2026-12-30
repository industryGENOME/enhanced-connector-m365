import { chmodSync, readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { afterEach, expect, test, vi } from 'vitest';
import type { AccountTool } from '../../src/tools.js';
import { linkAccount, writtenState } from '../browser.js';
import { connectedClient, harness, type Harness } from '../helpers.js';
import { changesAt, newer } from '../sample-box.js';
import { callCard, CARD, CARD_ADDRESS, cardOf, connectedCard, keyOf, openCard, textOf, type CallTool } from '../sample-card.js';
import { EMAIL } from '../sample-mail.js';
import { saveSignature } from '../sample-signature.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const later = (minutes: number) => vi.useFakeTimers({ toFake: ['Date'], now: Date.now() + minutes * 60_000 });
const SENT = ['/me/messages', '/me/messages/sample-message-id-1/send'];

test('T-J3: presses at once, from a second window and after a restart send at most once', async () => {
  const { h, token, prepare, press } = await connectedCard();
  const key = keyOf(await prepare());
  // Any of them may arrive first: exactly one counts.
  const winners = async (value: string, buttons: string[]) =>
    (await Promise.all(buttons.map((button) => press(value, button)))).filter(({ isError }) => !isError).length;
  expect(await winners(key, ['send', 'send', 'send', 'send'])).toBe(1);
  expect(await press(key, 'send')).toMatchObject({ isError: true, structuredContent: { card: { title: 'Sent' } } });
  expect(changesAt(h)).toEqual(SENT);
  h.calls.length = 0;
  expect(await winners(keyOf(await prepare({ subject: 'third subject' })), ['send', 'draft', 'discard'])).toBe(1);
  expect(changesAt(h).filter((path) => path === '/me/messages').length).toBeLessThanOrEqual(1);
  h.calls.length = 0;

  const waiting = keyOf(await prepare({ subject: 'other subject' }));
  const restarted = await harness({ stateDir: h.stateDir, sendEnabled: true, approvalBoxEnabled: true, approvalCardEnabled: true });
  const after = cardOf(restarted, token);
  expect(await after.press(key, 'send')).toMatchObject({ isError: true, structuredContent: { card: { title: 'Sent' } } });
  expect(await after.press(waiting, 'send')).toMatchObject({ isError: true, structuredContent: { card: { title: 'Expired' } } });
  expect(changesAt(restarted)).toEqual([]);
});

/** A made-up tool whose letter can change between the card and the press. */
function letterTool() {
  const letter: Record<'to' | 'text' | 'file', string> = { to: 'first.person@sample.test', text: 'sample words', file: 'sample version 1' };
  const done: string[] = [];
  const tool: AccountTool = {
    kind: 'write',
    guarded: true,
    name: 'cec_test_letter',
    description: 'Sends the sample letter.',
    onCard: 'Prepares the sample letter.',
    input: {},
    plan: async () => {
      const { to, text, file } = letter;
      return {
        itemIds: [],
        summary: 'send the sample letter',
        boundIds: [file],
        shown: { action: 'Send the sample letter', people: [{ label: 'To', list: [{ address: to }] }], text },
        cardTitle: 'Send this letter?',
        run: async () => {
          done.push('sent');
          return { itemIds: [], text: 'It went.' };
        },
        saveDraft: async () => {
          done.push('saved');
          return { itemIds: [], text: 'It waits in Drafts.' };
        },
      };
    },
  };
  return { letter, done, tool };
}

test('T-J4: a changed recipient, text or file between the card and the press stops the send and the draft', async () => {
  const { letter, done, tool } = letterTool();
  const { h, token, press } = await connectedCard({ tools: [tool] });
  const prepare = () => callCard(h, token, 'cec_test_letter', { alias: 'work' });
  for (const [part, value] of [['to', 'other.person@sample.test'], ['text', 'other words'], ['file', 'sample version 2']] as const) {
    for (const button of ['send', 'draft']) {
      const key = keyOf(await prepare());
      const was = letter[part];
      letter[part] = value;
      expect(await press(key, button), `${part}, ${button}`).toMatchObject({
        isError: true,
        structuredContent: { card: { title: 'Not sent', buttons: [], detail: expect.stringContaining('no longer exactly what the card showed') } },
      });
      letter[part] = was;
      // The value is used up, also when all is as it was again.
      expect((await press(key, button)).isError).toBe(true);
    }
  }
  expect(done).toEqual([]);
  await press(keyOf(await prepare()), 'send');
  expect(done).toEqual(['sent']);
});

test('T-J4: a changed signature, address or account stops the send', async () => {
  const { h, browser, prepare, press, setReadOnly } = await connectedCard();
  const reasonAfter = async (change: () => Promise<unknown>) => {
    const key = keyOf(await prepare());
    expect(key).toMatch(/^[\w-]{43}$/);
    await change();
    h.calls.length = 0;
    const answer = await press(key, 'send');
    expect(answer).toMatchObject({ isError: true, structuredContent: { card: { title: 'Not sent', buttons: [] } } });
    expect(h.calls).toEqual([]);
    return answer.structuredContent?.card?.detail;
  };
  expect(await reasonAfter(() => saveSignature(browser, { text: 'Sample Owner' }))).toContain('no longer exactly');
  h.idToken.preferred_username = 'renamed sign-in name';
  expect(await reasonAfter(() => linkAccount(h, browser, 'work'))).toContain('no longer exactly');
  expect(await reasonAfter(() => setReadOnly('work', 'on'))).toContain('read-only');
});

test('T-J5: Discard and a card left alone leave nothing at Microsoft; Save as draft leaves one draft and sends nothing', async () => {
  const { h, prepare, press } = await connectedCard();
  const discarded = await press(keyOf(await prepare()), 'discard');
  expect(discarded.structuredContent?.card).toMatchObject({ title: 'Discarded' });
  expect(textOf(discarded)).toMatch(/^The person pressed Discard on the card\. Nothing was sent and nothing was saved\./);
  await prepare();
  later(31);
  await prepare({ subject: 'other subject' });
  expect(h.calls).toEqual([]);

  const saved = await press(keyOf(await prepare({ cc: ['third.person@sample.test'] })), 'draft');
  expect(saved.isError).toBeUndefined();
  expect(saved.structuredContent?.card).toMatchObject({ title: 'Saved as draft', buttons: [] });
  expect(textOf(saved)).toMatch(/^The person pressed Save as draft on the card\. Nothing was sent\./);
  expect(changesAt(h)).toEqual(['/me/messages']);
  expect(JSON.parse(h.calls.find(({ url }) => url.endsWith('/me/messages'))?.body ?? '')).toMatchObject({
    subject: EMAIL.subject,
    toRecipients: EMAIL.to.map((address) => ({ emailAddress: { address } })),
    ccRecipients: [{ emailAddress: { address: 'third.person@sample.test' } }],
    body: { content: EMAIL.body },
  });
});

test('AD-84: a new card says that the same message was sent within the last hour, or may have been, and when', async () => {
  let isDown = true;
  const { h, prepare, show, press } = await connectedCard({
    graph: ({ url }) => (isDown && url.endsWith('/send') ? new Response(null, { status: 503 }) : undefined),
  });
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const viewOf = async (args = {}) => (await show(keyOf(await prepare(args)))).structuredContent?.card;
  expect((await viewOf())?.notice).toBeUndefined();
  expect((await press(keyOf(await prepare()), 'send')).structuredContent?.card).toMatchObject({
    title: 'Not finished',
    buttons: [],
    detail: expect.stringContaining('may or may not have gone'),
  });
  expect((await viewOf())?.notice?.text).toMatch(/not certain/);
  isDown = false;
  await press(keyOf(await prepare()), 'send');
  const notice = (await viewOf())?.notice;
  expect(notice?.text).toMatch(/already sent/);
  expect(Math.abs((notice?.at ?? 0) - Date.now())).toBeLessThan(5_000);
  expect((await viewOf({ subject: 'other subject' }))?.notice).toBeUndefined();
  later(60);
  const { tokens } = await connectedClient(h);
  const again = await callCard(h, tokens.access_token, 'cec_send_mail', EMAIL);
  const view = (await cardOf(h, tokens.access_token).show(keyOf(again))).structuredContent?.card;
  expect(view).toMatchObject({ title: 'Send this email?' });
  expect(view).not.toHaveProperty('notice');
});

test('AD-84: a send that failed before it began is "Not sent", also later, and a new card has no warning', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const { h, prepare, show, press } = await connectedCard({ renewal: () => Response.json({ error: 'invalid_grant' }, { status: 400 }) });
  const key = keyOf(await prepare());
  const answer = await press(key, 'send');
  expect(answer).toMatchObject({ isError: true, structuredContent: { card: { title: 'Not sent', detail: expect.stringContaining('Nothing was sent') } } });
  expect((await show(key)).structuredContent?.card).toMatchObject({ title: 'Not sent', buttons: [] });
  expect((await show(keyOf(await prepare()))).structuredContent?.card?.notice).toBeUndefined();
  expect(changesAt(h)).toEqual([]);
});

test('AD-84: a press that cannot be noted on disk does nothing and says so, and the card still waits', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const { h, prepare, press } = await connectedCard();
  const key = keyOf(await prepare());
  chmodSync(join(h.stateDir, 'cards'), 0o500);
  const answer = await press(key, 'send');
  chmodSync(join(h.stateDir, 'cards'), 0o700);
  expect(answer).toMatchObject({ isError: true, structuredContent: { card: { detail: expect.stringContaining('could not take your press') } } });
  expect(h.calls).toEqual([]);
  expect((await press(key, 'send')).structuredContent?.card).toMatchObject({ title: 'Sent' });
  expect(changesAt(h)).toEqual(SENT);
});

test('T-J9: the record on disk holds a hash, the person, what became of the card and when, and goes after 30 days', async () => {
  const { h, prepare, press } = await connectedCard();
  const folder = join(h.stateDir, 'cards');
  const keys: string[] = [];
  for (const subject of [EMAIL.subject, 'other subject', 'third subject']) keys.push(keyOf(await prepare({ subject })));
  await press(keys[0], 'send');
  await press(keys[1], 'draft');
  const names = readdirSync(folder);
  expect(names).toHaveLength(3);
  for (const name of names) {
    const record = JSON.parse(readFileSync(join(folder, name), 'utf8')) as object;
    expect(Object.keys(record).sort()).toEqual(['at', 'expiresAt', 'personId', 'state']);
  }
  const kept = writtenState(h) + names.join();
  for (const secret of [...keys, ...EMAIL.to, 'sample.test', EMAIL.subject, 'other subject', 'sample body words', 'Send this email']) {
    expect(kept).not.toContain(secret);
  }

  const day = 24 * 60;
  const cardNow = async () => cardOf(h, (await connectedClient(h)).tokens.access_token);
  later(29 * day);
  expect((await (await cardNow()).show(keys[0])).structuredContent?.card).toMatchObject({ title: 'Sent' });
  later(day + 1);
  expect((await (await cardNow()).show(keys[0])).isError).toBe(true);
  expect(readdirSync(folder)).toEqual([]);
});

async function pageOf(h: Harness, token: string) {
  const answer = await newer(h, 'resources/read', { uri: CARD_ADDRESS }, token, CARD);
  return ((await answer.json()) as { result: { contents: { text: string }[] } }).result.contents[0]?.text ?? '';
}

test('J1-5: the card draws the email, asks for its state before a button is live, and shows and tells the outcome', async () => {
  const { h, token, prepare } = await connectedCard({ workName: 'sample.owner@sample.test' });
  const html = await pageOf(h, token);
  expect(html).not.toMatch(/https?:|fetch\(|src=|XMLHttpRequest|innerHTML|insertAdjacent|document\.write/);
  const body = 'first line\n<img src=x onerror=alert(1)> second line';
  const prepared = await prepare({ to: ['first.person@sample.test', 'far.person@other.test'], bcc: ['third.person@sample.test'], body });
  const call: CallTool = (name, args) => callCard(h, token, name, args);
  const card = await openCard(html, prepared, call);
  expect(card.called).toEqual(['cec_card_show']);
  expect(card.live()).toEqual(['Send', 'Save as draft', 'Discard']);
  const shown = ['Send this email?', 'sample.owner@sample.test (work)', 'first.person@sample.test', 'far.person@other.test', 'Bcc', 'third.person@sample.test'];
  for (const words of [...shown, EMAIL.subject, body]) expect(card.text()).toContain(words);
  expect(card.text().match(/outside/g)).toHaveLength(1);

  // A second window, opened before the press.
  const second = await openCard(html, prepared, call);
  await card.press('Send');
  expect(card.text()).toMatch(/^Sent, [A-Z][a-z]{2} \d{1,2}, \d{1,2}:\d\d\s[AP]M/);
  expect(card.live()).toEqual([]);
  expect(card.told).toEqual([expect.stringMatching(/^The person pressed Send on the card\. Microsoft accepted/)]);
  await second.press('Send');
  const reopened = await openCard(html, prepared, call);
  for (const { text, live, told } of [second, reopened]) {
    expect(text()).toMatch(/^Sent, /);
    expect(live()).toEqual([]);
    expect(told).toEqual([]);
  }
  expect(changesAt(h)).toEqual(SENT);
});

test('J1-5: a refused call shows the reason and no button, and a lost press never leaves a wrong button', async () => {
  const { h, token, prepare } = await connectedCard();
  const html = await pageOf(h, token);
  const call: CallTool = (name, args) => callCard(h, token, name, args);
  const lost = () => Promise.reject(new Error('sample failure'));
  const refused = await openCard(html, await prepare({ alias: 'personal' }), call);
  expect(refused.text()).toContain('"personal" is read-only');
  expect(refused.live()).toEqual([]);
  expect(refused.called).toEqual([]);

  const prepared = await prepare();
  const neverArrived = await openCard(html, prepared, (name, args) => (name === 'cec_card_press' ? lost() : call(name, args)));
  await neverArrived.press('Send');
  expect(neverArrived.text()).toContain('did not reach the connector');
  expect(neverArrived.live()).toEqual(['Send', 'Save as draft', 'Discard']);

  const answerLost = await openCard(html, prepared, async (name, args) => {
    const answer = await call(name, args);
    return name === 'cec_card_press' ? lost() : answer;
  });
  await answerLost.press('Send');
  expect(answerLost.text()).toMatch(/^Sent, /);

  let isGone = false;
  const cutOff = await openCard(html, await prepare({ subject: 'other subject' }), (name, args) => (isGone ? lost() : call(name, args)));
  isGone = true;
  await cutOff.press('Send');
  expect(cutOff.live()).toEqual([]);
  expect(cutOff.text()).toContain('Check Sent Items');
  expect(changesAt(h)).toEqual(SENT);
});
