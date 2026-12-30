import { afterEach, expect, test, vi } from 'vitest';
import { harness } from '../helpers.js';
import { changesAt, newer } from '../sample-box.js';
import { callCard, CARD_AND_BOX, cardOf, cardPage, connectedCard, connectedCardFiles, keyOf, LARGE, openCard } from '../sample-card.js';
import { driveFile } from '../sample-files.js';
import { signaturesOf } from '../sample-formatted.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const later = (minutes: number) => vi.useFakeTimers({ toFake: ['Date'], now: Date.now() + minutes * 60_000 });
const DECIDING = ['Send', 'Save as draft', 'Discard'];

/** The card on, and an account with the default "Office" and another signature, "Event". */
async function withTwo() {
  const mail = await connectedCardFiles();
  const signatures = signaturesOf(mail.h);
  await signatures.save('zzoffice words', 'Office');
  await signatures.save('zzevent words', 'Event');
  const choose = (key: unknown, signature: unknown) => callCard(mail.h, mail.token, 'cec_card_press', { key, button: 'signature', signature });
  const used = () => /zz\w+/.exec(mail.box.draft?.body.content ?? '')?.[0];
  return { ...mail, choose, used };
}

test('T-J29: every signature and None are choices; another choice draws the email anew, and what is sent has the one last shown', async () => {
  for (const [labels, expected, button] of [
    [['Event'], 'zzevent', 'Send'],
    [['Event', 'None'], undefined, 'Send'],
    [['None', 'Event', 'Office'], 'zzoffice', 'Send'],
    [['Event'], 'zzevent', 'Save as draft'],
  ] as const) {
    const mail = await withTwo();
    const card = await mail.open(await mail.prepare());
    expect(card.live()).toEqual(['Event', 'None', ...DECIDING]);
    expect(card.text()).toContain('Office (in use)');
    expect(card.text()).toContain('zzoffice');
    for (const label of labels) await card.press(label);
    const last = labels.at(-1);
    expect(card.text()).toContain(`${last} (in use)`);
    expect(/zz\w+/.exec(card.text())?.[0]?.slice(0, expected?.length)).toBe(expected);
    expect(card.deciding()).toEqual(DECIDING);
    // A choice is no outcome, and nothing was done for it at Microsoft.
    expect(card.told).toEqual([]);
    expect(changesAt(mail.h)).toEqual([]);
    await card.press(button);
    expect(mail.box.sent).toBe(button === 'Send');
    expect(mail.used()).toBe(expected);
    expect(card.live()).toEqual([]);
    expect(card.text()).toContain(`Signature: ${last}`);
  }
});

test('T-J29: the earlier value sends nothing, also after several choices, and the new one is only for the card', async () => {
  const mail = await withTwo();
  const first = keyOf(await mail.prepare());
  const chosen = await mail.choose(first, 'Event');
  const second = keyOf(chosen);
  expect(chosen.isError).toBeUndefined();
  expect(second).toMatch(/^[\w-]{43}$/);
  expect(second).not.toBe(first);
  expect(JSON.stringify([chosen.content, chosen.structuredContent])).not.toContain(second);
  const third = keyOf(await mail.choose(second, 'none'));
  for (const old of [first, second]) {
    for (const button of ['send', 'draft', 'discard']) {
      expect(await mail.press(old, button)).toMatchObject({ isError: true, structuredContent: { card: { title: 'Drawn anew', buttons: [] } } });
    }
    expect((await mail.choose(old, 'Event')).isError).toBe(true);
  }
  expect(changesAt(mail.h)).toEqual([]);
  expect((await mail.press(third, 'send')).structuredContent?.card).toMatchObject({ title: 'Sent' });
  expect(mail.used()).toBeUndefined();
  // Every value this card had tells what became of it.
  for (const old of [first, second, third]) expect((await mail.show(old)).structuredContent?.card).toMatchObject({ title: 'Sent', buttons: [] });
  const rows = auditRows(mail.h).filter(({ tool }) => tool === 'cec_card_press');
  const chose = { alias: 'work', approval: 'none', itemIds: [] };
  expect(rows.filter(({ outcome }) => outcome === 'asked')).toMatchObject([chose, chose]);
  expect(rows.filter(({ approval }) => approval === 'card')).toHaveLength(1);
});

test('T-J29: a card opened again with its first value is drawn anew with a new value, or shows what became of it', async () => {
  const mail = await withTwo();
  const prepared = await mail.prepare();
  const window = await mail.open(prepared);
  await window.press('Event');
  const reopened = await mail.open(prepared);
  expect(reopened.text()).toContain('Event (in use)');
  expect(reopened.text()).toContain('zzevent');
  expect(reopened.deciding()).toEqual(DECIDING);
  // The value of the other window ended with that.
  await window.press('Send');
  expect(mail.box.sent).toBe(false);
  expect(window.text()).toMatch(/^Drawn anew/);
  await reopened.press('Send');
  expect(mail.box.sent).toBe(true);
  expect(mail.used()).toBe('zzevent');
  const after = await mail.open(prepared);
  expect(after.text()).toMatch(/^Sent, /);
  expect(after.live()).toEqual([]);
});

test('T-J29: drawing a card anew gives it no more time, and a newer card or a restart ends it as well', async () => {
  const mail = await withTwo();
  const start = Date.now();
  const first = keyOf(await mail.prepare());
  const replaced = keyOf(await mail.prepare({ subject: 'other subject' }));
  await mail.choose(replaced, 'Event');
  await mail.prepare({ subject: 'other subject' });
  expect((await mail.show(replaced)).structuredContent?.card).toMatchObject({ title: 'Replaced' });
  const cutOff = keyOf(await mail.prepare({ subject: 'third subject' }));
  await mail.choose(cutOff, 'Event');
  const restarted = await harness({ stateDir: mail.h.stateDir, sendEnabled: true, approvalBoxEnabled: true, approvalCardEnabled: true });
  expect((await cardOf(restarted, mail.token).show(cutOff)).structuredContent?.card).toMatchObject({ title: 'Expired', buttons: [] });

  later(20);
  const second = keyOf(await mail.choose(first, 'Event'));
  const third = keyOf(await mail.show(first));
  expect(third).toMatch(/^[\w-]{43}$/);
  expect(third).not.toBe(second);
  later(10);
  for (const old of [first, second, third]) {
    const card = (await mail.press(old, 'send')).structuredContent?.card;
    expect(card).toMatchObject({ title: 'Expired', buttons: [] });
    expect(Math.abs((card?.at ?? 0) - start - 30 * 60_000)).toBeLessThan(10_000);
  }
  expect(changesAt(mail.h)).toEqual([]);
});

test('T-J29: the same call after a choice still ends the card, and a card after a send says that it was sent', async () => {
  const mail = await withTwo();
  const second = keyOf(await mail.choose(keyOf(await mail.prepare()), 'Event'));
  const again = keyOf(await mail.prepare());
  expect((await mail.press(second, 'send')).structuredContent?.card).toMatchObject({ title: 'Replaced' });
  await mail.press(keyOf(await mail.choose(again, 'none')), 'send');
  expect((await mail.show(keyOf(await mail.prepare()))).structuredContent?.card?.notice?.text).toContain('already sent');
});

test('T-J29: a choice that cannot be made leaves the card as it was, and says so', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const mail = await withTwo();
  const prepared = await mail.prepare({ attachments: [{ work_area: 'offer.pdf' }] });
  for (const wrong of ['Gone', '', undefined, 7]) expect((await mail.choose(keyOf(prepared), wrong)).isError, String(wrong)).toBe(true);
  const card = await mail.open(prepared);
  mail.drive.items = [];
  await card.press('Event');
  expect(card.text()).toContain('The signature was not changed');
  expect(card.text()).toContain('Office (in use)');
  mail.drive.items = [driveFile('offer.pdf')];
  await card.press('Send');
  expect(mail.box.sent).toBe(true);
  expect(mail.used()).toBe('zzoffice');
});

test('T-J29: a choice whose answer is lost shows what the card has now', async () => {
  const mail = await withTwo();
  let isLost = true;
  const card = await openCard(await cardPage(mail.h, mail.token), await mail.prepare(), async (name, args) => {
    const answer = await callCard(mail.h, mail.token, name, args);
    if (isLost && name === 'cec_card_press') throw new Error('sample failure');
    return answer;
  });
  await card.press('Event');
  isLost = false;
  expect(card.text()).toContain('Event (in use)');
  await card.press('Send');
  expect(mail.used()).toBe('zzevent');
});

test('T-J29: after a refused sharing link there is no choice, and the card opened again still offers the draft', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const mail = await withTwo();
  mail.drive.atCreateLink = () => Response.json({ error: { code: 'accessDenied' } }, { status: 403 });
  const prepared = await mail.prepare({ attachments: [LARGE], share_large_files: true });
  const refused = await mail.press(keyOf(prepared), 'send');
  expect((await mail.choose(keyOf(refused), 'Event')).isError).toBe(true);
  const reopened = await mail.open(prepared);
  expect(reopened.text()).toMatch(/^Not sent.*does not allow sharing/s);
  expect(reopened.live()).toEqual(['Open', 'Save as draft', 'Discard']);
  expect(reopened.text()).toContain('Signature: Office');
  await reopened.press('Save as draft');
  expect(mail.box.sent).toBe(false);
  expect(mail.used()).toBe('zzoffice');
});

test('J6-3: without a signature there is nothing to choose, and only tools for an email take one', async () => {
  const { prepare, h, token } = await connectedCard({ invitesEnabled: true });
  const card = await openCard(await cardPage(h, token), await prepare(), (name, args) => callCard(h, token, name, args));
  expect(card.live()).toEqual(DECIDING);
  const answer = await newer(h, 'tools/list', {}, token, CARD_AND_BOX);
  const { result } = (await answer.json()) as { result: { tools: { name: string; inputSchema: { properties: object } }[] } };
  const taking = result.tools.filter(({ inputSchema }) => 'signature' in inputSchema.properties).map(({ name }) => name);
  expect(taking.toSorted()).toEqual(['cec_card_press', 'cec_draft_mail', 'cec_send_mail']);
});
