import { afterEach, expect, test, vi } from 'vitest';
import { GRAPH, type OutboundCall } from '../helpers.js';
import { keyOf, textOf } from '../sample-card.js';
import { quiet } from '../sample-hostile.js';
import { connectedBoxes, REPLY_OFF, REPLY_ON, TURN_ON } from '../sample-mailbox.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const patchOf = (automaticRepliesSetting: object) => ({ what: 'PATCH /me/mailboxSettings', body: { automaticRepliesSetting } });
const EMPTIED = { internalReplyMessage: '', externalReplyMessage: '' };
const OFF_ALREADY = 'Out-of-office is off already. Nothing was done.';
const BOTH_GO = /Text for colleagues, will be emptied\s*old words & more\nsecond line.*Text for others, will be emptied\s*old words for others/s;

test('T-N9: "off" with clear_texts shows both texts that go, also where nobody outside gets a reply, and empties just those', async () => {
  for (const externalAudience of ['all', 'none']) {
    const { h, office, open, changes, box } = await connectedBoxes({ reply: { ...REPLY_ON, externalAudience } });
    const prepared = await office({ action: 'off', clear_texts: true });
    expect(textOf(prepared)).not.toMatch(/old words/);
    const card = await open(prepared);
    expect(card.text()).toMatch(/^Turn off your out-of-office reply\?/);
    expect(card.text()).toMatch(BOTH_GO);
    expect(card.text()).not.toContain('after this');
    expect(card.live()).toEqual(['Turn off', 'Keep it']);
    expect(changes()).toEqual([]);
    await card.press('Turn off');
    expect(changes()).toEqual([patchOf({ status: 'disabled', ...EMPTIED })]);
    // It was read back after the change.
    const last = h.calls.findLast(({ url }) => url.startsWith(GRAPH));
    expect(last).toMatchObject({ method: 'GET', url: expect.stringContaining('automaticRepliesSetting') });
    expect(card.text()).toMatch(/^Out-of-office is off, /);
    expect(card.text()).not.toContain('does not show it');
    expect(card.told[0]).toContain('is off. The saved texts are emptied, and who outside gets a reply stays as it was.');
    expect(box.reply).toEqual({ ...REPLY_ON, externalAudience, status: 'disabled', ...EMPTIED });
    expect(JSON.stringify(auditRows(h))).not.toMatch(/old words/);
  }
});

test('T-N9: "off" with others shows the new setting beside the one of now, and names that alone', async () => {
  const { office, open, changes, box } = await connectedBoxes({ reply: { ...REPLY_ON } });
  const card = await open(await office({ action: 'off', others: 'nobody' }));
  expect(card.text()).toMatch(/Others who get a reply\s*everyone\s*Others who get a reply after this\s*nobody/);
  expect(card.text()).not.toContain('emptied');
  await card.press('Turn off');
  expect(changes()).toEqual([patchOf({ status: 'disabled', externalAudience: 'none' })]);
  expect(card.told[0]).toContain('The texts stay saved in Outlook, and who outside gets a reply is now: nobody.');
  expect(box.reply).toEqual({ ...REPLY_ON, status: 'disabled', externalAudience: 'none' });
});

test('T-N9: where the reply is off already, a choice that changes something has a card of its own, and it stays off', async () => {
  for (const [choice, sent, shows] of [
    [{ clear_texts: true }, EMPTIED, BOTH_GO],
    [{ others: 'contacts' }, { externalAudience: 'contactsOnly' }, /Others who get a reply after this\s*only contacts of this account/],
    [{ clear_texts: true, others: 'nobody' }, { externalAudience: 'none', ...EMPTIED }, BOTH_GO],
  ] as const) {
    const { office, open, changes, box } = await connectedBoxes();
    const card = await open(await office({ action: 'off', ...choice }));
    expect(card.text()).toMatch(/^Change your saved out-of-office reply\?/);
    expect(card.text()).toMatch(/Set now\s*off/);
    expect(card.text()).toMatch(shows);
    expect(card.live()).toEqual(['Change', 'Keep it']);
    await card.press('Change');
    expect(changes()).toEqual([patchOf({ status: 'disabled', ...sent })]);
    expect(card.text()).toMatch(/^Out-of-office is changed, /);
    expect(card.told[0]).toMatch(/^The person pressed Change on the card\..*It stays off\./);
    expect(box.reply).toEqual({ ...REPLY_OFF, ...sent });
  }
  const kept = await connectedBoxes();
  const card = await kept.open(await kept.office({ action: 'off', clear_texts: true }));
  await card.press('Keep it');
  expect(card.text()).toMatch(/^Nothing was changed, /);
  expect(kept.changes()).toEqual([]);
});

test('T-N9: where the reply is off already and nothing would change, it is refused as before', async () => {
  const empty = { ...REPLY_OFF, internalReplyMessage: '<html><body>\n<p> </p></body></html>', externalReplyMessage: '' };
  for (const [reply, choice] of [
    [REPLY_OFF, {}],
    [REPLY_OFF, { others: 'everyone' }],
    [empty, { clear_texts: true }],
    [empty, { clear_texts: true, others: 'everyone' }],
  ] as const) {
    const { office, changes } = await connectedBoxes({ reply: { ...reply } });
    const answer = await office({ action: 'off', ...choice });
    expect(textOf(answer)).toBe(OFF_ALREADY);
    expect(keyOf(answer)).toBe('no-key');
    expect(changes()).toEqual([]);
  }
});

test('T-N9: only a text that is there is emptied, and one with a picture alone is shown as that', async () => {
  const { office, open, changes } = await connectedBoxes({
    reply: { ...REPLY_OFF, internalReplyMessage: '<p><img src="cid:a" alt="zz"></p>', externalReplyMessage: '<html><body></body></html>' },
  });
  const card = await open(await office({ action: 'off', clear_texts: true }));
  expect(card.text()).toMatch(/Text for colleagues, will be emptied\s*\[picture\]/);
  expect(card.text()).not.toContain('Text for others, will be emptied');
  await card.press('Change');
  expect(changes()).toEqual([patchOf({ status: 'disabled', internalReplyMessage: '' })]);
});

test('T-N9: a press after somebody changed any part of the setting does nothing', async () => {
  for (const reply of [REPLY_ON, REPLY_OFF]) {
    for (const changed of [
      { internalReplyMessage: '<p>newer words</p>' },
      // Not what the card showed as going for others, though nobody outside gets a reply.
      { externalReplyMessage: '<p>newer words for others</p>' },
      { externalAudience: 'contactsOnly' },
      { status: 'alwaysEnabled' },
    ]) {
      const { office, open, changes, box } = await connectedBoxes({ reply: { ...reply, externalAudience: 'none' } });
      const card = await open(await office({ action: 'off', clear_texts: true }));
      Object.assign(box.reply, changed);
      await card.press(reply === REPLY_ON ? 'Turn off' : 'Change');
      expect(card.text(), JSON.stringify(changed)).toMatch(/^Nothing was changed, /);
      expect(changes()).toEqual([]);
    }
  }
});

test('T-N9: where Microsoft took the change and still gives the old texts, that is said, and not that they are gone', async () => {
  const graph = ({ method }: OutboundCall) => (method === 'PATCH' ? Response.json({}) : undefined);
  const { office, open } = await connectedBoxes({}, { graph });
  const card = await open(await office({ action: 'off', clear_texts: true }));
  await card.press('Change');
  expect(card.text()).toMatch(/^Out-of-office is changed, .*does not show it as asked/s);
  expect(card.told[0]).toContain('does not show it as asked');
  expect(card.told[0]).not.toContain('are emptied');
});

test('T-N9: the choices are taken only with "off" and only in their form', async () => {
  quiet();
  const { h, office } = await connectedBoxes();
  for (const [args, why] of [
    [{ action: 'off', clear_texts: false }, /"clear_texts" must be true, or left out/],
    [{ action: 'off', clear_texts: 'zz' }, /"clear_texts" must be true, or left out/],
    [{ action: 'off', others: 'zz' }, /"others" must be nobody, contacts or everyone/],
    [{ action: 'off', text_for_colleagues: 'zz' }, /only for switching it on/],
    [{ ...TURN_ON, clear_texts: true }, /"clear_texts" is only for switching it off/],
    [{ action: 'show', clear_texts: true }, /only for switching it on or off/],
    [{ action: 'show', others: 'nobody' }, /only for switching it on or off/],
  ] as const) {
    const given = await office(args);
    expect(textOf(given), JSON.stringify(args)).toMatch(why);
    expect(textOf(given)).toMatch(/Nothing was done\.$/);
    expect(textOf(given)).not.toMatch(/zz/);
  }
  expect(h.calls).toEqual([]);
});
