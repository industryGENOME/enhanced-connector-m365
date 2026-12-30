import { afterEach, expect, test, vi } from 'vitest';
import type { OutboundCall } from '../helpers.js';
import { keyOf, textOf } from '../sample-card.js';
import { connectedBoxes, REPLY_OFF, REPLY_ON, TURN_ON } from '../sample-mailbox.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { auditRows, callTool } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const isPatch = ({ method }: OutboundCall) => method === 'PATCH';
/** All that is sent for `TURN_ON`: times in UTC, and texts as page code that shows them as they were written. */
const SETTING = {
  status: 'scheduled',
  externalAudience: 'all',
  scheduledStartDateTime: { dateTime: '2037-03-11T19:00:00', timeZone: 'UTC' },
  scheduledEndDateTime: { dateTime: '2037-03-13T19:00:00', timeZone: 'UTC' },
  internalReplyMessage: 'I am away.<br>Ask &lt;Anna&gt; &amp; Ben.',
  externalReplyMessage: 'Away until Friday.',
};
const patchOf = (automaticRepliesSetting: object) => ({ what: 'PATCH /me/mailboxSettings', body: { automaticRepliesSetting } });

test('T-M12: switching it on shows both texts, who the others are and the times, and only the press does it', async () => {
  const { h, office, open, changes } = await connectedBoxes();
  const prepared = await office(TURN_ON);
  expect(textOf(prepared)).toMatch(/A card is waiting.*Nothing was done yet/s);
  expect(textOf(prepared)).not.toMatch(/away|Anna|old words/i);
  const card = await open(prepared);
  expect(card.text()).toMatch(/^Turn on this out-of-office reply\?/);
  for (const line of [
    /From\s*owner@sample\.test \(work\)/,
    /Start\s*Wed, Mar 11, 2037, 3:00\sPM, America\/New_York/,
    /End\s*Fri, Mar 13, 2037, 3:00\sPM, America\/New_York/,
    /Others who get a reply\s*everyone/,
    /Set now\s*off/,
    /Text for colleagues\s*I am away\.\nAsk <Anna> & Ben\./,
    /Text for others\s*Away until Friday\./,
  ]) {
    expect(card.text()).toMatch(line);
  }
  expect(card.live()).toEqual(['Turn on', "Don't"]);
  expect(changes()).toEqual([]);
  await card.press('Turn on');
  // The one setting, and nothing else of the mailbox.
  expect(changes()).toEqual([patchOf(SETTING)]);
  expect(card.text()).toMatch(/^Out-of-office is on, /);
  expect(card.text()).not.toContain('does not show it');
  expect(card.told).toEqual([expect.stringMatching(/^The person pressed Turn on on the card\. /)]);
  expect(card.told[0]).not.toMatch(/I am away|Anna/i);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_card_press', outcome: 'done', approval: 'card', itemIds: [] });
  expect(JSON.stringify(auditRows(h))).not.toMatch(/away|Anna|old words/i);
});

test('T-M12: for contacts alone or for nobody else the card says so, and for nobody the old text for others stays as it is', async () => {
  const contacts = await connectedBoxes();
  const card = await contacts.open(await contacts.office({ ...TURN_ON, others: 'contacts' }));
  expect(card.text()).toMatch(/Others who get a reply\s*only contacts of this account/);
  await card.press('Turn on');
  expect(contacts.changes()).toEqual([patchOf({ ...SETTING, externalAudience: 'contactsOnly' })]);

  const nobody = await connectedBoxes();
  const own = await nobody.open(await nobody.office({ ...TURN_ON, others: 'nobody', text_for_others: undefined }));
  expect(own.text()).toMatch(/Others who get a reply\s*nobody/);
  expect(own.text()).not.toContain('Text for others');
  await own.press('Turn on');
  const { externalReplyMessage, ...rest } = SETTING;
  expect(externalReplyMessage).toBeTruthy();
  expect(nobody.changes()).toEqual([patchOf({ ...rest, externalAudience: 'none' })]);
});

test('T-M12: without an end it is refused, and so is everything else that is missing, wrong or too much', async () => {
  const { h, office, token } = await connectedBoxes();
  for (const [args, why] of [
    [{ end: undefined }, /"end" is required, so that no reply runs on unseen/],
    [{ end: '' }, /"end"/],
    [{ end: '2037-03-11T15:00' }, /end must be after the start/],
    [{ start: '2026-01-05T08:00', end: '2026-01-06T08:00' }, /end is in the past/],
    [{ end: '2040-03-13T15:00' }, /at most one year/],
    [{ start: undefined }, /"start" and "end" must be/],
    [{ time_zone: 'EST' }, /"time_zone" must be/],
    [{ text_for_colleagues: undefined }, /"text_for_colleagues"/],
    [{ text_for_colleagues: ' \n' }, /"text_for_colleagues"/],
    [{ text_for_colleagues: 'z'.repeat(20_001) }, /"text_for_colleagues"/],
    [{ text_for_others: undefined }, /"text_for_others"/],
    [{ others: undefined }, /"others" must be nobody, contacts or everyone/],
    [{ others: 'zz' }, /"others" must be/],
    [{ others: 'constructor' }, /"others" must be/],
    [{ others: 'nobody' }, /leave out "text_for_others"/],
    [{ action: undefined }, /"action" must be show, on or off/],
    [{ action: 'zz' }, /"action" must be/],
    [{ action: 'off' }, /only for switching it on/],
    [{ action: 'show' }, /only for switching it on/],
    [{ working_hours: 'zz' }, /This tool takes/],
  ] as const) {
    const given = await office({ ...TURN_ON, ...args });
    expect(given.isError, String(why)).toBe(true);
    expect(textOf(given)).toMatch(why);
    expect(textOf(given)).toMatch(/Nothing was done\.$/);
    expect(textOf(given)).not.toMatch(/zz/);
    expect(keyOf(given)).toBe('no-key');
  }
  expect(h.calls).toEqual([]);
  // Any other client gets the page.
  expect((await callTool(h, token, 'cec_out_of_office', { alias: 'work', ...TURN_ON })).text).toContain('/approvals/');
});

test('T-M12: one whose start is past can be switched on, as a start may pass while the card waits', async () => {
  const { office, open, changes } = await connectedBoxes();
  const end = new Date(Date.now() + 86_400_000).toISOString().slice(0, 16);
  const card = await open(await office({ ...TURN_ON, start: '2026-01-05T08:00', end, time_zone: 'UTC' }));
  await card.press('Turn on');
  expect(changes()).toHaveLength(1);
});

test('T-M12: switching it off shows the reply that is set, and changes nothing but that', async () => {
  const { office, open, changes, box } = await connectedBoxes({ reply: { ...REPLY_ON } });
  const prepared = await office({ action: 'off' });
  expect(textOf(prepared)).not.toMatch(/old words/);
  const card = await open(prepared);
  expect(card.text()).toMatch(/^Turn off your out-of-office reply\?/);
  for (const line of [
    /Set now\s*on for a set time/,
    /Start\s*Wed, Mar 11, 2037, 7:00\sPM, UTC/,
    /End\s*Fri, Mar 13, 2037, 7:00\sPM, UTC/,
    /Others who get a reply\s*everyone/,
    /Text for colleagues\s*old words & more\nsecond line/,
    /Text for others\s*old words for others/,
  ]) {
    expect(card.text()).toMatch(line);
  }
  expect(card.live()).toEqual(['Turn off', 'Keep it']);
  await card.press('Turn off');
  expect(changes()).toEqual([patchOf({ status: 'disabled' })]);
  expect(card.text()).toMatch(/^Out-of-office is off, /);
  expect(box.reply).toEqual({ ...REPLY_ON, status: 'disabled' });
  // There is nothing to switch off any more.
  expect(textOf(await office({ action: 'off' }))).toBe('Out-of-office is off already. Nothing was done.');
});

test("T-M12: Keep it and Don't change nothing, and neither does a press after the setting changed", async () => {
  for (const [args, button, press] of [
    [TURN_ON, "Don't", 'Turn on'],
    [{ action: 'off' }, 'Keep it', 'Turn off'],
  ] as const) {
    const { office, open, changes, box } = await connectedBoxes({ reply: { ...REPLY_ON } });
    const kept = await open(await office(args));
    expect(kept.text()).toMatch(/Set now\s*on for a set time/);
    await kept.press(button);
    expect(kept.text()).toMatch(/^Nothing was changed, /);
    const late = await open(await office(args));
    box.reply.internalReplyMessage = '<p>newer words</p>';
    await late.press(press);
    expect(late.text()).toMatch(/^Nothing was changed, /);
    expect(changes()).toEqual([]);
  }
});

test('T-M12: "show" gives what is set to Claude, wrapped, without a card, and also on a read-only account', async () => {
  const { h, office, changes, setReadOnly } = await connectedBoxes({ reply: { ...REPLY_ON } });
  for (const readOnly of ['off', 'on'] as const) {
    await setReadOnly('work', readOnly);
    const answer = await office({ action: 'show' });
    expect(answer.isError).toBeUndefined();
    expect(keyOf(answer)).toBe('no-key');
    const text = textOf(answer).replaceAll('\u202F', ' ');
    expect(ownPart(text)).toBe('This is the out-of-office reply of "work". Nothing was changed.');
    expect(wrapped(text).split('\n')).toEqual([
      'Set now: on for a set time',
      'Start: Wed, Mar 11, 2037, 7:00 PM, UTC',
      'End: Fri, Mar 13, 2037, 7:00 PM, UTC',
      'Others who get a reply: everyone',
      '',
      'Text for colleagues:',
      'old words & more',
      'second line',
      '',
      'Text for others:',
      'old words for others',
    ]);
    expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_out_of_office', outcome: 'done', approval: 'none', itemIds: [] });
  }
  // Switching it is still refused there.
  expect(textOf(await office(TURN_ON))).toContain('"work" is read-only.');
  expect(changes()).toEqual([]);
});

test('T-M12: one without an end, and one that Microsoft gives in part, are told as they are', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const always = await connectedBoxes({ reply: { ...REPLY_OFF, status: 'alwaysEnabled' } });
  const text = textOf(await always.office({ action: 'show' }));
  expect(text).toContain('Set now: on, with no end');
  expect(text).not.toMatch(/Start:|End:/);
  const part = await connectedBoxes({ reply: { status: 'scheduled', externalAudience: 'zznew' } });
  const told = textOf(await part.office({ action: 'show' }));
  expect(told).toMatch(/Start: not given\nEnd: not given\nOthers who get a reply: not known/);
  expect(told).toMatch(/Text for colleagues:\n\(empty\)/);
  const odd = await connectedBoxes({ reply: { status: 'zznew' } });
  for (const args of [{ action: 'show' }, { action: 'off' }, TURN_ON]) {
    expect(textOf(await odd.office(args))).toBe('Microsoft did not give the out-of-office setting. Nothing was changed.');
  }
});

/** Microsoft's answers when the setting is read: whatever `given` holds at that time. */
const readAs = (given: { reply: object }) => (call: OutboundCall) =>
  call.method === 'GET' && call.url.includes('automaticRepliesSetting') ? Response.json(given.reply) : undefined;

test('T-M12: a change that was taken, but comes back without its times, is told as not shown as asked', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const given: { reply: object } = { reply: REPLY_OFF };
  const { office, open, changes } = await connectedBoxes({}, { graph: readAs(given) });
  const card = await open(await office(TURN_ON));
  // The press reads it twice: once more before the change, and once after it.
  Object.defineProperty(given, 'reply', {
    get: () => (changes().length === 0 ? REPLY_OFF : { ...SETTING, scheduledStartDateTime: null, scheduledEndDateTime: null }),
  });
  await card.press('Turn on');
  expect(changes()).toHaveLength(1);
  expect(card.text()).toMatch(/^Out-of-office is on, .*does not show it as asked/s);
  expect(card.told[0]).toMatch(/does not show it as asked/);
});

test('T-M12: times that have no effect may change between the card and the press, and those that have one may not', async () => {
  const later = { scheduledStartDateTime: REPLY_ON.scheduledStartDateTime, scheduledEndDateTime: REPLY_ON.scheduledEndDateTime };
  for (const [status, sent] of [
    ['disabled', 1],
    ['alwaysEnabled', 1],
    ['scheduled', 0],
  ] as const) {
    const given: { reply: object } = { reply: { ...REPLY_OFF, status } };
    const { office, open, changes } = await connectedBoxes({}, { graph: readAs(given) });
    const card = await open(await office(TURN_ON));
    given.reply = { ...REPLY_OFF, status, ...later };
    await card.press('Turn on');
    expect(changes(), status).toHaveLength(sent);
  }
});

test('T-M12: the card for switching it off shortens a long text, and does not say that it is sent', async () => {
  const { office, open } = await connectedBoxes({ reply: { ...REPLY_ON, internalReplyMessage: 'a'.repeat(2000) } });
  const card = await open(await office({ action: 'off' }));
  expect(card.text()).toContain('Not shown: 500 more characters.');
  expect(card.text()).not.toContain('is sent');
});

test('T-M12: a change that Microsoft refuses is told as not made, one that may be made as not certain, and one that is not seen after it as that', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  for (const [status, title, told] of [
    [400, /^Nothing was changed, /, /did not take the change.*Nothing was done/],
    [503, /^Not finished, .*Outlook/s, /may or may not/],
    // Microsoft says yes, and still gives the old setting.
    [200, /^Out-of-office is on, .*does not show it as asked/s, /does not show it as asked/],
  ] as const) {
    const graph = (call: OutboundCall) => (isPatch(call) ? new Response(status === 200 ? '{}' : null, { status }) : undefined);
    const { h, office, open, changes } = await connectedBoxes({}, { graph });
    const card = await open(await office(TURN_ON));
    await card.press('Turn on');
    expect(card.text()).toMatch(title);
    expect(card.told[0]).toMatch(told);
    expect(changes()).toHaveLength(1);
    expect(JSON.stringify([errors.mock.calls, auditRows(h)])).not.toMatch(/I am away|Anna|old words/i);
  }
});
