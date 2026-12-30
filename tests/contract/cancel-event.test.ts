import { afterEach, expect, test, vi } from 'vitest';
import type { OutboundCall } from '../helpers.js';
import { changesAt } from '../sample-box.js';
import { changeSample } from '../sample-calendar.js';
import { callCard, keyOf, textOf } from '../sample-card.js';
import { connectedOwn, datesOn, onIt, ownEvent, ownMeeting, PEOPLE, SERIES } from '../sample-own.js';
import { auditRows, callTool } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const CANCEL = 'POST /me/events/a/cancel';
const PAST = { from: '2026-01-07T20:00Z', to: '2026-01-07T20:45Z' };
const isCancel = ({ method, url }: OutboundCall) => method === 'POST' && url.includes('/me/events/');

test('T-M10: a meeting is cancelled by the press alone, and the card shows it, who is told and the message', async () => {
  const far = { ...onIt('far'), emailAddress: { name: 'Sample far', address: 'far@other.test' } };
  const { h, cancel, open, changes } = await connectedOwn([ownMeeting({ attendees: [...PEOPLE, far] })]);
  const prepared = await cancel({ message: 'sorry, "another" day' });
  expect(textOf(prepared)).toMatch(/A card is waiting.*Nothing was done yet/s);
  expect(textOf(prepared)).not.toMatch(/subject|anna|sorry/);
  const card = await open(prepared);
  const text = card.text();
  expect(text).toMatch(/^Cancel this meeting\?/);
  for (const line of [
    /From\s*owner@sample\.test \(work\)/,
    /Attendees \(2\)\s*Sample anna <anna@sample\.test>, Sample far <far@other\.test>\s*outside/,
    /Optional\s*Sample ben <ben@sample\.test>/,
    /Room\s*Sample room <room@sample\.test>/,
    /Subject\s*old subject/,
    /Meeting\s*a single meeting/,
    /Time\s*Wed, Mar 11, 2037, 8:00\sPM to Wed, Mar 11, 2037, 8:45\sPM, W\. Europe Standard Time/,
    /Place\s*"old place"/,
    /Who is told\s*everybody named here/,
    /Message\s*"sorry, \\"another\\" day"/,
    /This can't be undone\./,
  ]) {
    expect(text).toMatch(line);
  }
  expect(card.live()).toEqual(['Cancel meeting', 'Keep it']);
  expect(changes()).toEqual([]);

  await card.press('Cancel meeting');
  expect(changes()).toEqual([{ what: CANCEL, body: { Comment: 'sorry, "another" day' } }]);
  expect(card.text()).toMatch(/^Meeting cancelled, /);
  expect(card.live()).toEqual([]);
  expect(card.told).toEqual([expect.stringMatching(/^The person pressed Cancel meeting on the card\. /)]);
  expect(card.told[0]).not.toMatch(/subject|anna|sorry/);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_card_press', outcome: 'done', approval: 'card', itemIds: ['a'] });
  expect(JSON.stringify(auditRows(h))).not.toMatch(/subject|anna|sorry/);
});

test('T-M10: Keep it changes nothing, and without a message none is sent', async () => {
  const { cancel, open, changes } = await connectedOwn([ownMeeting()]);
  const kept = await open(await cancel());
  expect(kept.text()).toMatch(/Message\s*none/);
  await kept.press('Keep it');
  expect(kept.text()).toMatch(/^Nothing was changed, /);
  expect(changes()).toEqual([]);
  await (await open(await cancel())).press('Cancel meeting');
  expect(changes()).toEqual([{ what: CANCEL, body: {} }]);
});

test('T-M10: a series is named as such in the title and the button, with the dates still to come', async () => {
  const { cancel, open, changes } = await connectedOwn([ownMeeting(SERIES), ...datesOn('2037-03-11', '2037-06-03', '2037-03-18')]);
  const card = await open(await cancel());
  expect(card.text()).toMatch(/^Cancel the whole series\?/);
  expect(card.text()).toMatch(/Meeting\s*the whole series, which repeats every week on Wednesday, from 2037-03-11 until 2037-06-03/);
  expect(card.text()).toMatch(/Still to come\s*3 dates, the first on Wed 2037-03-11, the last on Wed 2037-06-03/);
  expect(card.text()).toMatch(/Who is told\s*everybody named here/);
  expect(card.text()).toContain("This can't be undone.");
  expect(card.text()).not.toContain('already past');
  expect(card.live()).toEqual(['Cancel series', 'Keep it']);
  await card.press('Cancel series');
  expect(changes()).toEqual([{ what: CANCEL, body: {} }]);
  expect(card.text()).toMatch(/^Series cancelled, /);
  expect(card.told[0]).toMatch(/^The person pressed Cancel series on the card\. .*whole series/);
});

test('T-M10: somebody who was added to single dates of a series is on its card, and it never claims to name everybody where that is not known', async () => {
  const more = /Who is told\s*everybody named here, and maybe others who were added to a date that is past or was not looked at/;
  const [first = ownMeeting(), second = ownMeeting()] = datesOn('2037-03-11', '2037-03-18');
  const far = { ...onIt('far'), emailAddress: { name: 'Sample far', address: 'far@other.test' } };
  const added = [first, { ...second, type: 'exception', attendees: [...PEOPLE, far] }];
  const { cancel, open, changes } = await connectedOwn([ownMeeting(SERIES), ...added]);
  const card = await open(await cancel());
  expect(card.text()).toMatch(/On single dates\s*Sample far <far@other\.test>\s*outside/);
  expect(card.text()).toMatch(/Attendees\s*Sample anna <anna@sample\.test>\s*Optional/);
  expect(card.text()).not.toMatch(more);
  // Somebody else is added to a date after the card.
  changeSample(first, { attendees: [...PEOPLE, onIt('dora')] });
  await card.press('Cancel series');
  expect(changes()).toEqual([]);

  const noEnd = { ...SERIES, recurrence: { ...SERIES.recurrence, range: { type: 'noEnd', startDate: '2037-03-11' } } };
  for (const events of [
    [ownMeeting(noEnd), first],
    [ownMeeting(SERIES), { ...second, attendees: undefined }],
  ]) {
    const other = await connectedOwn(events);
    expect((await other.open(await other.cancel())).text()).toMatch(more);
  }
});

test('T-M10: the card of a long series that has begun is the same after midnight', async () => {
  vi.useFakeTimers({ toFake: ['Date'], now: Date.parse('2036-12-01T23:58:00Z') });
  const range = { type: 'endDate', startDate: '2026-01-07', endDate: '2090-01-01' };
  const { cancel, press, changes } = await connectedOwn([ownMeeting({ ...SERIES, ...PAST, recurrence: { ...SERIES.recurrence, range } }), ...datesOn('2037-03-11')]);
  const key = keyOf(await cancel());
  vi.setSystemTime(Date.parse('2036-12-02T00:01:00Z'));
  expect((await press(key, 'send')).isError).toBeUndefined();
  expect(changes()).toHaveLength(1);
});

test('T-M10: one date of a series says so, and only that one is cancelled', async () => {
  const { cancel, open, changes } = await connectedOwn([ownMeeting(SERIES), ...datesOn('2037-03-11', '2037-03-18')]);
  const card = await open(await cancel({ event_id: 'a-1' }));
  expect(card.text()).toMatch(/^Cancel this meeting\?/);
  expect(card.text()).toMatch(/Meeting\s*one date of a repeating meeting/);
  expect(card.text()).toMatch(/Wed, Mar 18, 2037/);
  expect(card.text()).not.toContain('Still to come');
  await card.press('Cancel meeting');
  expect(changes().map(({ what }) => what)).toEqual(['POST /me/events/a-1/cancel']);
});

test('T-M10: the dates of a series that has begun, has no end, goes on for long or has very many are told as far as they are known', async () => {
  vi.useFakeTimers({ toFake: ['Date'], now: Date.parse('2036-12-01T06:00:00Z') });
  const range = (more: object) => ({ ...SERIES, recurrence: { ...SERIES.recurrence, range: { startDate: '2037-03-11', ...more } } });
  const days = ['2037-03-11', '2037-03-18'];
  const many = Array.from({ length: 12 }, (_, i) => `2037-04-${String(i + 1).padStart(2, '0')}`);
  for (const [fields, dates, perPage, words, hasBegun] of [
    [{ ...SERIES, ...PAST }, days, 1000, /Still to come\s*2 dates, the first on Wed 2037-03-11, the last on Wed 2037-03-18/, true],
    [SERIES, ['2037-03-18'], 1000, /Still to come\s*1 date, on Wed 2037-03-18/, false],
    [range({ type: 'numbered', numberOfOccurrences: 3 }), days, 1000, /Still to come\s*2 dates, the first on/, false],
    [range({ type: 'noEnd' }), days, 1000, /Still to come\s*every date from now on, as it has no end/, false],
    [range({ type: 'endDate', endDate: '2090-01-01' }), days, 1000, /Still to come\s*2 dates up to 2040-12-31, and there may be more after that/, false],
    [range({ type: 'numbered', numberOfOccurrences: 300 }), days, 1000, /Still to come\s*2 dates up to 2040-12-31, and there may be more after that/, false],
    [SERIES, many, 1, /Still to come\s*more than 10 dates/, false],
  ] as const) {
    const { cancel, open } = await connectedOwn([ownMeeting(fields), ...datesOn(...dates)], { perPage });
    const text = (await open(await cancel())).text();
    expect(text).toMatch(words);
    expect(text.includes('already past')).toBe(hasBegun);
  }
});

test('T-M10: what this account did not organize, is over, is cancelled already or has nobody else on it is refused without a card', async () => {
  const own = onIt('owner', 'required', 'organizer');
  for (const [events, why] of [
    [[ownMeeting({ isOrganizer: false })], /somebody else organized.*cec_answer_invite/],
    [[ownMeeting({ isOrganizer: undefined })], /somebody else organized/],
    [[ownMeeting({ isCancelled: true })], /is cancelled/],
    [[ownMeeting(PAST)], /is over/],
    [[ownMeeting({ ...SERIES, ...PAST })], /is over/],
    [[ownEvent()], /[Nn]obody else is on.*Outlook/],
    [[ownEvent({ attendees: [own] })], /[Nn]obody else is on.*Outlook/],
    [[ownEvent({ attendees: undefined })], /does not say who is on/],
    [[], /no event with this ID/],
  ] as const) {
    const { cancel, changes, h } = await connectedOwn(events);
    const answer = await cancel({ message: 'sorry' });
    expect(answer.isError, String(why)).toBe(true);
    expect(answer._meta?.['cec/key']).toBeUndefined();
    expect(textOf(answer)).toMatch(why);
    expect(textOf(answer)).toMatch(/Nothing was done\.$/);
    expect(textOf(answer)).not.toMatch(/Sample|old |sorry/);
    expect(changes()).toEqual([]);
    expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_cancel_event', outcome: 'refused-input' });
  }
  // A meeting that runs now is not over.
  const moment = (minutes: number) => new Date(Date.now() + minutes * 60_000).toISOString();
  const { cancel } = await connectedOwn([ownMeeting({ from: moment(-10), to: moment(10) })]);
  expect(keyOf(await cancel())).not.toBe('no-key');
});

test('T-M10: one meeting for each card, and only with the card and its own switch', async () => {
  const { h, token, cancel } = await connectedOwn([ownMeeting()]);
  for (const args of [
    { event_id: undefined },
    { event_id: ['a', 'b'] },
    { event_id: '../zz' },
    { event_ids: ['a', 'b'] },
    { message: 'zz\nzz' },
    { message: 1 },
    { message: 'z'.repeat(1001) },
  ]) {
    const text = textOf(await cancel(args));
    expect(text, JSON.stringify(args)).toMatch(/Nothing was done\.$/);
    expect(text).not.toMatch(/zz/);
  }
  expect(h.calls).toEqual([]);
  // An app without the card gets the page.
  expect((await callTool(h, token, 'cec_cancel_event', { alias: 'work', event_id: 'a' })).text).toContain('/approvals/');
  expect(changesAt(h)).toEqual([]);
  for (const options of [{ cancelEnabled: false }, { invitesEnabled: false }]) {
    const off = await connectedOwn([ownMeeting()], options);
    await expect(callCard(off.h, off.token, 'cec_cancel_event', { alias: 'work', event_id: 'a' })).rejects.toThrow('Unknown tool');
    expect(off.changes()).toEqual([]);
  }
});

test('T-M10: a meeting that differs from the card at the press is left alone, and a card cancels once', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  for (const [name, fields] of Object.entries({
    subject: { subject: 'other subject' },
    time: { from: '2037-03-11T20:00Z', to: '2037-03-11T20:45Z' },
    'somebody added': { attendees: [...PEOPLE, onIt('dora')] },
    'nobody on it': { attendees: [] },
    'another organizer': { isOrganizer: false },
    over: PAST,
    series: SERIES,
  })) {
    const event = ownMeeting();
    const { cancel, open, changes } = await connectedOwn([event, ...datesOn('2037-03-11')]);
    const card = await open(await cancel());
    changeSample(event, fields);
    await card.press('Cancel meeting');
    expect(card.text(), name).toMatch(/^Nothing was changed, /);
    expect(card.live(), name).toEqual([]);
    expect(changes(), name).toEqual([]);
  }
  // A date of the series is gone: the card said how many there were.
  const [first = ownMeeting(), ...others] = datesOn('2037-03-11', '2037-03-18');
  const series = await connectedOwn([ownMeeting(SERIES), first, ...others]);
  const card = await series.open(await series.cancel());
  changeSample(first, { isCancelled: true });
  await card.press('Cancel series');
  expect(series.changes()).toEqual([]);

  const once = await connectedOwn([ownMeeting()]);
  const key = keyOf(await once.cancel());
  expect((await once.press(key, 'send')).isError).toBeUndefined();
  expect((await once.press(key, 'send')).isError).toBe(true);
  expect(once.changes()).toHaveLength(1);
});

test('T-M10: a cancelling that may have been done says so, is not tried again, and nothing of the meeting is in the log', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const { h, cancel, open, changes } = await connectedOwn([ownMeeting()], { graph: (call) => (isCancel(call) ? new Response(null, { status: 503 }) : undefined) });
  const card = await open(await cancel({ message: 'sorry' }));
  await card.press('Cancel meeting');
  expect(card.text()).toMatch(/^Not finished, .*calendar/s);
  expect(changes()).toHaveLength(1);
  expect(JSON.stringify([errors.mock.calls, auditRows(h)])).not.toMatch(/subject|anna|old|sorry|sample\.test/);
});
