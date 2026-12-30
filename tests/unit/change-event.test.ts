import { afterEach, expect, test, vi } from 'vitest';
import type { OutboundCall } from '../helpers.js';
import { changesAt } from '../sample-box.js';
import { changeSample } from '../sample-calendar.js';
import { keyOf, textOf } from '../sample-card.js';
import { connectedOwn, onIt, ownEvent, ownMeeting, PEOPLE, SERIES } from '../sample-own.js';
import { auditRows, callTool } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const TIME = { start: '2037-03-12T09:00', end: '2037-03-12T10:30', time_zone: 'America/New_York' };
const PATCH = 'PATCH /me/events/a';
const added = (address: string, type = 'required') => ({ emailAddress: { address }, type });
/** So many made-up addresses that begin with this. */
const many = (start: string, count: number) => Array.from({ length: count }, (_, i) => `${start}${i}@sample.test`);

test('T-M8: where people change the whole list goes along as Microsoft gave it, with the change in it', async () => {
  // Somebody with no address, and a kind that is not known here: they stay as well.
  const odd = [{ type: 'required', status: { response: 'none' }, emailAddress: { name: 'Sample Nameless' } }, onIt('list', 'zzkind')];
  const { change, open, changes, h } = await connectedOwn([ownMeeting({ attendees: [...PEOPLE, ...odd] })]);
  const card = await open(
    await change({ add_attendees: ['carl@sample.test'], add_optional: ['far@other.test'], add_rooms: ['hall@sample.test'], remove: ['BEN@sample.test'] }),
  );
  const text = card.text();
  expect(text).toMatch(/^Change this meeting\?/);
  expect(text).toMatch(/From\s*owner@sample\.test \(work\)/);
  expect(text).toMatch(/Attendees \(2\)\s*Sample anna <anna@sample\.test>, Sample Nameless/);
  expect(text).toMatch(/Room\s*Sample room <room@sample\.test>/);
  expect(text).toMatch(/Others\s*Sample list <list@sample\.test>/);
  expect(text).toMatch(/Added\s*carl@sample\.test/);
  expect(text).toMatch(/Added as optional\s*far@other\.test\s*outside/);
  expect(text).toMatch(/Added room\s*hall@sample\.test/);
  expect(text).toMatch(/Taken off\s*Sample ben <ben@sample\.test>/);
  expect(text).toMatch(/Who hears of it\s*everybody named here/);
  expect(card.live()).toEqual(['Change', "Don't"]);
  expect(changes()).toEqual([]);

  await card.press('Change');
  expect(changes()).toEqual([
    {
      what: PATCH,
      body: { attendees: [PEOPLE[0], PEOPLE[2], ...odd, added('carl@sample.test'), added('far@other.test', 'optional'), added('hall@sample.test', 'resource')] },
    },
  ]);
  expect(card.text()).toMatch(/^Meeting changed, /);
  expect(card.live()).toEqual([]);
  expect(card.told).toEqual([expect.stringMatching(/^The person pressed Change on the card\. .*not booked until it has accepted\./)]);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_card_press', outcome: 'done', approval: 'card', itemIds: ['a'] });
});

test('T-M8: a change names only what changes, and the card shows old and new for each and who is on it', async () => {
  const time = (value: string) => ({ dateTime: `${value}:00`, timeZone: 'America/New_York' });
  const before = /Time before\s*Wed, Mar 11, 2037, 3:00\sPM to Wed, Mar 11, 2037, 3:45\sPM, America\/New_York/;
  const after = /Time after\s*Thu, Mar 12, 2037, 9:00\sAM to Thu, Mar 12, 2037, 10:30\sAM, America\/New_York/;
  const same = /Time\s*Wed, Mar 11, 2037, 8:00\sPM to .*W\. Europe Standard Time/;
  for (const [args, body, shown, unchanged] of [
    [{ subject: 'new subject' }, { subject: 'new subject' }, [/Subject before\s*"old subject"/, /Subject after\s*"new subject"/, same], /Time before|Place before/],
    [{ place: 'new place' }, { location: { displayName: 'new place' } }, [/Place before\s*"old place"/, /Place after\s*"new place"/, /Subject\s*old subject/], /Time before|Subject before/],
    [{ place: '' }, { location: { displayName: '' } }, [/Place after\s*none/], /Subject before/],
    [TIME, { start: time(TIME.start), end: time(TIME.end) }, [before, after, /Place\s*"old place"/], /Place before|Subject before/],
  ] as const) {
    const { change, open, changes } = await connectedOwn([ownMeeting()]);
    const card = await open(await change(args));
    for (const line of [...shown, /Meeting\s*a single meeting/, /Attendees\s*Sample anna/, /Optional\s*Sample ben/, /Room\s*Sample room/]) expect(card.text()).toMatch(line);
    expect(card.text()).not.toMatch(unchanged);
    await card.press('Change');
    expect(changes()).toEqual([{ what: PATCH, body }]);
  }
});

test('T-M8: the text of a meeting is never sent, and the refusal says why', async () => {
  const { h, change } = await connectedOwn([ownMeeting({ isOnlineMeeting: true, onlineMeeting: { joinUrl: 'x' } })]);
  for (const args of [{ body: 'zz' }, { subject: 'x', body: 'zz' }]) {
    const answer = await change(args);
    expect(answer.isError).toBe(true);
    expect(textOf(answer)).toMatch(/keeps the link inside the text.*Nothing was done\.$/);
    expect(textOf(answer)).not.toContain('zz');
  }
  expect(h.calls).toEqual([]);
});

test('T-M8: an event that changed after the card changes nothing', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  for (const [name, fields] of Object.entries({
    subject: { subject: 'other subject' },
    place: { location: { displayName: 'other place' } },
    time: { from: '2037-03-11T20:00Z', to: '2037-03-11T20:45Z' },
    'somebody added': { attendees: [...PEOPLE, onIt('dora')] },
    'somebody gone': { attendees: PEOPLE.slice(1) },
    'another kind': { attendees: [onIt('anna', 'optional'), ...PEOPLE.slice(1)] },
    'online meeting': { isOnlineMeeting: true },
    cancelled: { isCancelled: true },
    'another organizer': { isOrganizer: false },
    series: SERIES,
  })) {
    const event = ownMeeting();
    const { change, open, changes } = await connectedOwn([event]);
    const card = await open(await change({ place: 'new place' }));
    changeSample(event, fields);
    await card.press('Change');
    expect(card.text(), name).toMatch(/^Nothing was changed, /);
    expect(card.live(), name).toEqual([]);
    expect(changes(), name).toEqual([]);
  }
  // Only their answers changed: that is not on the card, and the list goes along as it is now.
  const event = ownMeeting();
  const { change, press, changes } = await connectedOwn([event]);
  const key = keyOf(await change({ remove: ['ben@sample.test'] }));
  const now = [onIt('anna', 'required', 'declined'), PEOPLE[1], PEOPLE[2]];
  changeSample(event, { attendees: now });
  expect((await press(key, 'send')).isError).toBeUndefined();
  expect(changes()).toEqual([{ what: PATCH, body: { attendees: [now[0], now[2]] } }]);
});

test('T-M8: a change in the last moment is stopped by the version, where Microsoft looks at it', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const event = ownMeeting();
  const graph = ({ method }: OutboundCall) => {
    if (method === 'PATCH') changeSample(event, { attendees: [...PEOPLE, onIt('dora')] });
    return undefined;
  };
  const { change, open } = await connectedOwn([event], { graph });
  const card = await open(await change({ remove: ['ben@sample.test'] }));
  await card.press('Change');
  expect(card.text()).toMatch(/^Nothing was changed, /);
  expect(event.attendees).toHaveLength(4);
});

test('T-M8: the card says whether it is one date or the whole series', async () => {
  const time = (day: string) => ({ start: `${day}T16:00`, end: `${day}T17:00`, time_zone: 'America/New_York' });
  for (const [fields, meeting] of [
    [SERIES, /Meeting\s*the whole series, which repeats every week on Wednesday, from 2037-03-11 until 2037-06-03/],
    [{ type: 'occurrence', seriesMasterId: 'm' }, /Meeting\s*one date of a repeating meeting/],
    [{ type: 'exception', seriesMasterId: 'm' }, /Meeting\s*one date of a repeating meeting/],
  ] as const) {
    const { change, open, changes } = await connectedOwn([ownMeeting(fields)]);
    const card = await open(await change(time('2037-03-11')));
    expect(card.text()).toMatch(meeting);
    expect(card.text().includes('changed by itself')).toBe(fields === SERIES);
    await card.press('Change');
    expect(changes()).toHaveLength(1);
  }
  // A series that has begun: its first day is past, and its time can change all the same.
  const { change, changes } = await connectedOwn([ownMeeting({ ...SERIES, from: '2026-01-07T20:00Z', to: '2026-01-07T21:00Z' })]);
  expect(textOf(await change(time('2026-01-07')))).toContain('A card is waiting');
  expect(textOf(await change(time('2026-01-14')))).toMatch(/first day of the series.*Nothing was done\.$/);
  const single = await connectedOwn([ownMeeting()]);
  expect(textOf(await single.change(time('2026-01-07')))).toMatch(/in the past.*Nothing was done\.$/);
  expect([...changes(), ...single.changes()]).toEqual([]);
});

test('T-M8: a new time of a series in another time zone than its own shows both zones', async () => {
  const card = async (zone: string | undefined, wish: Record<string, unknown>) => {
    const recurrence = { ...SERIES.recurrence, range: { ...SERIES.recurrence.range, recurrenceTimeZone: zone } };
    const { change, open } = await connectedOwn([ownMeeting({ ...SERIES, recurrence })]);
    return (await open(await change(wish))).text();
  };
  const time = { start: '2037-03-11T21:00', end: '2037-03-11T22:00', time_zone: 'Europe/Berlin' };
  expect(await card('America/New_York', time)).toMatch(/Time zone before\s*"America\/New_York"\s*Time zone after\s*Europe\/Berlin/);
  expect(await card(undefined, time)).toMatch(/Time zone before\s*not given\s*Time zone after\s*Europe\/Berlin/);
  expect(await card('Europe/Berlin', time)).not.toContain('Time zone');
  expect(await card('America/New_York', { place: 'new place' })).not.toContain('Time zone');
});

test('T-M8: what cannot be changed here is refused without a card', async () => {
  const rooms = [1, 2, 3, 4, 5].map((n) => onIt(`room${n}`, 'resource'));
  for (const [fields, args, why] of [
    [{ isOrganizer: false }, { subject: 'x' }, /somebody else organized.*cec_answer_invite/],
    [{ isCancelled: true }, { subject: 'x' }, /cancelled/],
    [{ from: '2037-03-11', to: '2037-03-12', isAllDay: true }, TIME, /whole days/],
    [{}, { subject: 'old subject', place: 'old place' }, /nothing to change/],
    [{}, { add_attendees: ['ANNA@sample.test'] }, /Entry 1 of "add_attendees" is on it already/],
    [{}, { remove: ['anna@sample.test', 'nobody@sample.test'] }, /Entry 2 of "remove" is not on it/],
    [{ attendees: rooms }, { add_rooms: ['hall@sample.test'] }, /at most 5 rooms/],
  ] as const) {
    const { change, changes } = await connectedOwn([ownMeeting(fields)]);
    const answer = await change(args);
    expect(answer.isError, String(why)).toBe(true);
    expect(answer._meta?.['cec/key']).toBeUndefined();
    expect(textOf(answer)).toMatch(why);
    expect(textOf(answer)).toMatch(/Nothing was done\.$/);
    expect(textOf(answer)).not.toMatch(/Sample|old |@/);
    expect(changes()).toEqual([]);
  }
  const { h, token, change } = await connectedOwn([ownMeeting()]);
  for (const args of [
    {},
    { zz: 1 },
    { start: TIME.start },
    { ...TIME, end: TIME.start },
    { subject: 'zz\nzz' },
    { add_attendees: ['zz'] },
    { add_attendees: ['zz@sample.test'], remove: ['ZZ@sample.test'] },
    { add_attendees: many('zz', 6), add_optional: many('zy', 5) },
    { add_rooms: many('zz', 6) },
    { event_id: '../zz', subject: 'x' },
  ]) {
    const text = textOf(await change(args));
    expect(text, JSON.stringify(args)).toMatch(/Nothing was done\.$/);
    expect(text).not.toMatch(/zz|zy/i);
  }
  expect(h.calls).toEqual([]);
  // An app without the card gets the page.
  expect((await callTool(h, token, 'cec_change_event', { alias: 'work', event_id: 'a', subject: 'x' })).text).toContain('/approvals/');
  expect(changesAt(h)).toEqual([]);
});

test('T-M8: an own entry becomes a meeting only by the card', async () => {
  const { change, open, changes } = await connectedOwn([ownEvent()]);
  const card = await open(await change({ add_attendees: ['anna@sample.test'] }));
  expect(card.text()).toMatch(/Added\s*anna@sample\.test/);
  expect(changes()).toEqual([]);
  await card.press("Don't");
  expect(card.text()).toMatch(/^Nothing was changed, /);
  expect(changes()).toEqual([]);
});

test('T-M8: where Microsoft does not show the people as the card did, the person and Claude are told', async () => {
  // As if the list were not replaced whole, had lost somebody, or did not come (SRC-60).
  for (const attendees of [PEOPLE, PEOPLE.slice(2), undefined]) {
    const { change, open } = await connectedOwn([ownMeeting()], { graph: ({ method }) => (method === 'PATCH' ? Response.json({ id: 'a', attendees }) : undefined) });
    const card = await open(await change({ remove: ['ben@sample.test'] }));
    await card.press('Change');
    expect(card.text()).toMatch(/^Meeting changed, .*Microsoft does not show the same people as the card did/s);
    expect(card.told[0]).toContain('Microsoft does not show the same people as the card did');
  }
});

test('T-M8: a change that may have been made says so, and nothing of the meeting is in the log', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const { h, change, open, changes } = await connectedOwn([ownMeeting()], { graph: ({ method }) => (method === 'PATCH' ? new Response(null, { status: 503 }) : undefined) });
  const card = await open(await change({ subject: 'new subject' }));
  await card.press('Change');
  expect(card.text()).toMatch(/^Not finished, .*calendar/s);
  expect(changes()).toHaveLength(1);
  expect(JSON.stringify([errors.mock.calls, auditRows(h)])).not.toMatch(/subject|anna|old|sample\.test/);
});

test('T-V1: the card shows the private mark before and after, only it is sent, and any other mark is named', async () => {
  for (const [now, wanted, before, after] of [
    ['normal', true, 'no', 'yes'],
    ['private', false, 'yes', 'no'],
    ['confidential', true, 'marked as confidential', 'yes'],
    ['personal', false, 'marked as personal', 'no'],
    [undefined, true, 'not given', 'yes'],
  ] as const) {
    const { change, open, changes } = await connectedOwn([ownMeeting({ sensitivity: now })]);
    const card = await open(await change({ private: wanted }));
    expect(card.text()).toMatch(new RegExp(`Private before\\s*${before}\\s*Private after\\s*${after}`));
    expect(changes()).toEqual([]);
    await card.press('Change');
    expect(changes()).toEqual([{ what: PATCH, body: { sensitivity: wanted ? 'private' : 'normal' } }]);
    expect(card.text()).toMatch(/^Meeting changed, /);
    expect(card.told[0]).not.toContain('Microsoft does not show');
  }
  const { change, open } = await connectedOwn([ownMeeting({ sensitivity: 'private' })]);
  expect(textOf(await change({ private: true }))).toContain('nothing to change');
  expect(textOf(await change({ private: 'zz' }))).toBe('"private" must be true or false. Nothing was done.');
  expect((await open(await change({ place: 'new place' }))).text()).not.toContain('Private');
});

test('T-V1: a mark that changed after the card stops it, and one that Microsoft did not take is told', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const event = ownMeeting();
  const own = await connectedOwn([event]);
  const card = await own.open(await own.change({ place: 'new place' }));
  changeSample(event, { sensitivity: 'private' });
  await card.press('Change');
  expect(card.text()).toMatch(/^Nothing was changed, /);
  expect(own.changes()).toEqual([]);

  const ignoring = ({ method }: OutboundCall) => (method === 'PATCH' ? Response.json({ id: 'a', sensitivity: 'normal' }) : undefined);
  const { change, press } = await connectedOwn([ownMeeting()], { graph: ignoring });
  expect(textOf(await press(keyOf(await change({ private: true })), 'send'))).toContain('Microsoft does not show that it is marked as private');
});
