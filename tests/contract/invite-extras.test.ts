import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { callCard, keyOf, textOf } from '../sample-card.js';
import { connectedCalendar, EVENT } from '../sample-event.js';
import { BODY, SUBJECT, TO } from '../sample-mail.js';
import { connectedOwn } from '../sample-own.js';
import { callTool } from '../sample-tools.js';

beforeEach(() => {
  // Sunday, 1 March 2026.
  vi.useFakeTimers({ toFake: ['Date'], now: Date.parse('2026-03-01T06:00:00Z') });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

/** Wednesday, 11 March 2026. */
const TIME = { start: '2026-03-11T15:00', end: '2026-03-11T15:45' };
const EXTRAS = {
  teams_link: true,
  optional: ['third.person@sample.test'],
  rooms: ['room.one@sample.test'],
  repeats: { every: 'week', on: ['wednesday', 'friday'], until: '2026-04-10' },
};
const ONLINE = { id: 'made', isOnlineMeeting: true, onlineMeeting: { joinUrl: 'https://teams.sample.test/x' } };
/** Microsoft's stub, which answers a new event with this. */
const making = (made: object) => ({ graph: ({ method }: { method: string }) => (method === 'POST' ? Response.json(made, { status: 201 }) : undefined) });
/** So many made-up addresses. */
const many = (count: number) => Array.from({ length: count }, (_, i) => `zz${i}@sample.test`);

test('T-M9: the card names Teams link, repeats, optional people and rooms, nothing goes without the press, and no room is said to be booked', async () => {
  const { invite, open, changes } = await connectedOwn([], making(ONLINE));
  const prepared = await invite({ ...TIME, ...EXTRAS });
  const card = await open(prepared);
  expect(card.text()).toMatch(/^Send this invite\?/);
  for (const line of [
    /Attendees \(2\)\s*first\.person@sample\.test, second\.person@sample\.test/,
    /Optional\s*third\.person@sample\.test/,
    /Room\s*room\.one@sample\.test/,
    /Teams link\s*yes/,
    /Repeats\s*every week on Wednesday, Friday, from 2026-03-11 until 2026-04-10: 10 dates, the last on Fri 2026-04-10/,
  ]) {
    expect(card.text()).toMatch(line);
  }
  expect(card.text()).toContain(BODY);
  expect(card.text()).not.toMatch(/Online meeting\s*none/);
  expect(card.live()).toEqual(['Send', 'Discard']);
  expect(changes()).toEqual([]);
  expect(`${card.text()} ${textOf(prepared)}`).not.toMatch(/booked/);

  await card.press('Send');
  expect(changes()).toEqual([
    {
      what: 'POST /me/events',
      body: {
        subject: SUBJECT,
        body: { contentType: 'Text', content: BODY },
        start: { dateTime: '2026-03-11T15:00:00', timeZone: 'America/New_York' },
        end: { dateTime: '2026-03-11T15:45:00', timeZone: 'America/New_York' },
        attendees: [
          ...TO.map((address) => ({ emailAddress: { address }, type: 'required' })),
          { emailAddress: { address: 'third.person@sample.test' }, type: 'optional' },
          { emailAddress: { address: 'room.one@sample.test' }, type: 'resource' },
        ],
        isOnlineMeeting: true,
        onlineMeetingProvider: 'teamsForBusiness',
        recurrence: {
          pattern: { type: 'weekly', interval: 1, daysOfWeek: ['wednesday', 'friday'], firstDayOfWeek: 'monday' },
          range: { type: 'endDate', startDate: '2026-03-11', endDate: '2026-04-10', recurrenceTimeZone: 'America/New_York' },
        },
        transactionId: expect.any(String),
      },
    },
  ]);
  expect(card.text()).toMatch(/^Invite sent, /);
  const told = card.told[0] ?? '';
  expect(told).toContain('A room is not booked until it has accepted.');
  expect(told).toContain('3 people');
  expect(told).not.toContain('teams.sample.test');
});

test('T-M9: without them the invite and its card are as before, and Discard changes nothing', async () => {
  const { invite, open, changes } = await connectedOwn();
  const card = await open(await invite({ ...TIME, teams_link: false, optional: [], rooms: [] }));
  expect(card.text()).toMatch(/Place\s*none/);
  expect(card.text()).toMatch(/Online meeting\s*none/);
  expect(card.text()).not.toMatch(/Teams link|Repeats|Optional|Room/);
  await card.press('Discard');
  expect(card.text()).toMatch(/^Nothing was changed, /);
  expect(changes()).toEqual([]);
  const sent = await open(await invite(TIME));
  await sent.press('Send');
  const [made] = changes();
  expect(Object.keys(made?.body ?? {}).sort()).toEqual(['attendees', 'body', 'end', 'isOnlineMeeting', 'start', 'subject', 'transactionId']);
  expect(made?.body.isOnlineMeeting).toBe(false);
});

test('T-M9: each way to repeat is told with its dates and sent as Microsoft takes it', async () => {
  const weekly = { type: 'weekly', interval: 2, daysOfWeek: ['wednesday'], firstDayOfWeek: 'monday' };
  const three = { type: 'numbered', numberOfOccurrences: 3 };
  for (const [repeats, words, pattern, range] of [
    [{ every: 'day', times: 5 }, /every day, from 2026-03-11, 5 times: 5 dates, the last on Sun 2026-03-15/, { type: 'daily', interval: 1 }, { type: 'numbered', numberOfOccurrences: 5 }],
    [{ every: 'week', interval: 2, times: 3 }, /every 2 weeks on Wednesday, .*: 3 dates, the last on Wed 2026-04-08/, weekly, three],
    [{ every: 'week', interval: 2, on: ['wednesday', 'monday'], times: 3 }, /3 dates, the last on Wed 2026-03-25/, { ...weekly, daysOfWeek: ['wednesday', 'monday'] }, three],
    [{ every: 'month', until: '2027-03-01' }, /every month on day 11, .*: 12 dates, the last on Thu 2027-02-11/, { type: 'absoluteMonthly', interval: 1, dayOfMonth: 11 }, { type: 'endDate', endDate: '2027-03-01' }],
  ] as const) {
    const { invite, open, changes } = await connectedOwn();
    const card = await open(await invite({ ...TIME, repeats }));
    expect(card.text()).toMatch(words);
    await card.press('Send');
    expect(changes()[0]?.body.recurrence).toEqual({ pattern, range: { startDate: '2026-03-11', recurrenceTimeZone: 'America/New_York', ...range } });
  }
  // A month without that day has it on its last day.
  const { invite, open } = await connectedOwn();
  const late = { start: '2026-03-31T15:00', end: '2026-03-31T16:00' };
  const text = (await open(await invite({ ...late, repeats: { every: 'month', times: 2 } }))).text();
  expect(text).toMatch(/on day 31.*2 dates, the last on Thu 2026-04-30.*last day of a shorter month/);
});

test('T-M9: a repeating invite without an end or over a year is refused, as is anything else that is not right', async () => {
  const { h, invite } = await connectedOwn();
  for (const [args, why] of [
    [{ repeats: { every: 'week' } }, /needs an end/],
    [{ repeats: { every: 'week', until: '2026-04-01', times: 3 } }, /needs an end.*not both/],
    [{ repeats: { every: 'week', until: '2027-03-02' } }, /at most one year ahead/],
    [{ repeats: { every: 'day', times: 366 } }, /at most one year ahead/],
    [{ repeats: { every: 'week', times: 53 } }, /at most one year ahead/],
    [{ repeats: { every: 'month', times: 13 } }, /at most one year ahead/],
    [{ repeats: { every: 'week', until: '2026-03-12' } }, /only one date/],
    [{ repeats: { every: 'week', times: 1 } }, /"times"/],
    [{ repeats: { every: 'day', times: 1e9 } }, /"times"/],
    [{ repeats: { every: 'week', times: 2.5 } }, /"times"/],
    [{ repeats: { every: 'week', until: '2026-02-30' } }, /"until"/],
    [{ repeats: { every: 'zz', times: 2 } }, /"every"/],
    [{ repeats: { every: 'day', interval: 0, times: 2 } }, /"interval"/],
    [{ repeats: { every: 'day', on: ['monday'], times: 2 } }, /"on"/],
    [{ repeats: { every: 'week', on: ['zz'], times: 2 } }, /"on"/],
    [{ repeats: { every: 'week', on: [], times: 2 } }, /"on"/],
    [{ repeats: { every: 'week', on: ['friday'], times: 2 } }, /day of the start/],
    [{ repeats: { every: 'week', times: 2, zz: 1 } }, /"repeats"/],
    [{ repeats: 'zz' }, /"repeats"/],
    [{ teams_link: 'zz' }, /"teams_link"/],
    [{ optional: ['zz'] }, /Entry 1 of "optional"/],
    [{ rooms: many(6) }, /"rooms"/],
    [{ optional: many(9) }, /at most 10 people/],
    [{ rooms: ['FIRST.person@sample.test'] }, /named twice/],
    [{ location: 'zz' }, /This tool takes/],
  ] as const) {
    const answer = await invite({ ...TIME, ...args });
    expect(answer.isError, JSON.stringify(args)).toBe(true);
    expect(textOf(answer), JSON.stringify(args)).toMatch(why);
    expect(textOf(answer)).toMatch(/Nothing was done\.$/);
    expect(textOf(answer)).not.toMatch(/zz/);
  }
  expect(h.calls).toEqual([]);
});

test('T-M9: where the card cannot be shown, and with the calendar off, none of this can be asked for', async () => {
  const { h, token, changes } = await connectedOwn();
  const off = await connectedCalendar({ approvalBoxEnabled: true, approvalCardEnabled: true });
  for (const extra of [{ teams_link: true }, { optional: ['x@sample.test'] }, { rooms: ['x@sample.test'] }, { repeats: { every: 'week', times: 2 } }, { private: true }]) {
    const { text, isError } = await callTool(h, token, 'cec_create_event', { ...EVENT, ...TIME, ...extra });
    expect(isError).toBe(true);
    expect(text).toMatch(/approval card.*Nothing was done\.$/);
    expect(textOf(await callCard(off.h, off.token, 'cec_create_event', { ...EVENT, ...TIME, ...extra }))).toBe(
      'This tool takes alias, subject, start, end, time_zone, attendees and body only. It has no repeating events, rooms, attachments, online meeting links or optional attendees. Nothing was done.',
    );
  }
  expect([...changes(), ...off.graphCalls()]).toEqual([]);
});

// How a new Teams link looks in Microsoft's answer is not proven (SRC-60), so both ways are told.
test('T-M9: where Microsoft shows no Teams link right after, the person and Claude are told', async () => {
  for (const [made, isThere] of [
    [ONLINE, true],
    [{ id: 'made', isOnlineMeeting: true, onlineMeeting: null }, false],
    [{ id: 'made' }, false],
  ] as const) {
    const { invite, press } = await connectedOwn([], making(made));
    const answer = await press(keyOf(await invite({ ...TIME, teams_link: true })), 'send');
    expect(answer.isError).toBeUndefined();
    for (const words of [textOf(answer), answer.structuredContent?.card?.detail]) {
      expect(/does not show a Teams link/.test(words ?? '')).toBe(!isThere);
    }
  }
});

test('T-V1: an invite marked as private says so on its card and is sent with the mark, and nothing of it is there otherwise', async () => {
  for (const [args, sensitivity, isShown] of [[{ private: true }, 'private', true], [{ private: true }, 'normal', true], [{ private: false }, 'normal', false]] as const) {
    const { invite, open, changes } = await connectedOwn([], making({ id: 'made', sensitivity }));
    const card = await open(await invite({ ...TIME, ...args }));
    expect(/Private\s*yes/.test(card.text())).toBe(isShown);
    await card.press('Send');
    expect(changes()[0]?.body.sensitivity).toBe(isShown ? 'private' : undefined);
    expect((card.told[0] ?? '').includes('Microsoft does not show that it is marked as private')).toBe(isShown && sensitivity === 'normal');
  }
  const { invite } = await connectedOwn();
  expect(textOf(await invite({ ...TIME, private: 'zz' }))).toBe('"private" must be true or false. Nothing was done.');
});
