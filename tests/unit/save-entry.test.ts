import { afterEach, expect, test, vi } from 'vitest';
import { EVENT_ID, type OutboundCall } from '../helpers.js';
import { changeSample } from '../sample-calendar.js';
import { callCard } from '../sample-card.js';
import { connectedOwn, onIt, ownEvent, ownMeeting, SERIES } from '../sample-own.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const TIME = { start: '2037-03-12T09:00', end: '2037-03-12T10:30', time_zone: 'America/New_York' };
const ENTRY = { subject: 'new subject', ...TIME };
const isLook = ({ method, url }: OutboundCall) => method === 'GET' && url.includes('/me/events/a');

test('T-M7: an entry for this account alone is made at once, without a card, and nobody is on it', async () => {
  const { h, token, save, changes } = await connectedOwn();
  const { text, isError } = await save({ ...ENTRY, place: 'new place', body: 'new text' });
  expect(isError).toBe(false);
  expect(text).toMatch(/^From: owner@sample\.test \(work\)\nThe entry is in the calendar of "work"\. Nobody else is on it\./);
  expect(text).toContain(`Event ID: ${EVENT_ID}`);
  expect(changes()).toEqual([
    {
      what: 'POST /me/events',
      body: {
        subject: 'new subject',
        body: { contentType: 'Text', content: 'new text' },
        start: { dateTime: '2037-03-12T09:00:00', timeZone: 'America/New_York' },
        end: { dateTime: '2037-03-12T10:30:00', timeZone: 'America/New_York' },
        location: { displayName: 'new place' },
        isOnlineMeeting: false,
        transactionId: expect.stringMatching(/^[0-9a-f-]{36}$/),
      },
    },
  ]);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_save_entry', outcome: 'done', approval: 'none', itemIds: [EVENT_ID] });
  // A client that shows the card gets none for it either.
  const answer = await callCard(h, token, 'cec_save_entry', { alias: 'work', ...ENTRY });
  expect(answer._meta?.['cec/key']).toBeUndefined();
  expect(changes()).toHaveLength(2);
});

test('T-M7: a change of an own entry names only what changes, and what is so already is no change', async () => {
  const { h, save, changes } = await connectedOwn([ownEvent()]);
  const time = (value: string) => ({ dateTime: `${value}:00`, timeZone: 'America/New_York' });
  for (const [args, body] of [
    [{ subject: 'new subject' }, { subject: 'new subject' }],
    [{ subject: 'new subject', place: '' }, { location: { displayName: '' } }],
    [{ body: 'new text' }, { body: { contentType: 'Text', content: 'new text' } }],
    [TIME, { start: time(TIME.start), end: time(TIME.end) }],
  ] as const) {
    const before = changes().length;
    const { text, isError } = await save({ event_id: 'a', ...args });
    expect(isError, text).toBe(false);
    expect(text).toContain('The entry is changed.');
    expect(changes().slice(before)).toEqual([{ what: 'PATCH /me/events/a', body }]);
  }
  expect(h.calls.filter(({ method }) => method === 'PATCH').every(({ headers }) => headers.get('if-match')?.startsWith('W/"a-'))).toBe(true);
  const same = { subject: 'new subject', start: '2037-03-11T19:00', end: '2037-03-11T19:45', time_zone: 'UTC' };
  expect((await save({ event_id: 'a', ...same })).text).toBe('It is like that already, so there is nothing to change. Nothing was done.');
  expect(changes()).toHaveLength(4);
});

test('T-M7: with anybody else on it nothing is done, and the card tool is named', async () => {
  for (const attendees of [[onIt('anna')], [onIt('ben', 'optional')], [onIt('room', 'resource')], undefined]) {
    const { h, save, changes } = await connectedOwn([ownEvent({ attendees })]);
    const { text, isError } = await save({ event_id: 'a', subject: 'new subject' });
    expect(isError).toBe(true);
    expect(text).toMatch(/cec_change_event.*Nothing was done\.$/);
    expect(text).not.toMatch(/Sample|old|sample\.test/);
    expect(changes()).toEqual([]);
    expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_save_entry', outcome: 'refused-input' });
  }
  const { save, changes, asked } = await connectedOwn();
  for (const extra of [{ attendees: ['anna@sample.test'] }, { optional: ['anna@sample.test'] }, { rooms: [] }, { zzmarker: 1 }]) {
    const { text, isError } = await save({ ...ENTRY, ...extra });
    expect(isError).toBe(true);
    expect(text).toMatch(/cec_create_event.*Nothing was done\.$/);
    expect(text).not.toMatch(/zzmarker|anna/);
  }
  expect(changes()).toEqual([]);
  expect(asked()).toEqual([]);
});

test('T-M7: without the invites switch the answer says that the card tool is not there', async () => {
  const { save, changes } = await connectedOwn([ownMeeting()], { invitesEnabled: false });
  expect((await save({ event_id: 'a', subject: 'x' })).text).toMatch(/not switched on.*Nothing was done\.$/);
  expect((await save({ ...ENTRY, attendees: ['anna@sample.test'] })).text).toMatch(/not switched on.*Nothing was done\.$/);
  expect(changes()).toEqual([]);
});

test('T-M7: somebody added after the look stops it, also between the two looks of the tool and after the last one', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const add = (event: ReturnType<typeof ownEvent>) => changeSample(event, { attendees: [onIt('anna')] });
  // After Claude looked.
  const first = ownEvent();
  const looked = await connectedOwn([first]);
  expect((await looked.read()).text).toContain('People: nobody else');
  add(first);
  expect((await looked.save({ event_id: 'a', subject: 'x' })).text).toContain('cec_change_event');
  expect(looked.changes()).toEqual([]);

  // Before the tool's own second look, and between that one and the change.
  for (const [when, sent] of [['second look', 0], ['change', 1]] as const) {
    const event = ownEvent();
    let looks = 0;
    const own = await connectedOwn([event], {
      graph: (call) => {
        if (isLook(call)) looks += 1;
        if (when === 'change' ? call.method === 'PATCH' : isLook(call) && looks === 2) add(event);
        return undefined;
      },
    });
    const { text, isError } = await own.save({ event_id: 'a', subject: 'x' });
    expect(isError).toBe(true);
    expect(text).toMatch(when === 'change' ? /changed in the meantime.*Nothing was done\.$/ : /cec_change_event.*Nothing was done\.$/);
    expect(own.changes()).toHaveLength(sent);
    expect(event.subject).toBe('old subject');
  }
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/sample|old subject|anna/i);
});

test('T-M7: where the second look stops it, the log names every reason', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  for (const [fields, why] of [
    [{ attendees: [onIt('anna')], isOnlineMeeting: true }, /somebody else is on the event.*; .*an online meeting/],
    [{ isOnlineMeeting: true }, /an online meeting/],
    [{ isCancelled: true, isOrganizer: false }, /somebody else organized the event; the event is cancelled/],
    [{ isCancelled: true }, /the event is cancelled/],
  ] as const) {
    errors.mockClear();
    const event = ownEvent({ isOnlineMeeting: false });
    let looks = 0;
    const { save, changes } = await connectedOwn([event], {
      graph: (call) => {
        if (isLook(call) && (looks += 1) === 2) changeSample(event, fields);
        return undefined;
      },
    });
    expect((await save({ event_id: 'a', body: 'x' })).text).toMatch(/Nothing was done\.$/);
    expect(JSON.stringify(errors.mock.calls)).toMatch(why);
    expect(JSON.stringify(errors.mock.calls)).not.toMatch(/sample|old subject|anna/i);
    expect(changes()).toEqual([]);
  }
});

test('T-M7: what this tool cannot change is refused with the reason, and nothing is done', async () => {
  const online = { isOnlineMeeting: true };
  for (const [fields, args, why] of [
    [{ isOrganizer: false }, { subject: 'x' }, /somebody else organized.*cec_answer_invite/],
    [{ isOrganizer: undefined }, { subject: 'x' }, /cec_answer_invite/],
    [{ isCancelled: true }, { subject: 'x' }, /cancelled/],
    [online, { body: 'x' }, /keeps the link inside the text/],
    [{ isOnlineMeeting: undefined }, { body: 'x' }, /keeps the link inside the text/],
    [{ onlineMeeting: { joinUrl: 'x' } }, { body: 'x' }, /keeps the link inside the text/],
    [{ from: '2037-03-11', to: '2037-03-12', isAllDay: true }, TIME, /whole days/],
    [SERIES, TIME, /first day of the series/],
  ] as const) {
    const { save, changes } = await connectedOwn([ownEvent(fields)]);
    const { text, isError } = await save({ event_id: 'a', ...args });
    expect(isError, String(why)).toBe(true);
    expect(text).toMatch(why);
    expect(text).toMatch(/Nothing was done\.$/);
    expect(changes()).toEqual([]);
  }
  // Without its text an online meeting of its own can be changed.
  const own = await connectedOwn([ownEvent(online)]);
  expect((await own.save({ event_id: 'a', subject: 'x' })).isError).toBe(false);
  expect(own.changes()).toEqual([{ what: 'PATCH /me/events/a', body: { subject: 'x' } }]);
});

test('T-M7: arguments that are not right are refused before Microsoft is asked, and so is a read-only account', async () => {
  const { h, save, setReadOnly } = await connectedOwn([ownEvent()]);
  for (const args of [
    {},
    { subject: 'x' },
    { ...ENTRY, subject: 'zz\nzz' },
    { ...ENTRY, subject: undefined },
    { ...ENTRY, time_zone: 'EST' },
    { ...ENTRY, end: ENTRY.start },
    { ...ENTRY, start: '2020-03-11T15:00', end: '2020-03-11T16:00' },
    { ...ENTRY, place: 'zz\nzz' },
    { ...ENTRY, place: 'z'.repeat(256) },
    { ...ENTRY, body: 7 },
    { event_id: 'a' },
    { event_id: '../zz', subject: 'x' },
    { event_id: 'a', start: ENTRY.start },
    { event_id: 'a', start: ENTRY.start, end: ENTRY.end },
  ]) {
    const { text, isError } = await save(args);
    expect(isError, JSON.stringify(args)).toBe(true);
    expect(text).toMatch(/Nothing was done\.$/);
    expect(text).not.toContain('zz');
  }
  expect(h.calls.filter(({ url }) => url.includes('/me/'))).toEqual([]);
  await setReadOnly('work', 'on');
  for (const args of [ENTRY, { event_id: 'a', subject: 'x' }]) expect((await save(args)).text).toContain('"work" is read-only.');
  expect(h.calls).toEqual([]);
});

test('T-M7: an ID that is not there and a failure of Microsoft are told, and nothing of the entry is in the log', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const gone = await connectedOwn();
  expect((await gone.save({ event_id: 'a', subject: 'x' })).text).toBe('There is no event with this ID in the calendar of "work". Nothing was done.');
  const words = { error: { message: 'zz words' } };
  const failing = await connectedOwn([ownEvent()], { graph: ({ method }) => (method === 'GET' ? undefined : Response.json(words, { status: 503 })) });
  for (const args of [ENTRY, { event_id: 'a', subject: 'x' }]) {
    const { text, isError } = await failing.save(args);
    expect(isError).toBe(true);
    expect(text).toContain('did not finish');
  }
  expect(failing.changes()).toHaveLength(2);
  expect(JSON.stringify(errors.mock.calls)).toContain('Microsoft Graph answered 503');
  expect(JSON.stringify([errors.mock.calls, auditRows(failing.h)])).not.toMatch(/zz|old subject|new subject/);
});

test('T-V1: an own entry is marked as private at once, new or there already, and the mark is taken off again', async () => {
  const made = await connectedOwn([], { graph: ({ method }) => (method === 'POST' ? Response.json({ id: 'made', sensitivity: 'private' }, { status: 201 }) : undefined) });
  const { text, isError } = await made.save({ ...ENTRY, private: true });
  expect(isError, text).toBe(false);
  expect(text).not.toContain('Microsoft does not show');
  expect(made.changes()[0]?.body.sensitivity).toBe('private');
  await made.save({ ...ENTRY, private: false });
  expect(made.changes()[1]?.body).not.toHaveProperty('sensitivity');

  const { save, read, changes } = await connectedOwn([ownEvent()]);
  for (const [mark, sensitivity] of [[true, 'private'], [false, 'normal']] as const) {
    const before = changes().length;
    const answer = await save({ event_id: 'a', private: mark });
    expect(answer.isError, answer.text).toBe(false);
    expect(answer.text).not.toContain('Microsoft does not show');
    expect(changes().slice(before)).toEqual([{ what: 'PATCH /me/events/a', body: { sensitivity } }]);
    expect((await read()).text.includes('Marked as private')).toBe(mark);
    expect((await save({ event_id: 'a', private: mark })).text).toContain('nothing to change');
  }
  expect((await save({ event_id: 'a', private: 'zz' })).text).toBe('"private" must be true or false. Nothing was done.');
  expect(changes()).toHaveLength(2);
});

test('T-V1: where Microsoft does not show the mark, the answer says so', async () => {
  const ignoring = ({ method }: OutboundCall) => (method === 'GET' ? undefined : Response.json({ id: 'a', sensitivity: 'normal' }));
  const { save } = await connectedOwn([ownEvent()], { graph: ignoring });
  for (const args of [{ ...ENTRY, private: true }, { event_id: 'a', private: true }]) {
    expect((await save(args)).text).toContain('Microsoft does not show that it is marked as private: look at it in the calendar.');
  }
  expect((await save({ event_id: 'a', subject: 'x' })).text).not.toContain('Microsoft does not show');
});
