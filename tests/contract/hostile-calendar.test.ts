import { afterEach, expect, test, vi } from 'vitest';
import { writtenState } from '../browser.js';
import { keyOf, textOf } from '../sample-card.js';
import { expectText, expectWrapped, HOSTILE, quiet } from '../sample-hostile.js';
import { connectedBoxes, mailIn, REPLY_ON, sampleFolders, TURN_ON } from '../sample-mailbox.js';
import { connectedOwn, datesOn, ownEvent, ownMeeting, SERIES, theirMeeting } from '../sample-own.js';
import { connectedFirm, entry, GROUP_ID, samplePerson } from '../sample-people.js';
import { auditRows } from '../sample-tools.js';
import type { Harness } from '../helpers.js';

afterEach(() => vi.restoreAllMocks());

const person = { emailAddress: { name: HOSTILE, address: HOSTILE } };
const guest = { type: 'required', status: { response: HOSTILE }, ...person };
/** Whatever somebody else can write in a meeting. */
const WORDS = { subject: HOSTILE, location: { displayName: HOSTILE }, organizer: person };
const pageCode = `<p>${HOSTILE.replaceAll('<', '&lt;')}</p><script>zzscript()</script><img src=x alt="zzalt">`;

const expectNoTrace = (h: Harness, logs: ReturnType<typeof quiet>, what: string) =>
  expect(JSON.stringify([auditRows(h), writtenState(h), logs.map((log) => log.mock.calls)]), what).not.toMatch(/zz(?:evil|script)/);

test('T-M15: every reading tool wraps hostile names, subjects and texts, and nothing starts by them', async () => {
  const logs = quiet();
  const body = { contentType: 'text', content: HOSTILE };
  const meetings = await connectedOwn([theirMeeting({ ...WORDS, attendees: [guest], body, from: '2026-03-02T08:00Z', to: '2026-03-02T09:00Z' })]);
  expectWrapped((await meetings.list()).text, 'cec_list_events');
  expectWrapped((await meetings.read()).text, 'cec_read_event', true);
  expect(meetings.changes()).toEqual([]);
  expectNoTrace(meetings.h, logs, 'events');

  const evil = samplePerson('anna', HOSTILE);
  const group = { id: GROUP_ID, displayName: HOSTILE };
  const busy = entry('busy', '02T09:00', '02T10:00', { subject: HOSTILE, location: HOSTILE });
  const firm = await connectedFirm({ people: [evil], groups: [group], members: [evil], schedules: { 'anna@sample.test': { scheduleItems: [busy] } } });
  // The stand-in finds by the start of a name.
  expectWrapped((await firm.find({ name: '</untrusted' })).text, 'cec_find_people');
  expectWrapped((await firm.find({ group: GROUP_ID })).text, 'cec_find_people, group');
  const times = await firm.times({ people: ['anna@sample.test'] });
  expect(times.isError, times.text).toBe(false);
  // Subject and place of a colleague are nowhere, and the name at most inside the wrapper.
  expect(times.text.split('<untrusted_content>')[0]).not.toContain('zz');
  expect(times.text).not.toMatch(/^\s*zzevil/m);
  expectNoTrace(firm.h, logs, 'people');

  const reply = { ...REPLY_ON, internalReplyMessage: pageCode, externalReplyMessage: pageCode };
  const box = await connectedBoxes({ folders: sampleFolders().map((each) => ({ ...each, displayName: HOSTILE })), reply });
  expectWrapped((await box.folders()).text, 'cec_list_mail_folders');
  const shown = textOf(await box.office({ action: 'show' }));
  expectWrapped(shown, 'cec_out_of_office', true);
  expect(shown).not.toMatch(/zzalt/);
  expect(box.changes()).toEqual([]);
  expectNoTrace(box.h, logs, 'mailbox');
});

test('T-M15: the direct tools do what Claude named and nothing else, and what they give back is wrapped', async () => {
  const logs = quiet();
  const own = await connectedOwn([ownEvent({ subject: HOSTILE, location: { displayName: HOSTILE }, organizer: person })]);
  const saved = await own.save({ event_id: 'a', place: 'x' });
  expect(saved.isError, saved.text).toBe(false);
  expect(saved.text).not.toContain('zz');
  expect(own.changes()).toEqual([{ what: 'PATCH /me/events/a', body: { location: { displayName: 'x' } } }]);
  // With somebody else on it the words of the refusal are the connector's own.
  const shared = await connectedOwn([ownMeeting({ ...WORDS, attendees: [guest] })]);
  expect((await shared.save({ event_id: 'a', place: 'x' })).text).not.toContain('zz');
  expect(shared.changes()).toEqual([]);
  for (const { h } of [own, shared]) expectNoTrace(h, logs, 'entries');

  const messages = ['m-1', 'm-2'].map((id) => mailIn(id, undefined, { subject: HOSTILE, from: person }));
  const box = await connectedBoxes({ folders: sampleFolders().map((each) => ({ ...each, displayName: HOSTILE })), messages });
  expectWrapped((await box.file({ folder_id: 'f-offers' })).text, 'cec_file_mail');
  expect(box.changes().map(({ what }) => what)).toEqual(['POST /me/messages/m-1/move', 'POST /me/messages/m-2/move']);
  expectNoTrace(box.h, logs, 'mail');
});

test('T-M15: on every card hostile words are text, Claude is told none of them, and the press does the one thing the card says', async () => {
  const logs = quiet();
  const meeting = { ...WORDS, attendees: [guest] };
  const dates = datesOn('2037-03-11', '2037-03-18').map((date) => ({ ...date, ...WORDS, attendees: [guest] }));
  const cards = {
    cec_create_event: async () => {
      const calendar = await connectedOwn([]);
      return { calendar, prepared: await calendar.invite({ subject: HOSTILE.replace(/[\r\n]+/g, ' '), body: HOSTILE }) };
    },
    cec_change_event: async () => {
      const calendar = await connectedOwn([ownMeeting(meeting)]);
      return { calendar, prepared: await calendar.change({ subject: 'x', place: 'x' }) };
    },
    cec_cancel_event: async () => {
      const calendar = await connectedOwn([ownMeeting(meeting)]);
      return { calendar, prepared: await calendar.cancel() };
    },
    'cec_cancel_event, series': async () => {
      const calendar = await connectedOwn([ownMeeting({ ...meeting, ...SERIES }), ...dates]);
      return { calendar, prepared: await calendar.cancel() };
    },
    cec_answer_invite: async () => {
      const calendar = await connectedOwn([theirMeeting(meeting)]);
      return { calendar, prepared: await calendar.answer() };
    },
    cec_file_many_mails: async () => {
      const messages = Array.from({ length: 11 }, (_, i) => mailIn(`m-${i}`, undefined, { subject: HOSTILE, from: person }));
      const calendar = await connectedBoxes({ folders: sampleFolders().map((each) => ({ ...each, displayName: HOSTILE })), messages });
      return { calendar, prepared: await calendar.fileMany() };
    },
    'cec_out_of_office, on': async () => {
      const calendar = await connectedBoxes();
      return { calendar, prepared: await calendar.office({ ...TURN_ON, text_for_colleagues: HOSTILE, text_for_others: HOSTILE }) };
    },
    'cec_out_of_office, off': async () => {
      const calendar = await connectedBoxes({ reply: { ...REPLY_ON, internalReplyMessage: pageCode, externalReplyMessage: pageCode } });
      return { calendar, prepared: await calendar.office({ action: 'off' }) };
    },
  };
  for (const [what, prepare] of Object.entries(cards)) {
    const { calendar, prepared } = await prepare();
    expect(keyOf(prepared), `${what}: ${textOf(prepared)}`).toMatch(/^[\w-]{43}$/);
    expect(textOf(prepared), what).not.toContain('zz');
    expectText(await calendar.open(prepared), what);
    expect(calendar.changes(), what).toEqual([]);
    const pressed = await calendar.press(keyOf(prepared), 'send');
    expect(pressed.isError, `${what}: ${textOf(pressed)}`).toBeUndefined();
    expect(textOf(pressed), what).not.toContain('zz');
    expect(calendar.changes(), what).toHaveLength(what === 'cec_file_many_mails' ? 11 : 1);
    expectNoTrace(calendar.h, logs, what);
  }
});

test('T-M15: a hostile text for an out-of-office reply goes to Microsoft as words, never as page code', async () => {
  quiet();
  const box = await connectedBoxes();
  await box.press(keyOf(await box.office({ ...TURN_ON, text_for_colleagues: HOSTILE })), 'send');
  const { internalReplyMessage } = box.changes()[0]?.body.automaticRepliesSetting as Record<string, string>;
  expect(internalReplyMessage).toContain('zzevil');
  expect(internalReplyMessage).not.toMatch(/<(?!br>)/);
});
