import { afterEach, expect, test, vi } from 'vitest';
import type { OutboundCall } from '../helpers.js';
import { changesAt } from '../sample-box.js';
import { changeSample } from '../sample-calendar.js';
import { callCard, keyOf, textOf } from '../sample-card.js';
import { connectedOwn, datesOn, ownMeeting, SERIES, theirMeeting } from '../sample-own.js';
import { auditRows, callTool } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const PAST = { from: '2026-01-07T20:00Z', to: '2026-01-07T20:45Z' };
const isAnswer = ({ method, url }: OutboundCall) => method === 'POST' && url.includes('/me/events/');

test('T-M11: each answer goes after the press alone, always to the organizer, and the card names the organizer and the text', async () => {
  for (const [answer, title, button, action] of [
    ['accept', 'Accept this invitation?', 'Accept', 'accept'],
    ['tentative', 'Accept this invitation as tentative?', 'Tentative', 'tentativelyAccept'],
    ['decline', 'Decline this invitation?', 'Decline', 'decline'],
  ] as const) {
    const { h, answer: prepare, open, changes } = await connectedOwn([theirMeeting()]);
    const prepared = await prepare({ answer, message: 'see you there' });
    expect(textOf(prepared)).toMatch(/A card is waiting.*Nothing was done yet/s);
    expect(textOf(prepared)).not.toMatch(/their|organizer|see you/i);
    const card = await open(prepared);
    expect(card.text().startsWith(title), card.text()).toBe(true);
    for (const line of [
      /Organizer\s*Sample Organizer <organizer@sample\.test>/,
      /Subject\s*their subject/,
      /Meeting\s*a single meeting/,
      /Time\s*Wed, Mar 11, 2037, 8:00\sPM to Wed, Mar 11, 2037, 8:45\sPM, W\. Europe Standard Time/,
      /Place\s*"their place"/,
      /Answer so far\s*no answer yet/,
      /Who is told\s*the organizer/,
      /Message\s*"see you there"/,
    ]) {
      expect(card.text()).toMatch(line);
    }
    expect(card.text().includes('may go from the calendar')).toBe(answer === 'decline');
    expect(card.live()).toEqual([button, "Don't"]);
    expect(changes()).toEqual([]);

    await card.press(button);
    expect(changes()).toEqual([{ what: `POST /me/events/a/${action}`, body: { comment: 'see you there', sendResponse: true } }]);
    expect(card.text()).toMatch(/^Answer sent, /);
    expect(card.live()).toEqual([]);
    expect(card.told).toEqual([expect.stringMatching(new RegExp(`^The person pressed ${button} on the card\\. `))]);
    expect(card.told[0]).not.toMatch(/their|sample|see you/i);
    expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_card_press', outcome: 'done', approval: 'card', itemIds: ['a'] });
    expect(JSON.stringify(auditRows(h))).not.toMatch(/their|organizer|see you/i);
  }
});

test("T-M11: Don't sends nothing, and without a message the answer goes all the same", async () => {
  const { answer, open, changes } = await connectedOwn([theirMeeting({ responseStatus: { response: 'accepted' } })]);
  const kept = await open(await answer({ answer: 'decline' }));
  expect(kept.text()).toMatch(/Answer so far\s*accepted/);
  expect(kept.text()).toMatch(/Message\s*none/);
  await kept.press("Don't");
  expect(kept.text()).toMatch(/^Nothing was changed, /);
  expect(changes()).toEqual([]);
  await (await open(await answer({ answer: 'decline' }))).press('Decline');
  expect(changes()).toEqual([{ what: 'POST /me/events/a/decline', body: { sendResponse: true } }]);
});

test('T-M11: the card says whether the answer is for one date or for the whole series, and an organizer outside is marked', async () => {
  const organizer = { emailAddress: { name: 'Sample Far', address: 'far@other.test' } };
  const dates = datesOn('2037-03-11', '2037-03-18').map((date) => ({ ...date, isOrganizer: false }));
  const { answer, open, changes } = await connectedOwn([theirMeeting({ ...SERIES, organizer }), ...dates]);
  const whole = await open(await answer());
  expect(whole.text()).toMatch(/Organizer\s*Sample Far <far@other\.test>\s*outside/);
  expect(whole.text()).toMatch(/Meeting\s*the whole series, which repeats every week on Wednesday/);
  const date = await open(await answer({ event_id: 'a-1' }));
  expect(date.text()).toMatch(/Meeting\s*one date of a repeating meeting/);
  await date.press('Accept');
  await whole.press('Accept');
  expect(changes().map(({ what }) => what)).toEqual(['POST /me/events/a-1/accept', 'POST /me/events/a/accept']);
});

test('T-M11: an own meeting, and one that is over, cancelled or without an organizer, is refused without a card', async () => {
  for (const [events, why] of [
    [[ownMeeting()], /This account organized.*cec_change_event/],
    [[theirMeeting({ isOrganizer: undefined })], /does not say who organized/],
    [[theirMeeting({ organizer: undefined })], /does not say who organized/],
    [[theirMeeting({ isCancelled: true })], /is cancelled/],
    [[theirMeeting(PAST)], /is over/],
    [[theirMeeting({ ...SERIES, ...PAST })], /is over/],
    [[], /no event with this ID/],
  ] as const) {
    const { answer, changes, h } = await connectedOwn(events);
    const given = await answer({ message: 'see you' });
    expect(given.isError, String(why)).toBe(true);
    expect(given._meta?.['cec/key']).toBeUndefined();
    expect(textOf(given)).toMatch(why);
    expect(textOf(given)).toMatch(/Nothing was done\.$/);
    expect(textOf(given)).not.toMatch(/Sample|their|see you/);
    expect(changes()).toEqual([]);
    expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_answer_invite', outcome: 'refused-input' });
  }
});

test('T-M11: one invitation at a time, with one of the three answers, and only with the card and the invites switch', async () => {
  const { h, token, answer } = await connectedOwn([theirMeeting()]);
  for (const args of [
    { event_id: ['a', 'b'] },
    { event_id: '../zz' },
    { answer: undefined },
    { answer: 'zz' },
    { answer: ['accept'] },
    { answer: 'constructor' },
    { send_response: false },
    { message: 'zz\nzz' },
    { message: 'z'.repeat(1001) },
  ]) {
    const text = textOf(await answer(args));
    expect(text, JSON.stringify(args)).toMatch(/Nothing was done\.$/);
    expect(text).not.toMatch(/zz/);
  }
  expect(h.calls).toEqual([]);
  // An app without the card gets the page.
  expect((await callTool(h, token, 'cec_answer_invite', { alias: 'work', event_id: 'a', answer: 'accept' })).text).toContain('/approvals/');
  expect(changesAt(h)).toEqual([]);
  const off = await connectedOwn([theirMeeting()], { invitesEnabled: false });
  await expect(callCard(off.h, off.token, 'cec_answer_invite', { alias: 'work', event_id: 'a', answer: 'accept' })).rejects.toThrow('Unknown tool');
  // Cancelling has a switch of its own, and answering does not need it.
  const without = await connectedOwn([theirMeeting()], { cancelEnabled: false });
  expect(keyOf(await without.answer())).not.toBe('no-key');
});

test('T-M11: a meeting that differs from the card at the press gets no answer', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  for (const [name, fields] of Object.entries({
    subject: { subject: 'other subject' },
    place: { location: { displayName: 'other place' } },
    time: { from: '2037-03-11T20:00Z', to: '2037-03-11T20:45Z' },
    organizer: { organizer: { emailAddress: { name: 'Sample Organizer', address: 'other@sample.test' } } },
    own: { isOrganizer: true },
    cancelled: { isCancelled: true },
    'answered meanwhile': { responseStatus: { response: 'declined' } },
  })) {
    const event = theirMeeting();
    const { answer, open, changes } = await connectedOwn([event]);
    const card = await open(await answer());
    changeSample(event, fields);
    await card.press('Accept');
    expect(card.text(), name).toMatch(/^Nothing was changed, /);
    expect(changes(), name).toEqual([]);
  }
});

// What Microsoft says where the organizer asked for no answers is not proven, so both ways are told.
test('T-M11: an answer that Microsoft refuses is told as not sent, and one that may have gone as not certain', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  for (const [status, title, told] of [
    [400, /^Nothing was changed, /, /did not take the answer.*Nothing was done/],
    [503, /^Not finished, .*calendar/s, /may or may not/],
  ] as const) {
    const { h, answer, open, changes } = await connectedOwn([theirMeeting()], { graph: (call) => (isAnswer(call) ? new Response(null, { status }) : undefined) });
    const card = await open(await answer({ message: 'see you' }));
    await card.press('Accept');
    expect(card.text()).toMatch(title);
    expect(card.told[0]).toMatch(told);
    expect(changes()).toHaveLength(1);
    expect(JSON.stringify([errors.mock.calls, auditRows(h)])).not.toMatch(/their|see you|sample\.test/i);
  }
});
