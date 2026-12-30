import { expect, test } from 'vitest';
import { callCard, textOf } from '../sample-card.js';
import { EVENT } from '../sample-event.js';
import { connectedBoxes, idsOf, mails, TURN_ON } from '../sample-mailbox.js';
import { connectedOwn, ownEvent } from '../sample-own.js';
import { connectedFirm } from '../sample-people.js';
import { auditRows, callTool } from '../sample-tools.js';

const filing = (count: number) => ({ alias: 'work', message_ids: idsOf(mails(count)), folder_id: 'f-customers' });
/** Every tool of the calendar and the mailbox that changes something, with a call that would do it. */
const CHANGES = [
  ['cec_save_entry', { alias: 'work', event_id: 'a', subject: 'x' }],
  ['cec_create_event', EVENT],
  ['cec_change_event', { alias: 'work', event_id: 'a', subject: 'x' }],
  ['cec_cancel_event', { alias: 'work', event_id: 'a' }],
  ['cec_answer_invite', { alias: 'work', event_id: 'a', answer: 'accept' }],
  ['cec_file_mail', filing(3)],
  ['cec_file_many_mails', filing(11)],
  ['cec_out_of_office', { alias: 'work', ...TURN_ON }],
  ['cec_out_of_office', { alias: 'work', action: 'off' }],
  ['cec_save_contact', { alias: 'work', contact_id: 'anna', note: 'x' }],
  ['cec_change_contact', { alias: 'work', contact_id: 'anna', company: 'x' }],
  ['cec_save_tasks', { alias: 'work', tasks: [{ list_id: 'own', title: 'x' }] }],
  ['cec_save_shared_tasks', { alias: 'work', tasks: [{ list_id: 'team', title: 'x' }] }],
  // What is no call to look counts as a change.
  ['cec_out_of_office', { alias: 'work' }],
] as const;

test('T-M14: read-only refuses every change, before Microsoft is asked, whatever the client can show', async () => {
  const { h, token, setReadOnly } = await connectedBoxes({}, { calendarEnabled: true, invitesEnabled: true, cancelEnabled: true, contactsEnabled: true, tasksEnabled: true });
  await setReadOnly('work', 'on');
  h.calls.length = 0;
  for (const [name, args] of CHANGES) {
    for (const text of [textOf(await callCard(h, token, name, args)), (await callTool(h, token, name, args)).text]) {
      expect(text, name).toBe('"work" is read-only. Turn it off on the Linked accounts page to allow changes. Nothing was done.');
      expect(auditRows(h).at(-1), name).toMatchObject({ tool: name, alias: 'work', outcome: 'refused-read-only', itemIds: [] });
    }
  }
  expect(h.calls).toEqual([]);
});

test('T-M14: read-only stops a card that waits from before', async () => {
  const { fileMany, office, open, changes, setReadOnly } = await connectedBoxes({ messages: mails(11) });
  const cards = [[await open(await fileMany()), 'Move'], [await open(await office(TURN_ON)), 'Turn on']] as const;
  await setReadOnly('work', 'on');
  for (const [card, button] of cards) {
    await card.press(button);
    expect(card.text()).toMatch(/^Nothing was changed, .*"work" is read-only/s);
  }
  expect(changes()).toEqual([]);
});

test('T-M14: read-only refuses no reading', async () => {
  const calendar = await connectedOwn([ownEvent({ from: '2026-03-02T08:00Z', to: '2026-03-02T09:00Z' })]);
  const firm = await connectedFirm();
  const box = await connectedBoxes();
  for (const { setReadOnly } of [calendar, firm, box]) await setReadOnly('work', 'on');
  const shown = await box.office({ action: 'show' });
  for (const [name, { text, isError }] of Object.entries({
    cec_list_events: await calendar.list(),
    cec_read_event: await calendar.read(),
    cec_find_people: await firm.find({ name: 'Anna' }),
    cec_find_times: await firm.times(),
    cec_list_mail_folders: await box.folders(),
    cec_out_of_office: { text: textOf(shown), isError: shown.isError === true },
  })) {
    expect(isError, `${name}: ${text}`).toBe(false);
  }
});
