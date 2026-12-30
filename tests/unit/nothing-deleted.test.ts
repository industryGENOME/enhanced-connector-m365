import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test, vi } from 'vitest';
import { PERMISSION_ROWS } from '../../src/microsoft/permissions.js';
import { GRAPH, type Harness } from '../helpers.js';
import { connectedAnswers } from '../sample-answer.js';
import { connectedBetween, connectedPersonalFile, FROM_HOME } from '../sample-between.js';
import { changesAt, newer, SENDING } from '../sample-box.js';
import { connectedEvents, sampleEvent } from '../sample-calendar.js';
import { callCard, CARD, cardOf, connectedCardFiles, keyOf, LARGE, textOf } from '../sample-card.js';
import { connectedBoxes, mails, TURN_ON } from '../sample-mailbox.js';
import { connectedContacts, fullContact } from '../sample-contacts.js';
import { samplePlan, samplePlanTask } from '../sample-plans.js';
import { connectedTasks, sampleList, sampleTask } from '../sample-tasks.js';
import { connectedFinding, WORK_DRIVE, jobIn, LIBRARY } from '../sample-finding.js';
import { connectedLinks, IN_LIBRARY } from '../sample-links.js';
import { connectedOwn, ownEvent, ownMeeting, theirMeeting } from '../sample-own.js';
import { connectedPage, pathIn, requestIn } from '../sample-page.js';
import { connectedFirm, GROUP_ID } from '../sample-people.js';
import { connectedSaving,sendPiece } from '../sample-saving.js';
import { connectedSharing } from '../sample-sharing.js';
import { ORIGINAL_ID, REPLY_ID } from '../sample-reply.js';
import { connectedChats } from '../sample-teams.js';

/** All that may ever be asked of Microsoft Graph besides looking. Whatever a tool adds has to be looked at here. */
const CHANGES = [
  /^POST \/me\/messages$/,
  /^POST \/me\/messages\/[^/]+\/create(Reply|ReplyAll|Forward)$/,
  new RegExp(`^PATCH /me/messages/${REPLY_ID}$`),
  /^POST \/me\/messages\/[^/]+\/attachments(\/createUploadSession)?$/,
  /^POST \/me\/messages\/[^/]+\/send$/,
  /^POST \/me\/events$/,
  // One event of this account, changed and never deleted. What may be in it is checked below.
  /^PATCH \/me\/events\/[^/]+$/,
  // Cancelling and answering, each by its own tool alone, which is checked below.
  /^POST \/me\/events\/[^/]+\/cancel$/,
  /^POST \/me\/events\/[^/]+\/(accept|tentativelyAccept|decline)$/,
  // One email into a folder that was looked up, and one setting of the mailbox. What is in both is checked below.
  /^POST \/me\/messages\/[^/]+\/move$/,
  /^PATCH \/me\/mailboxSettings$/,
  // One new contact, and one that stays, changed. By which tool is checked below.
  /^POST \/me\/contacts$/,
  /^PATCH \/me\/contacts\/[^/]+$/,
  // One new task or item of a checklist in a list of To Do, and one that stays, changed.
  /^POST \/me\/todo\/lists\/[^/]+\/tasks(\/[^/]+\/checklistItems)?$/,
  /^PATCH \/me\/todo\/lists\/[^/]+\/tasks\/[^/]+(\/checklistItems\/[^/]+)?$/,
  // One new task in Planner, and one that stays, or its notes and checklist, changed.
  /^POST \/planner\/tasks$/,
  /^PATCH \/planner\/tasks\/[^/]+(\/details)?$/,
  /^POST \/chats(\/[^/]+\/messages)?$/,
  /^POST \/teams\/[^/]+\/channels\/[^/]+\/messages$/,
  // An answer under one post, by its number.
  /^POST \/teams\/[^/]+\/channels\/[^/]+\/messages\/\d+\/replies$/,
  /^POST \/drives\/[^/]+\/items\/[^/]+\/createLink$/,
  /^POST \/shares\/[^/]+\/permission\/grant$/,
  // Files alone: a copy is a new file, and a move names a new folder and nothing else.
  /^POST \/drives\/[^/]+\/items\/[^/]+\/copy$/,
  /^PATCH \/drives\/[^/]+\/items\/[^/]+$/,
  // New content in a file that stays, at one version of it alone.
  /^PUT \/drives\/[^/]+\/items\/[^/]+\/content$/,
  // A new file from Claude, by its name in a folder. That it never replaces one is checked below.
  /^PUT \/drives\/[^/]+\/items\/[^/:]+:\/[^/]+:\/content$/,
  // The only DELETE there is: one sharing link of one file, never the file.
  /^DELETE \/drives\/[^/]+\/items\/[^/]+\/permissions\/[^/]+$/,
  // Only looks: Microsoft's search service takes its question this way.
  /^POST \/search\/query$/,
  // The same for free and busy times and for times that suit everybody: neither puts anything in a calendar.
  /^POST \/me\/calendar\/getSchedule$/,
  /^POST \/me\/findMeetingTimes$/,
];

const approved = PERMISSION_ROWS.map(({ scope }) => scope);

/** Checks everything that was asked of Microsoft since the harness was made. */
function checkCalls(h: Harness, tool: string) {
  const changes = h.calls
    .filter(({ url, method }) => url.startsWith(GRAPH) && method !== 'GET')
    .map(({ url, method }) => `${method} ${decodeURIComponent(new URL(url).pathname.slice('/v1.0'.length))}`);
  for (const { body } of h.calls.filter(({ method, url }) => method === 'PATCH' && url.startsWith(`${GRAPH}/drives/`))) {
    expect(JSON.parse(body), tool).toEqual({ parentReference: { id: expect.any(String) }, '@microsoft.graph.conflictBehavior': 'fail' });
  }
  for (const { body } of h.calls.filter(({ method, url }) => method === 'PATCH' && url.startsWith(`${GRAPH}/me/events/`))) {
    // People by the card alone, and the text of an own entry alone.
    const more = tool === 'cec_change_event' ? 'attendees' : 'body';
    for (const field of Object.keys(JSON.parse(body) as object)) expect(['subject', 'start', 'end', 'location', more], tool).toContain(field);
  }
  for (const { headers, url } of h.calls.filter(({ method, url }) => method === 'PUT' && url.startsWith(GRAPH))) {
    // Into a file that is there only at one version, and a new one only where nothing has its name.
    if (/:\/content(?:\?|$)/.test(decodeURIComponent(url))) expect(url, tool).toMatch(/:\/content\?@microsoft\.graph\.conflictBehavior=fail$/);
    else expect(headers.get('if-match'), `${tool}: ${url}`).toBeTruthy();
  }
  for (const { url } of h.calls.filter((call) => call.url.includes('conflictBehavior'))) expect(url, tool).toMatch(/conflictBehavior=fail$/);
  for (const change of changes) expect(CHANGES.some((allowed) => allowed.test(change)), `${tool}: ${change}`).toBe(true);
  if (tool !== 'cec_end_link') expect(changes.filter((change) => change.startsWith('DELETE')), tool).toEqual([]);
  if (tool !== 'cec_cancel_event') expect(changes.filter((change) => change.endsWith('/cancel')), tool).toEqual([]);
  if (tool !== 'cec_answer_invite') expect(changes.filter((change) => /\/(?:accept|tentativelyAccept|decline)$/.test(change)), tool).toEqual([]);
  const moves = h.calls.filter(({ method, url }) => method === 'POST' && url.startsWith(GRAPH) && url.endsWith('/move'));
  if (!['cec_file_mail', 'cec_file_many_mails'].includes(tool)) expect(moves, tool).toEqual([]);
  for (const { body } of moves) expect(JSON.parse(body), tool).toEqual({ destinationId: 'f-customers' });
  const settings = h.calls.filter(({ method, url }) => method === 'PATCH' && url === `${GRAPH}/me/mailboxSettings`);
  if (tool !== 'cec_out_of_office') expect(settings, tool).toEqual([]);
  for (const { body } of settings) expect(Object.keys(JSON.parse(body) as object), tool).toEqual(['automaticRepliesSetting']);
  const contacts = h.calls.filter(({ method, url }) => method !== 'GET' && url.startsWith(`${GRAPH}/me/contacts`));
  if (!['cec_save_contact', 'cec_change_contact'].includes(tool)) expect(contacts, tool).toEqual([]);
  if (tool === 'cec_save_contact') {
    // The direct tool sends no empty field, so that it can take nothing away.
    for (const value of contacts.flatMap(({ body }) => Object.values(JSON.parse(body) as object))) expect(value, tool).toBeTruthy();
  }
  const tasks = h.calls.filter(({ method, url }) => method !== 'GET' && url.startsWith(`${GRAPH}/me/todo`));
  if (!['cec_save_tasks', 'cec_save_shared_tasks'].includes(tool)) expect(tasks, tool).toEqual([]);
  // The direct tool only ever in the account's own list, and how a task repeats is in no change.
  if (tool === 'cec_save_tasks') for (const { url } of tasks) expect(url, tool).toContain('/lists/own/');
  for (const { body } of tasks) expect(Object.keys(JSON.parse(body) as object), tool).not.toContain('recurrence');
  const planned = h.calls.filter(({ method, url }) => method !== 'GET' && url.startsWith(`${GRAPH}/planner`));
  if (tool !== 'cec_save_shared_tasks') expect(planned, tool).toEqual([]);
  for (const { method, headers, body } of planned) {
    // A change only at the version that it names. A null takes something away, and here nothing was to go.
    if (method === 'PATCH') expect(headers.get('if-match'), tool).toBeTruthy();
    expect(body, tool).not.toMatch(/null|recurrence/);
  }
  const scopes = h.calls
    .filter(({ url }) => url.startsWith('https://login.microsoftonline.com/'))
    .flatMap(({ body }) => new URLSearchParams(body).get('scope')?.split(' ') ?? [])
    .map((scope) => scope.replace('https://graph.microsoft.com/', ''));
  expect(scopes.length, tool).toBeGreaterThan(0);
  for (const scope of scopes) expect(approved, tool).toContain(scope);
}

test('T-J19: no tool deletes or cancels a file, an email or an event, the only DELETE is for a sharing link, and no pass asks for a permission outside the approved list', async () => {
  const mail = await connectedCardFiles({ invitesEnabled: true, teamsEnabled: true, filesEnabled: true, calendarEnabled: true, cancelEnabled: true, mailboxEnabled: true, teamsReadEnabled: true, contactsEnabled: true, tasksEnabled: true });
  const { result } = (await (await newer(mail.h, 'tools/list', {}, mail.token, CARD)).json()) as { result: { tools: { name: string }[] } };
  // The last one asks nothing of Microsoft: it only takes a picture in.
  const run = new Set(['cec_list_accounts', 'cec_card_show', 'cec_card_press', 'cec_hand_over_picture']);

  const answer = { alias: 'work', message_id: ORIGINAL_ID, text: 'new words' };
  const files = { attachments: [LARGE, { work_area: 'offer.pdf' }] };
  const email = { alias: 'work', to: ['new@sample.test'], subject: 'x', body: 'x' };
  for (const [tool, args] of [
    ['cec_send_mail', { ...email, ...files, share_large_files: true }],
    ['cec_reply_mail', { ...answer, all: true }],
    ['cec_forward_mail', { ...answer, to: ['new@sample.test'] }],
    ['cec_draft_mail', { ...email, ...files, kind: 'new' }],
    ['cec_draft_mail', { ...answer, kind: 'reply' }],
    ['cec_draft_mail', { ...answer, kind: 'reply_all' }],
    ['cec_draft_mail', { ...answer, kind: 'forward', to: ['new@sample.test'] }],
    ['cec_search_mail', { alias: 'work', words: 'offer' }],
    ['cec_read_mail', { alias: 'work', message_id: ORIGINAL_ID }],
    ['cec_list_work_area', { alias: 'work' }],
  ] as const) {
    mail.h.calls.length = 0;
    const given = await callCard(mail.h, mail.token, tool, args);
    expect(given.isError, tool).toBeUndefined();
    if (given._meta?.['cec/key']) expect((await mail.press(keyOf(given), 'send')).isError, tool).toBeUndefined();
    checkCalls(mail.h, tool);
    run.add(tool);
  }
  for (const { tool, args, connect } of SENDING) {
    const { h, token } = await connect({ approvalBoxEnabled: true, approvalCardEnabled: true });
    expect((await cardOf(h, token).press(keyOf(await callCard(h, token, tool, args)), 'send')).isError, tool).toBeUndefined();
    checkCalls(h, tool);
    run.add(tool);
  }
  // Into a chat and under a post that are there already. Between two requests for the same one a second passes.
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'] });
  try {
    const answers = await connectedAnswers();
    for (const [where, tool] of [['chat', 'cec_send_chat_message'], ['post', 'cec_post_channel_message']] as const) {
      answers.h.calls.length = 0;
      expect((await answers.press(keyOf(await answers.prepare(where)))).isError, tool).toBeUndefined();
      expect(answers.sent(), tool).toHaveLength(1);
      checkCalls(answers.h, tool);
    }
  } finally {
    vi.useRealTimers();
  }
  const finding = await connectedFinding();
  for (const args of [{ words: 'offer' }, { folder: 'top' }]) {
    finding.h.calls.length = 0;
    expect((await finding.find({ alias: 'work', ...args })).isError).toBe(false);
    checkCalls(finding.h, 'cec_find_files');
  }
  run.add('cec_find_files');
  const file = `${WORK_DRIVE}/work-offer`;
  let job: string | undefined;
  for (const [tool, args] of [
    ['cec_copy_files', { files: [file], folder: 'top' }],
    ['cec_file_job', {}],
    ['cec_move_files', { files: [file], folder: 'top' }],
  ] as const) {
    finding.h.calls.length = 0;
    const { text, isError } = await finding.tool(tool, { alias: 'work', ...args, ...(tool === 'cec_file_job' ? { job } : {}) });
    expect(isError, text).toBe(false);
    job ??= jobIn(text);
    checkCalls(finding.h, tool);
    run.add(tool);
  }
  for (const args of [
    { action: 'copy', files: [`${WORK_DRIVE}/a`], folder: `${LIBRARY}/lib-to` },
    { action: 'move', files: [`${LIBRARY}/lib-a`], folder: `${LIBRARY}/lib-to` },
    { action: 'replace', files: [`${WORK_DRIVE}/a`], replaces: `${LIBRARY}/lib-a` },
  ]) {
    const sharing = await connectedSharing();
    expect((await sharing.press(keyOf(await sharing.share(args)), 'send')).isError, args.action).toBeUndefined();
    expect(sharing.changes(), args.action).toHaveLength(1);
    checkCalls(sharing.h, 'cec_share_files');
  }
  run.add('cec_share_files');
  const saving = await connectedSaving();
  const bytes = Buffer.from('sample');
  const { address, job: saved } = await saving.addressFor(bytes);
  expect((await sendPiece(saving.h, address, 0, bytes)).status).toBe(200);
  expect(await saving.outcome(saved)).toContain('The file is saved');
  expect(saving.changes()).toHaveLength(1);
  checkCalls(saving.h, 'cec_save_file');
  run.add('cec_save_file');
  const between = await connectedBetween();
  const brought = await between.press(keyOf(await between.bring()), 'send');
  expect(await between.ended(textOf(brought))).toContain('The file is saved');
  expect(between.changes()).toHaveLength(1);
  checkCalls(between.h, 'cec_share_files');
  const attaching = await connectedBetween();
  expect(await attaching.ended((await attaching.saveAttachments()).text)).toContain('All 2 files are saved');
  expect(attaching.changes()).toHaveLength(2);
  checkCalls(attaching.h, 'cec_save_attachments');
  run.add('cec_save_attachments');
  const emailing = await connectedPersonalFile();
  expect((await emailing.press(keyOf(await emailing.prepare({ attachments: [FROM_HOME] })), 'send')).isError).toBeUndefined();
  checkCalls(emailing.h, 'cec_send_mail');
  for (const [file, link] of [[`${WORK_DRIVE}/a`, 'link-any'], [IN_LIBRARY, 'link-lib']] as const) {
    const links = await connectedLinks();
    const [first] = await links.linksOf({ file });
    checkCalls(links.h, 'cec_file_access');
    expect(links.changes()).toEqual([]);
    expect((await links.press(keyOf(await links.endLink({ file, link: first })), 'send')).isError, file).toBeUndefined();
    expect(links.changes()).toEqual([`DELETE /drives/${file.replace('/', '/items/')}/permissions/${link}`]);
    checkCalls(links.h, 'cec_end_link');
  }
  run.add('cec_file_access').add('cec_end_link');
  const opening = await connectedSharing();
  const { text: program } = await opening.tool('cec_open_file', { alias: 'work', file: `${WORK_DRIVE}/a` });
  expect((await opening.h.app.request(/https:[^"]+\/downloads\/[\w-]+/.exec(program)?.[0] ?? '')).status).toBe(200);
  expect(opening.changes()).toEqual([]);
  checkCalls(opening.h, 'cec_open_file');
  run.add('cec_open_file');
  const calendar = await connectedEvents([sampleEvent('a', '2026-03-02T08:00Z', '2026-03-02T08:45Z')]);
  for (const [tool, ask] of [['cec_list_events', calendar.list], ['cec_read_event', calendar.read]] as const) {
    calendar.h.calls.length = 0;
    expect((await ask()).isError, tool).toBe(false);
    expect(calendar.asked().every(({ method }) => method === 'GET'), tool).toBe(true);
    checkCalls(calendar.h, tool);
    run.add(tool);
  }
  const time = { start: '2037-03-11T16:00', end: '2037-03-11T17:00', time_zone: 'America/New_York' };
  const entries = await connectedOwn([ownEvent()]);
  for (const args of [{ subject: 'x', ...time }, { event_id: 'a', subject: 'x', place: 'x', body: 'x', ...time }]) {
    entries.h.calls.length = 0;
    expect((await entries.save(args)).isError).toBe(false);
    expect(entries.changes()).toHaveLength(1);
    checkCalls(entries.h, 'cec_save_entry');
  }
  run.add('cec_save_entry');
  const meetings = await connectedOwn([ownMeeting()]);
  const wish = { subject: 'x', place: 'x', ...time, add_attendees: ['x@sample.test'], remove: ['ben@sample.test'] };
  expect((await meetings.press(keyOf(await meetings.change(wish)), 'send')).isError).toBeUndefined();
  expect(meetings.changes()).toHaveLength(1);
  checkCalls(meetings.h, 'cec_change_event');
  run.add('cec_change_event');
  const cancelling = await connectedOwn([ownMeeting()]);
  expect((await cancelling.press(keyOf(await cancelling.cancel()), 'send')).isError).toBeUndefined();
  expect(cancelling.changes().map(({ what }) => what)).toEqual(['POST /me/events/a/cancel']);
  checkCalls(cancelling.h, 'cec_cancel_event');
  run.add('cec_cancel_event');
  for (const answer of ['accept', 'tentative', 'decline']) {
    const invited = await connectedOwn([theirMeeting()]);
    expect((await invited.press(keyOf(await invited.answer({ answer })), 'send')).isError, answer).toBeUndefined();
    expect(invited.changes(), answer).toHaveLength(1);
    checkCalls(invited.h, 'cec_answer_invite');
  }
  run.add('cec_answer_invite');
  const box = await connectedBoxes({ messages: mails(11) });
  for (const [tool, ask, count] of [
    ['cec_list_mail_folders', () => box.folders(), 0],
    ['cec_file_mail', () => box.file({ message_ids: ['m-1'] }), 1],
    ['cec_out_of_office', () => box.office({ action: 'show' }), 0],
    ['cec_out_of_office', async () => box.press(keyOf(await box.office(TURN_ON)), 'send'), 1],
    ['cec_out_of_office', async () => box.press(keyOf(await box.office({ action: 'off' })), 'send'), 1],
  ] as const) {
    box.h.calls.length = 0;
    expect((await ask()).isError ?? false, tool).toBe(false);
    expect(box.changes(), tool).toHaveLength(count);
    checkCalls(box.h, tool);
    run.add(tool);
  }
  const filing = await connectedBoxes({ messages: mails(11) });
  expect((await filing.press(keyOf(await filing.fileMany()), 'send')).isError).toBeUndefined();
  expect(filing.changes()).toHaveLength(11);
  checkCalls(filing.h, 'cec_file_many_mails');
  run.add('cec_file_many_mails');
  const firm = await connectedFirm();
  const days = { first_day: '2126-03-04', last_day: '2126-03-05' };
  for (const [tool, ask] of [
    ['cec_find_people', () => firm.find({ name: 'Anna' })],
    ['cec_find_people', () => firm.find({ group: GROUP_ID })],
    ['cec_find_times', () => firm.times({ ...days, minutes: 30 })],
  ] as const) {
    firm.h.calls.length = 0;
    expect((await ask()).isError, tool).toBe(false);
    checkCalls(firm.h, tool);
    run.add(tool);
  }
  const people = await connectedContacts([fullContact({ companyName: null })]);
  for (const [tool, ask, sent] of [
    ['cec_find_contacts', () => people.find(), []],
    ['cec_save_contact', () => people.save({ company: 'x' }), ['POST /me/contacts']],
    ['cec_save_contact', () => people.save({ contact_id: 'anna', company: 'x', note: 'x' }), ['PATCH /me/contacts/anna']],
    ['cec_change_contact', async () => people.press(keyOf(await people.change({ company: '', emails: [{ old: 'anna@sample.test' }] })), 'send'), ['PATCH /me/contacts/anna']],
  ] as const) {
    people.h.calls.length = 0;
    expect((await ask()).isError ?? false, tool).toBe(false);
    expect(people.changes().map(({ what }) => what), tool).toEqual(sent);
    checkCalls(people.h, tool);
    run.add(tool);
  }
  const todo = await connectedTasks([sampleList('own', {}, [sampleTask('a')], { a: [{ id: 's1', displayName: 'one', isChecked: false }] }), sampleList('team', { isShared: true }, [sampleTask('b')])], {
    planner: { plans: [samplePlan('plan', [samplePlanTask('a')])] },
  });
  const step = { list_id: 'own', task_id: 'a', done: true, notes: '', checklist: [{ text: 'one', done: true }, { text: 'two' }] };
  for (const [tool, ask, sent] of [
    ['cec_list_tasks', () => todo.list(), []],
    ['cec_read_task', () => todo.read(), []],
    ['cec_save_tasks', () => todo.save([{ list_id: 'own', title: 'x' }, step]), ['POST own/tasks', 'PATCH own/tasks/a', 'PATCH own/tasks/a/checklistItems/s1', 'POST own/tasks/a/checklistItems']],
    ['cec_save_shared_tasks', async () => todo.press(keyOf(await todo.saveShared([{ list_id: 'team', task_id: 'b', done: true }])), 'send'), ['PATCH team/tasks/b']],
    ['cec_list_plans', () => todo.plans(), []],
    ['cec_list_plans', () => todo.plans({ plan_id: 'plan' }), []],
    ['cec_read_task', () => todo.readPlanned(), []],
    [
      'cec_save_shared_tasks',
      async () => todo.press(keyOf(await todo.saveShared([{ plan_id: 'plan', task_id: 'a', done: true, add_people: ['anna@sample.test'] }, { plan_id: 'plan', title: 'x', column: 'doing', notes: 'x' }])), 'send'),
      ['PATCH /planner/tasks/a', 'POST /planner/tasks', 'PATCH /planner/tasks/new-1/details'],
    ],
  ] as const) {
    todo.h.calls.length = 0;
    expect((await ask()).isError ?? false, tool).toBe(false);
    expect(todo.changes().map(({ what }) => what), tool).toEqual(sent);
    checkCalls(todo.h, tool);
    run.add(tool);
  }
  const chats = await connectedChats();
  // Nothing but looking, so that nothing is marked as read by a request of ours. A search takes its question as a POST.
  for (const [tool, ask, looks] of [
    ['cec_list_chats', chats.list, ['GET']],
    ['cec_read_chat', chats.read, ['GET']],
    ['cec_list_channels', chats.channels, ['GET', 'GET']],
    ['cec_read_channel', chats.readChannel, ['GET', 'GET', 'GET']],
    ['cec_search_teams', chats.search, ['POST']],
  ] as const) {
    chats.h.calls.length = 0;
    expect((await ask()).isError, tool).toBe(false);
    expect(chats.asked().map(({ method }) => method), tool).toEqual(looks);
    checkCalls(chats.h, tool);
    run.add(tool);
  }
  // The page, for an app without the card: a withdrawal asks nothing of Microsoft, and a press sends.
  const page = await connectedPage();
  const withdrawn = await page.ask();
  page.h.calls.length = 0;
  expect((await page.status(requestIn(withdrawn), { withdraw: true })).isError).toBe(false);
  expect(page.h.calls).toEqual([]);
  await page.press(pathIn(await page.ask()));
  expect(changesAt(page.h)).toHaveLength(2);
  checkCalls(page.h, 'cec_send_mail');
  run.add('cec_approval_status');
  const posts = firm.asked().filter(({ method }) => method !== 'GET');
  expect(posts.map(({ url }) => url)).toEqual([`${GRAPH}/me/calendar/getSchedule`, `${GRAPH}/me/findMeetingTimes`]);
  // Every tool there is was run.
  expect([...run].toSorted()).toEqual(result.tools.map(({ name }) => name).toSorted());
});

/** The files of the code that have this, one for each time. */
function placesOf(what: RegExp): string[] {
  const all = readdirSync('src', { recursive: true, withFileTypes: true })
    .filter((entry) => entry.isFile())
    .map((entry) => join(entry.parentPath, entry.name));
  return all.flatMap((path) => [...readFileSync(path, 'utf8').matchAll(what)].map(() => path));
}

test('T-J19: in all of the code one place alone sends a DELETE to Microsoft', () => {
  expect(placesOf(/['"`]DELETE\b|method:\s*['"`]delete/gi)).toEqual(['src/microsoft/graph.ts']);
});

test('T-J19, T-M10: in all of the code one place alone cancels an event', () => {
  // The sign-in page has an address of its own that ends in the same word.
  expect(placesOf(/(?<!\/connect)\/cancel['"`]/gi)).toEqual(['src/microsoft/cancel-event.ts']);
});

test('T-J19, T-M13: in all of the code one place alone moves an email, and no name of a fixed folder is ever sent as the place to move it to', () => {
  expect(placesOf(/\/move['"`]/gi)).toEqual(['src/microsoft/file-mail.ts']);
  expect(placesOf(/destinationId/g)).toEqual(['src/microsoft/file-mail.ts']);
});
