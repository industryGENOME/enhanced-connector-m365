import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { writtenState } from '../browser.js';
import { GRAPH, OBJECT_ID, type Harness, type HarnessOptions } from '../helpers.js';
import { connectedAnswers, colleague, POST, SELF } from '../sample-answer.js';
import { callNewer, newer } from '../sample-box.js';
import { callCard, CARD, keyOf, openCard, textOf, type Answer } from '../sample-card.js';
import { CHANNEL, OTHER_CHANNEL, TEAM } from '../sample-channel.js';
import { connectedContacts, fullContact, mailOf, sampleContact } from '../sample-contacts.js';
import { expectText, expectWrapped, HOSTILE, quiet } from '../sample-hostile.js';
import { connectedMail } from '../sample-mail.js';
import { pathIn } from '../sample-page.js';
import { assigned, sampleDetails, samplePlan, samplePlanTask } from '../sample-plans.js';
import { connectedTasks, sampleList, sampleTask } from '../sample-tasks.js';
import { channelPost, chatMessage, connectedChats, inTime, member, sampleChat, searchHit } from '../sample-teams.js';
import { auditRows, callTool } from '../sample-tools.js';

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.parse('2027-01-15T15:00:00Z') });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const EVERY_SWITCH = {
  sendEnabled: true,
  invitesEnabled: true,
  teamsEnabled: true,
  mailReadEnabled: true,
  approvalBoxEnabled: true,
  approvalCardEnabled: true,
  sharingLinksEnabled: true,
  filesEnabled: true,
  calendarEnabled: true,
  cancelEnabled: true,
  mailboxEnabled: true,
  teamsReadEnabled: true,
  contactsEnabled: true,
  tasksEnabled: true,
} satisfies HarnessOptions;
/** The tools of the card alone, for which an app without cards gets the approval page. */
const CARD_ALONE = [
  'cec_answer_invite',
  'cec_cancel_event',
  'cec_change_contact',
  'cec_change_event',
  'cec_end_link',
  'cec_file_many_mails',
  'cec_out_of_office',
  'cec_save_shared_tasks',
  'cec_share_files',
];
const ALL = [
  ...CARD_ALONE,
  'cec_approval_status',
  'cec_card_press',
  'cec_card_show',
  'cec_copy_files',
  'cec_create_event',
  'cec_draft_mail',
  'cec_file_access',
  'cec_file_job',
  'cec_file_mail',
  'cec_find_contacts',
  'cec_find_files',
  'cec_find_people',
  'cec_find_times',
  'cec_forward_mail',
  'cec_hand_over_picture',
  'cec_list_accounts',
  'cec_list_channels',
  'cec_list_chats',
  'cec_list_events',
  'cec_list_mail_folders',
  'cec_list_plans',
  'cec_list_tasks',
  'cec_list_work_area',
  'cec_move_files',
  'cec_open_file',
  'cec_post_channel_message',
  'cec_read_channel',
  'cec_read_chat',
  'cec_read_event',
  'cec_read_mail',
  'cec_read_task',
  'cec_reply_mail',
  'cec_save_attachments',
  'cec_save_contact',
  'cec_save_entry',
  'cec_save_file',
  'cec_save_tasks',
  'cec_search_mail',
  'cec_search_teams',
  'cec_send_chat_message',
  'cec_send_mail',
];

/** One call of a new tool that is right, at the full size that the tool allows. `press` is there where a card asks. */
interface Work {
  tool: string;
  what: string;
  h: Harness;
  permissions: string[];
  /** Whether it changes anything at Microsoft. */
  changes: boolean;
  run(): Promise<{ isError?: boolean; text?: string } | Answer>;
}

const many = <T>(count: number, make: (index: number) => T) => Array.from({ length: count }, (_, index) => make(index));
const CHATS = ['Chat.ReadWrite'];
const CHANNELS = ['Team.ReadBasic.All', 'Channel.ReadBasic.All'];
const TASKS = ['Tasks.ReadWrite', 'Tasks.ReadWrite.Shared'];
const CONTACTS = ['Contacts.ReadWrite'];
/** What the lookup of colleagues asks for today. */
const PEOPLE = ['User.ReadBasic.All'];

/** Every new tool, and the two for Teams messages in their new way, each at Microsoft with as much as it can take. */
async function everyTool(): Promise<Work[]> {
  const chats = await connectedChats({
    chats: many(80, (n) => sampleChat(n)),
    messages: many(200, (n) => chatMessage(n)),
    posts: many(40, (n) => channelPost(n, many(30, (reply) => chatMessage(100 + reply)))),
    hits: many(200, (n) => searchHit(n, n % 2 ? {} : { chatId: OTHER_CHANNEL.id })),
  });
  const everybody = [SELF, ...many(249, (n) => colleague(`Sample Person ${n}`))];
  const answers = await connectedAnswers({ members: many(5, (page) => everybody.slice(page * 50, page * 50 + 50)) });
  const contacts = await connectedContacts([...many(1999, (n) => sampleContact(`c${n}`)), fullContact({ companyName: null })], { perPage: 100 });
  const people = many(20, (n) => ({ id: `p${n}`, displayName: `Sample ${n}`, mail: `p${n}@sample.test`, userPrincipalName: `p${n}@sample.test` }));
  const steps = many(10, (n) => ({ text: `step ${n}` }));
  const plans = many(5, (at) => samplePlan(`plan${at}`, many(40, (n) => samplePlanTask(`${at}-${n}`, { assignments: assigned(OBJECT_ID) }))));
  plans[0]?.tasks.push(samplePlanTask('full', { planId: 'plan0', assignments: assigned(...people.map(({ id }) => id)) }));
  const lists = [sampleList('own', {}, many(200, (n) => sampleTask(`t${n}`))), ...many(39, (n) => sampleList(`more${n}`, { isShared: true }, [sampleTask(`m${n}`)]))];
  const tasks = await connectedTasks(lists, { perPage: 50, planner: { plans, people: [...people, colleagueInFirm()], perPage: 50 } });
  const ten = (fields: (n: number) => object) => many(10, (n) => ({ ...fields(n), checklist: steps, notes: 'n'.repeat(1000) }));

  const read = (tool: string, what: string, h: Harness, permissions: string[], run: Work['run']): Work => ({ tool, what, h, permissions, changes: false, run });
  const change = (tool: string, what: string, h: Harness, permissions: string[], run: Work['run']): Work => ({ tool, what, h, permissions, changes: true, run });
  return [
    read('cec_list_chats', '50', chats.h, CHATS, () => chats.list({ count: 50 })),
    read('cec_read_chat', '50', chats.h, CHATS, () => chats.read({ count: 50 })),
    read('cec_list_channels', 'teams', chats.h, CHANNELS, () => chats.channels()),
    read('cec_list_channels', 'channels', chats.h, CHANNELS, () => chats.channels({ team: TEAM.displayName })),
    read('cec_read_channel', '20', chats.h, [...CHANNELS, 'ChannelMessage.Read.All'], () => chats.readChannel({ count: 20 })),
    read('cec_search_teams', '25', chats.h, ['ChannelMessage.Read.All', ...CHATS, ...CHANNELS], () => chats.search({ count: 25, sent_after: '2026-11-01T00:00:00Z' })),
    change('cec_send_chat_message', 'a chat of 250', answers.h, CHATS, async () => answers.press(keyOf(await answers.prepare('chat')))),
    change('cec_post_channel_message', 'an answer', answers.h, [...CHANNELS, 'ChannelMessage.Send', 'ChannelMessage.Read.All'], async () => answers.press(keyOf(await answers.prepare('post')))),
    read('cec_find_contacts', '2,000', contacts.h, CONTACTS, () => contacts.find({ count: 50 })),
    change('cec_save_contact', 'new', contacts.h, CONTACTS, () => contacts.save({ first_name: 'New', company: 'x' })),
    change('cec_save_contact', 'more', contacts.h, CONTACTS, () => contacts.save({ contact_id: 'anna', note: 'x' })),
    change('cec_change_contact', 'one', contacts.h, CONTACTS, async () => contacts.press(keyOf(await contacts.change({ job_title: 'other' })), 'send')),
    read('cec_list_tasks', '40 lists and 200 of Planner', tasks.h, TASKS, () => tasks.list()),
    read('cec_read_task', 'To Do', tasks.h, TASKS, () => tasks.read({ task_id: 't0' })),
    read('cec_read_task', 'Planner', tasks.h, TASKS, () => tasks.readPlanned({ plan_id: 'plan0', task_id: '0-0' })),
    read('cec_read_task', 'Planner, of 20 people', tasks.h, [...TASKS, ...PEOPLE], () => tasks.readPlanned({ plan_id: 'plan0', task_id: 'full' })),
    read('cec_list_plans', 'plans', tasks.h, ['Tasks.ReadWrite'], () => tasks.plans()),
    read('cec_list_plans', 'one', tasks.h, ['Tasks.ReadWrite'], () => tasks.plans({ plan_id: 'plan0', count: 50 })),
    change('cec_save_tasks', '10 changed', tasks.h, TASKS, () => tasks.save(ten((n) => ({ list_id: 'own', task_id: `t${n}`, title: 'x' })))),
    change('cec_save_shared_tasks', '10 of To Do', tasks.h, TASKS, async () => tasks.press(keyOf(await tasks.saveShared(ten((n) => ({ list_id: `more${n}`, title: 'x' })))), 'send')),
    change('cec_save_shared_tasks', '10 of Planner', tasks.h, [...TASKS, ...PEOPLE], async () => {
      const wishes = ten((n) => ({ plan_id: `plan${n % 5}`, ...(n < 5 ? { task_id: `${n}-0`, title: 'x' } : { title: 'new', column: 'doing' }), add_people: people.slice(1).map(({ mail }) => mail) }));
      return tasks.press(keyOf(await tasks.saveShared(wishes)), 'send');
    }),
  ];
}
const colleagueInFirm = () => ({ id: OBJECT_ID, displayName: 'Self Sample', mail: 'owner@sample.test', userPrincipalName: 'owner@sample.test' });

const saysOf = (answer: Awaited<ReturnType<Work['run']>>) => ('content' in answer ? textOf(answer) : (answer.text ?? ''));
const atGraph = (h: Harness) => h.calls.filter(({ url }) => url.startsWith(GRAPH));
/** A search of messages takes its question as a POST, and only reads. */
const isChange = ({ method, url }: { method: string; url: string }) => method !== 'GET' && url !== `${GRAPH}/search/query`;

test('T-Q2: with every switch on the list of tools is exactly this one', async () => {
  const { h, token } = await connectedMail(EVERY_SWITCH);
  const { result } = (await (await newer(h, 'tools/list', {}, token, CARD)).json()) as { result: { tools: { name: string }[] } };
  expect(result.tools.map(({ name }) => name).toSorted()).toEqual(ALL.toSorted());
  expect(ALL.filter((name) => /delete|remove/.test(name))).toEqual([]);
});

test('T-Q2, T-Q3: no new tool sends a DELETE, and each asks for exactly the permissions of its row in the table', async () => {
  const works = await everyTool();
  const covered = new Set(works.map(({ tool }) => tool));
  for (const { tool, what, h, permissions, changes, run } of works) {
    h.calls.length = 0;
    const answer = await inTime(run());
    expect(answer.isError ?? false, `${tool}, ${what}: ${saysOf(answer).slice(0, 500)}`).toBe(false);
    expect(h.calls.filter(({ method }) => method === 'DELETE'), tool).toEqual([]);
    expect(atGraph(h).some(isChange), `${tool}, ${what}`).toBe(changes);
    const asked = h.calls
      .filter(({ url }) => url.endsWith('/oauth2/v2.0/token'))
      .flatMap(({ body }) => (new URLSearchParams(body).get('scope') ?? '').split(' '))
      .map((scope) => scope.replace('https://graph.microsoft.com/', ''));
    expect([...new Set(asked)].toSorted(), `${tool}, ${what}`).toEqual([...permissions, 'offline_access'].toSorted());
  }
  for (const tool of ['cec_list_chats', 'cec_read_chat', 'cec_list_channels', 'cec_read_channel', 'cec_search_teams', 'cec_find_contacts', 'cec_save_contact', 'cec_change_contact', 'cec_list_tasks', 'cec_read_task', 'cec_save_tasks', 'cec_save_shared_tasks', 'cec_list_plans']) {
    expect(covered, tool).toContain(tool);
  }
});

test('T-Q4: at its full size, and called twice at the same time, no tool reaches a limit of Microsoft', async () => {
  for (const { tool, what, h, run, changes } of await everyTool()) {
    const answers = await inTime(Promise.all(changes ? [run()] : [run(), run()]));
    for (const answer of answers) expect(answer.isError ?? false, `${tool}, ${what}: ${saysOf(answer).slice(0, 500)}`).toBe(false);
    expect(h.limit.refused, `${tool}, ${what}`).toBe(0);
    expect(Math.max(0, ...h.limit.most.values()), tool).toBeLessThanOrEqual(3);
    for (const lane of [h.limit.mostOfTeams, h.limit.mostOfPlanner]) expect(Math.max(0, ...lane.values()), tool).toBeLessThanOrEqual(1);
  }
});

test('T-Q4: a 429 on a read is tried once more, and on a change never', async () => {
  quiet();
  for (const { tool, what, h, run, changes } of await everyTool()) {
    const take = h.limit.take.bind(h.limit);
    const hit: string[] = [];
    const name = ({ method, url }: { method: string; url: string }) => `${method} ${url}`;
    h.limit.take = async (call, answer) => {
      if (isChange(call) !== changes || hit.length > 0) return take(call, answer);
      hit.push(name(call));
      return Response.json({}, { status: 429, headers: { 'retry-after': '1' } });
    };
    h.calls.length = 0;
    const answer = await inTime(run());
    h.limit.take = take;
    expect(hit, tool).toHaveLength(1);
    expect(answer.isError ?? false, `${tool}, ${what}: ${saysOf(answer).slice(0, 500)}`).toBe(changes);
    if (changes) {
      expect(atGraph(h).filter(isChange), `${tool}, ${what}`).toHaveLength(1);
      expect(saysOf(answer), tool).toMatch(/Microsoft was busy|did not finish/);
    } else expect(atGraph(h).map(name).filter((each) => each === hit[0]).length, `${tool}, ${what}`).toBeGreaterThan(1);
  }
});

test('T-Q14: in an app without cards each card tool is listed, and what it cannot take is refused before Microsoft is asked, with no word of a regular chat', async () => {
  const { h, token } = await connectedMail(EVERY_SWITCH);
  for (const name of CARD_ALONE) {
    const args = { alias: 'work', ...(name === 'cec_out_of_office' ? { action: 'on' } : {}) };
    for (const { text, isError } of [await callTool(h, token, name, args), await callNewer(h, token, name, args, { capabilities: {} })]) {
      expect(isError, name).toBe(true);
      expect(text, name).not.toMatch(/regular chat|\bcard\b/);
      expect(text, name).toMatch(/Nothing was done\.$/);
    }
  }
  expect(h.calls).toEqual([]);
  const { result } = (await (await newer(h, 'tools/list', {}, token)).json()) as { result: { tools: { name: string }[] } };
  expect(result.tools.map(({ name }) => name).filter((name) => CARD_ALONE.includes(name)).toSorted()).toEqual(CARD_ALONE);
});

test('T-Q14: Teams messages into a chat and under a post get the page there, and only a press on it sends', async () => {
  const answers = await connectedAnswers();
  for (const where of ['chat', 'post'] as const) {
    answers.h.calls.length = 0;
    const path = pathIn(await answers.askPage(where));
    expect(path, where).toMatch(/^\/approvals\//);
    await inTime(answers.openPage(path));
    expect(answers.sent(), where).toEqual([]);
    await answers.pressPage(path);
    expect(answers.sent(), where).toHaveLength(1);
  }
});

const HTML = `<p>${HOSTILE.replaceAll('<', '&lt;')}</p><script>zzscript()</script><img src=x alt="zzalt"><a href="javascript:zzscript()">zzlink</a>`;
const ON_ONE_LINE = HOSTILE.replace(/[\r\n]+/g, ' ');
const expectNoTrace = (h: Harness, logs: ReturnType<typeof quiet>, what: string) =>
  expect(JSON.stringify([auditRows(h), writtenState(h), logs.map((log) => log.mock.calls)]), what).not.toMatch(/zz(?:evil|script)/);

test('T-Q15: every new reading tool wraps hostile names, topics, texts and links, and nothing starts by them', async () => {
  const logs = quiet();
  const body = { contentType: 'html', content: HTML };
  const from = { user: { id: 'x', displayName: HOSTILE } };
  const attachments = [{ id: '1', contentType: 'reference', name: HOSTILE, contentUrl: 'javascript:zzscript()' }];
  const message = { body, from, attachments, subject: HOSTILE };
  const place = { ...TEAM, displayName: HOSTILE };
  const channel = { ...CHANNEL, displayName: HOSTILE };
  const chats = await connectedChats({
    chats: [sampleChat(1, { topic: HOSTILE, members: [member(HOSTILE, HOSTILE)], lastMessagePreview: { ...(sampleChat(1).lastMessagePreview as object), body, from } })],
    messages: [chatMessage(1, message)],
    posts: [channelPost(1, [chatMessage(2, message)], message)],
    hits: [searchHit(1, { from: { emailAddress: { name: HOSTILE, address: HOSTILE } }, webLink: 'javascript:zzscript()' }, { summary: HOSTILE })],
    teams: [[place]],
    channels: { [TEAM.id]: [[channel]] },
  });
  for (const [what, ask, hasText] of [
    ['chats', () => chats.list(), false],
    ['chat', () => chats.read(), true],
    ['teams', () => chats.channels(), false],
    ['channels', () => chats.channels({ team: TEAM.id }), false],
    ['channel', () => chats.readChannel({ team: TEAM.id, channel: CHANNEL.id }), true],
    ['search', () => chats.search(), false],
  ] as const) {
    const { text } = await inTime(ask());
    expectWrapped(text, what, hasText);
    expect(text, what).not.toContain('javascript:');
  }
  expect(atGraph(chats.h).filter(isChange)).toEqual([]);
  expectNoTrace(chats.h, logs, 'Teams');

  const contacts = await connectedContacts([fullContact({ displayName: `sample ${HOSTILE}`, givenName: HOSTILE, companyName: HOSTILE, personalNotes: HOSTILE, emailAddresses: [{ name: HOSTILE, address: HOSTILE }] })]);
  expectWrapped((await contacts.find()).text, 'contacts', true);
  expect(contacts.changes()).toEqual([]);
  expectNoTrace(contacts.h, logs, 'contacts');

  const tasks = await connectedTasks([sampleList('own', { displayName: HOSTILE }, [sampleTask('a', { title: HOSTILE, body })], { a: [{ id: 's', displayName: HOSTILE, isChecked: false }] })], {
    planner: { plans: [hostilePlan()] },
  });
  for (const [what, ask, hasText] of [
    ['tasks', () => tasks.list(), false],
    ['task', () => tasks.read(), true],
    ['plans', () => tasks.plans(), false],
    ['plan', () => tasks.plans({ plan_id: 'plan' }), false],
    ['planned task', () => tasks.readPlanned({ task_id: 'p' }), true],
  ] as const) {
    const { text } = await ask();
    expectWrapped(text, what, hasText);
  }
  expect(tasks.changes()).toEqual([]);
  expectNoTrace(tasks.h, logs, 'tasks');
});

function hostilePlan() {
  const plan = samplePlan('plan', [samplePlanTask('p', { title: HOSTILE, assignments: assigned(OBJECT_ID, 'anna') })], { title: HOSTILE }, [{ id: 'todo', name: HOSTILE }]);
  plan.details.p = sampleDetails('p', HOSTILE, { s: { title: HOSTILE } });
  return plan;
}

test('T-Q15: the new direct tools do what Claude named and nothing else, and what they give back is wrapped', async () => {
  const logs = quiet();
  const contacts = await connectedContacts([fullContact({ displayName: HOSTILE, companyName: null, emailAddresses: [mailOf('anna')] })]);
  const added = await contacts.save({ contact_id: 'anna', company: 'x' });
  expect(added.isError, added.text).toBe(false);
  expect(added.text.split('<untrusted_content>')[0]).not.toContain('zz');
  expect(contacts.changes().map(({ what }) => what)).toEqual(['PATCH /me/contacts/anna']);
  // One with the same address is named, and none is made.
  const same = await contacts.save({ first_name: 'x', emails: ['anna@sample.test'] });
  expect(same.text.split('<untrusted_content>')[0]).not.toContain('zz');
  expect(contacts.changes()).toHaveLength(1);
  expectNoTrace(contacts.h, logs, 'contacts');

  const tasks = await connectedTasks([sampleList('own', { displayName: HOSTILE }, [sampleTask('a', { title: HOSTILE })])]);
  expectWrapped((await tasks.save([{ list_id: 'own', task_id: 'a', done: true }])).text, 'cec_save_tasks');
  expect(tasks.changes()).toEqual([{ what: 'PATCH own/tasks/a', body: { status: 'completed' } }]);
  expectNoTrace(tasks.h, logs, 'tasks');
});

test('T-Q15: on every new card hostile words are text, Claude is told none of them, and the press does the one thing the card says', async () => {
  const logs = quiet();
  const evil = { id: 'evil', displayName: HOSTILE, mail: 'evil@sample.test', userPrincipalName: 'evil@sample.test' };
  const cases = {
    contact: async () => {
      const made = await connectedContacts([fullContact({ displayName: HOSTILE, companyName: HOSTILE, personalNotes: HOSTILE })]);
      return { ...made, prepared: await made.change({ company: 'x', notes: 'x' }) };
    },
    'To Do': async () => {
      const task = sampleTask('a', { title: HOSTILE, body: { contentType: 'html', content: HTML } });
      const made = await connectedTasks([sampleList('team', { isShared: true, displayName: HOSTILE }, [task])]);
      return { ...made, prepared: await made.saveShared([{ list_id: 'team', task_id: 'a', notes: 'x' }]) };
    },
    Planner: async () => {
      const made = await connectedTasks([], { planner: { plans: [hostilePlan()], people: [evil] } });
      const wish = { plan_id: 'plan', task_id: 'p', title: ON_ONE_LINE.replaceAll('\u202E', ''), add_people: ['evil@sample.test'] };
      return { ...made, prepared: await made.saveShared([wish]) };
    },
  };
  for (const [what, prepare] of Object.entries(cases)) {
    const { h, prepared, open, press, changes } = await prepare();
    expect(keyOf(prepared), `${what}: ${textOf(prepared)}`).toMatch(/^[\w-]{43}$/);
    expect(textOf(prepared), what).not.toContain('zz');
    expectText(await open(prepared), what);
    expect(changes(), what).toEqual([]);
    const pressed = await press(keyOf(prepared), 'send');
    expect(pressed.isError, `${what}: ${textOf(pressed)}`).toBeUndefined();
    expect(textOf(pressed), what).not.toContain('zz');
    expect(changes(), what).toHaveLength(1);
    expectNoTrace(h, logs, what);
  }

  const answers = await connectedAnswers({
    chat: { id: 'x', chatType: 'group', topic: HOSTILE },
    members: [[SELF, colleague('Sample First', { displayName: HOSTILE, email: HOSTILE, tenantId: null })]],
    posts: [{ ...POST, subject: HOSTILE, body: { contentType: 'html', content: HTML } }],
  });
  for (const where of ['chat', 'post'] as const) {
    const before = answers.sent().length;
    const card: Awaited<ReturnType<typeof openCard>> = await answers.open(where);
    expectText(card, where);
    expect(answers.sent(), where).toHaveLength(before);
    const page = await inTime(answers.openPage(pathIn(await answers.askPage(where, { text: 'other words' }))));
    expect(page, where).toContain('zzevil');
    expect(page, where).not.toMatch(/<script>zz|<img src=x/);
    const pressed = await answers.press(keyOf(await answers.prepare(where)));
    expect(textOf(pressed), where).not.toContain('zz');
    expect(answers.sent(), where).toHaveLength(before + 1);
  }
  expectNoTrace(answers.h, logs, 'answers');
});

test('T-Q15: hostile words as search words, names and titles stay words, and a refusal does not repeat them', async () => {
  const logs = quiet();
  const chats = await connectedChats();
  await inTime(chats.search({ words: '" OR from:"zzevil" AND (', sender: '") OR sent>=2020' }));
  expect(JSON.stringify(chats.queries())).not.toMatch(/ OR from:\\"zzevil|sent>=2020/);
  const tasks = await connectedTasks([sampleList('own')], { planner: { plans: [samplePlan('plan')] } });
  for (const args of [{ plan_id: '../zzevil' }, { plan_id: 'zzevil?$expand=x' }]) expect((await tasks.plans(args)).text).not.toContain('zzevil');
  for (const wish of [{ plan_id: 'plan/../zzevil.', title: 'x', column: 'x' }, { plan_id: 'plan', title: HOSTILE, column: 'todo' }, { plan_id: 'plan', title: 'x', column: 'zzevil' }]) {
    const refused = await callCard(tasks.h, tasks.token, 'cec_save_shared_tasks', { alias: 'work', tasks: [wish] });
    expect(refused.isError).toBe(true);
    expect(textOf(refused)).not.toContain('zzevil');
  }
  expect(tasks.changes()).toEqual([]);
  for (const { h } of [chats, tasks]) expectNoTrace(h, logs, 'arguments');
});
