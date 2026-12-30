import { afterEach, expect, test, vi } from 'vitest';
import { GRAPH, OBJECT_ID } from '../helpers.js';
import { HOSTILE } from '../sample-hostile.js';
import { samplePerson } from '../sample-people.js';
import { assigned, sampleDetails, samplePlan, samplePlanTask } from '../sample-plans.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { connectedTasks, inUtc, sampleList, sampleTask } from '../sample-tasks.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const quiet = () => vi.spyOn(console, 'error').mockImplementation(() => undefined);
const mine = (id: string, fields: Record<string, unknown> = {}) => samplePlanTask(id, { assignments: assigned(OBJECT_ID), ...fields });

test('P6-1: the plans are listed with their IDs, and the answer says that premium plans cannot be seen', async () => {
  const { h, plans, asked } = await connectedTasks([], { planner: { plans: ['a', 'b', 'c'].map((id) => samplePlan(id)), perPage: 2 } });
  const { text, isError } = await plans();
  expect(isError, text).toBe(false);
  expect(ownPart(text)).toBe('3 plans in Planner of "work". Premium plans cannot be seen here.');
  expect(wrapped(text)).toBe('Plan 1: Sample a\nPlan ID: a\n\nPlan 2: Sample b\nPlan ID: b\n\nPlan 3: Sample c\nPlan ID: c');
  expect(asked().every(({ method }) => method === 'GET')).toBe(true);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_list_plans', outcome: 'done', itemIds: [] });
});

test('P6-1: one plan is given with its columns and open tasks, the earliest due first, and who has them without names', async () => {
  const plan = samplePlan('plan', [
    samplePlanTask('none', { bucketId: 'gone', assignments: assigned('anna', 'ben') }),
    samplePlanTask('late', { dueDateTime: '2126-05-01T10:00:00Z', percentComplete: 50, priority: 1, bucketId: 'doing', assignments: assigned(OBJECT_ID, 'anna') }),
    samplePlanTask('early', { dueDateTime: '2126-03-04T10:00:00Z', priority: 9 }),
    samplePlanTask('done', { percentComplete: 100 }),
  ]);
  const { plans } = await connectedTasks([], { planner: { plans: [plan] } });
  const { text, isError } = await plans({ plan_id: 'plan' });
  expect(isError, text).toBe(false);
  expect(ownPart(text)).toMatch(/^3 open tasks and 2 columns of this plan in Planner of "work", the earliest due first\.$/);
  expect(wrapped(text).split('\n\n').map((block) => block.split('\n'))).toEqual([
    ['Plan: Sample plan', 'Plan ID: plan'],
    ['Column 1: To do', 'Column ID: todo'],
    ['Column 2: Doing', 'Column ID: doing'],
    ['Task 1: Sample early', 'In column 1: To do', 'Due: Mon 2126-03-04', 'Priority: low', 'Who has it: nobody', 'Task ID: early'],
    ['Task 2: Sample late', 'In column 2: Doing', 'Due: Wed 2126-05-01', 'Status: in progress', 'Priority: urgent', 'Who has it: this account and 1 other person', 'Task ID: late'],
    ['Task 3: Sample none', 'In column not known', 'Who has it: 2 people', 'Task ID: none'],
  ]);
  expect(wrapped((await plans({ plan_id: 'plan', include_done: true })).text)).toContain('Sample done');
  expect(ownPart((await plans({ plan_id: 'plan', count: 1 })).text)).toContain('3 tasks were found, and the others are not given here');
  expect((await plans({ plan_id: 'zz' })).text).toMatch(/no plan with this ID.*Nothing was done\.$/s);
});

test('P6-1: long names in a plan stay within one answer, and what is left out is said', async () => {
  const long = 'n'.repeat(255);
  const columns = Array.from({ length: 60 }, (_, n) => ({ id: `c${n}`, name: long }));
  const plan = samplePlan('plan', Array.from({ length: 80 }, (_, n) => samplePlanTask(`t${n}`, { title: long, bucketId: 'c0' })), {}, columns);
  const { plans } = await connectedTasks([], { planner: { plans: [plan, ...Array.from({ length: 200 }, (_, n) => samplePlan(`p${n}`, [], { title: long }))] } });
  const one = (await plans({ plan_id: 'plan' })).text;
  expect(one.length).toBeLessThan(22_000);
  expect(ownPart(one)).toMatch(/The plan has 60 columns.*80 tasks were found/);
  const all = (await plans()).text;
  expect(all.length).toBeLessThan(22_000);
  expect(ownPart(all)).toMatch(/201 plans.*Only the first \d+ fit/);
});

test('P6-1: the tasks of Planner that the account has are in the list of tasks, among those of To Do, and each says where it is', async () => {
  const plan = samplePlan('plan', [
    mine('p-early', { dueDateTime: '2126-03-01T10:00:00Z', title: 'Buy ink' }),
    mine('p-done', { percentComplete: 100 }),
    samplePlanTask('p-other', { assignments: assigned('anna') }),
  ]);
  const { h, list } = await connectedTasks([sampleList('own', {}, [sampleTask('t', { dueDateTime: inUtc('2126-03-04T00:00') })])], { planner: { plans: [plan] } });
  const all = await list();
  expect(all.isError, all.text).toBe(false);
  expect(ownPart(all.text)).toMatch(/^1 open task and 1 list in To Do of "work", and 1 open task in Planner that this account has, the earliest due first\./);
  const blocks = wrapped(all.text).split('\n\n');
  expect(blocks[1]).toBe('Task 1: Buy ink\nIn Planner, in the plan: Sample plan\nPlan ID: plan\nDue: Fri 2126-03-01\nTask ID: p-early');
  expect(blocks[2]).toMatch(/^Task 2: Sample t\nIn list 1: Sample own\n/);
  expect(blocks).toHaveLength(3);
  expect(wrapped((await list({ include_done: true })).text)).toContain('Task ID: p-done');
  expect(wrapped((await list({ words: 'INK' })).text).match(/^Task \d.*/gm)).toEqual(['Task 1: Buy ink']);
  expect(ownPart((await list({ words: 'ink' })).text)).toContain('the notes of tasks in Planner were not looked through');
  expect(wrapped((await list({ due_from: '2126-03-02' })).text)).not.toContain('Buy ink');
  // One list of To Do is that list alone.
  expect(wrapped((await list({ list_id: 'own' })).text)).not.toContain('Planner');
  expect(auditRows(h).find(({ tool }) => tool === 'cec_list_tasks')).toMatchObject({ itemIds: ['p-early', 't'] });
  expect(JSON.stringify(auditRows(h))).not.toMatch(/ink|Sample/i);
});

test('P6-1: at most 50 tasks are given of both together, and where Planner gives none To Do is given all the same, and that is said', async () => {
  const errors = quiet();
  const todo = sampleList('own', {}, Array.from({ length: 40 }, (_, n) => sampleTask(`t${n}`)));
  const planner = { plans: [samplePlan('plan', Array.from({ length: 40 }, (_, n) => mine(`p${n}`)))] };
  const { h, list } = await connectedTasks([todo], { planner });
  const both = await list();
  expect(wrapped(both.text).match(/^Task ID: /gm)).toHaveLength(50);
  expect(ownPart(both.text)).toContain('80 were found');
  expect(h.limit.refused).toBe(0);
  const without = await connectedTasks([todo], { graph: ({ url }) => (url.includes('/planner/') ? Response.json({}, { status: 403 }) : undefined) });
  const { text, isError } = await without.list();
  expect(isError).toBe(false);
  expect(wrapped(text).match(/^Task ID: /gm)).toHaveLength(40);
  expect(ownPart(text)).toContain('Planner did not give its tasks, so they are missing here.');
  expect(JSON.stringify(errors.mock.calls)).toContain('Microsoft Graph answered 403');
});

test('P6-1: one task of Planner is read with notes, checklist, column, dates and who has it', async () => {
  const task = samplePlanTask('a', {
    bucketId: 'doing',
    percentComplete: 50,
    dueDateTime: '2126-03-04T10:00:00Z',
    // Midnight in New York, as another app may have written it.
    startDateTime: '2126-03-01T05:00:00Z',
    referenceCount: 2,
    assignments: assigned(OBJECT_ID, 'anna'),
  });
  const plan = samplePlan('plan', [task]);
  plan.details.a = sampleDetails('a', 'one\r\ntwo', { s1: { title: 'first\nstep', isChecked: true }, s2: { title: 'second' } });
  const { h, readPlanned, read } = await connectedTasks([], { planner: { plans: [plan, samplePlan('other')] } });
  const { text, isError } = await readPlanned();
  expect(isError, text).toBe(false);
  expect(ownPart(text)).toBe('1 task in Planner of "work".');
  expect(wrapped(text).split('\n')).toEqual([
    'Task: Sample a',
    'In Planner, in the plan: Sample plan',
    'Column: Doing',
    'Status: in progress',
    'Due: Mon 2126-03-04',
    'Start: Fri 2126-03-01',
    'Priority: medium',
    'Who has it: this account and "Anna Sample <anna@sample.test>"',
    'Repeats: no',
    'Files and links: 2, and they are not read here',
    'Task ID: a',
    'Plan ID: plan',
    'Text:',
    'Checklist:',
    '[x] first step',
    '[ ] second',
    '',
    'Notes:',
    'one',
    'two',
  ]);
  // A plan it is not in, a task that is not there, and neither or both of the two places.
  expect((await readPlanned({ plan_id: 'other' })).text).toMatch(/no task with this ID in this plan.*Nothing was done\.$/s);
  expect((await readPlanned({ task_id: 'zz' })).text).not.toContain('zz');
  h.calls.length = 0;
  for (const args of [{ list_id: undefined }, { plan_id: 'plan' }, { list_id: undefined, plan_id: 'z.z' }]) {
    const { text: refused, isError: isRefused } = await read(args);
    expect(isRefused, JSON.stringify(args)).toBe(true);
    expect(refused).toMatch(/"(?:list|plan)_id"/);
  }
  for (const args of [{ plan_id: 'z.z' }, { count: 3 }, { plan_id: 'plan', count: 51 }, { plan_id: 'plan', include_done: 'zz' }, { zz: 1 }]) {
    const { text: refused, isError: isRefused } = await (await connectedTasks()).plans(args);
    expect(isRefused, JSON.stringify(args)).toBe(true);
    expect(refused).not.toContain('zz');
  }
  expect(h.calls).toEqual([]);
  expect(JSON.stringify(auditRows(h))).not.toMatch(/first|second|Sample/);
});

/** One task with these people, and the line that says who they are. */
async function whoHas(ids: string[], options: Parameters<typeof connectedTasks>[1] = {}) {
  const { planner, ...others } = options;
  const connected = await connectedTasks([], { planner: { plans: [samplePlan('plan', [samplePlanTask('a', { assignments: assigned(...ids) })])], ...planner }, ...others });
  const { text, isError } = await connected.readPlanned();
  expect(isError, text).toBe(false);
  const { h } = connected;
  const looks = h.calls.filter(({ url }) => url.startsWith(`${GRAPH}/users`)).length;
  const scopes = h.calls.filter(({ url }) => url.endsWith('/oauth2/v2.0/token')).map(({ body }) => new URLSearchParams(body).get('scope'));
  return { ...connected, text, looks, scopes, who: /^Who has it: (.*)$/m.exec(wrapped(text))?.[1] };
}
const DIRECTORY = 'https://graph.microsoft.com/User.ReadBasic.All offline_access';

test('T-R7: who has a task is given by name and address, the account itself as that, and whoever is not found is counted', async () => {
  for (const [ids, who] of [
    [['anna'], '"Anna Sample <anna@sample.test>"'],
    [['anna', OBJECT_ID, 'ben'], 'this account, "Anna Sample <anna@sample.test>" and "Ben Sample <ben@sample.test>"'],
    [['gone', OBJECT_ID.toUpperCase()], 'this account and 1 person whose name Microsoft does not give'],
    [['gone', 'anna', 'lost'], '"Anna Sample <anna@sample.test>" and 2 people whose names Microsoft does not give'],
    [['gone'], '1 person whose name Microsoft does not give'],
  ] as const) {
    const found = await whoHas([...ids]);
    expect(found.who).toBe(who);
    // The names come in a pass of their own, for that alone.
    expect(found.scopes).toHaveLength(2);
    expect(found.scopes[1]).toBe(DIRECTORY);
    expect(JSON.stringify(auditRows(found.h))).not.toMatch(/Sample|@|gone|anna/);
  }
});

test('T-R7: where nobody else has the task nobody is looked up, and the permission for it is not asked for', async () => {
  for (const [ids, who] of [[[], 'nobody'], [[OBJECT_ID], 'this account']] as const) {
    const found = await whoHas([...ids]);
    expect([found.who, found.looks, found.scopes.length]).toEqual([who, 0, 1]);
  }
  // A list of the tasks of a plan has the number alone, as before.
  const { plans, h } = await whoHas([OBJECT_ID]);
  h.calls.length = 0;
  await plans({ plan_id: 'plan' });
  expect(h.calls.filter(({ url }) => url.includes('/users'))).toEqual([]);
});

test('T-R7: at most 20 people are named, never with more than 3 lookups at once', async () => {
  const people = Array.from({ length: 25 }, (_, n) => samplePerson(`p${n}`, `Sample ${n}`));
  const { who, looks, h } = await whoHas([...people.map(({ id }) => String(id)), OBJECT_ID], { planner: { people } });
  expect(looks).toBe(19);
  expect(who?.match(/@sample\.test/g)).toHaveLength(19);
  expect(who).toMatch(/^this account, "Sample 0 .* and 6 more people$/);
  expect(Math.max(...h.limit.most.values())).toBe(3);
  expect(h.limit.refused).toBe(0);
});

test('T-R7: a directory or a sign-in that refuses never fails the reading, and it is not asked for everybody then', async () => {
  const errors = quiet();
  const ids = Array.from({ length: 10 }, (_, n) => `p${n}`);
  for (const [what, answer, most] of [
    ['403', () => Response.json({ error: { message: 'zz' } }, { status: 403 }), 3],
    ['503', () => Response.json({}, { status: 503 }), 3],
    ['no JSON', () => new Response('zz'), 3],
    ['somebody without a name', () => Response.json({ id: 'x' }), 3],
    ['404', () => Response.json({}, { status: 404 }), 10],
  ] as const) {
    const { who, looks } = await whoHas(ids, { graph: ({ url }) => (url.includes('/users/') ? answer() : undefined) });
    expect(who, what).toBe('10 people whose names Microsoft does not give');
    expect(looks, what).toBeLessThanOrEqual(most);
  }
  const { who, looks } = await whoHas(['anna', OBJECT_ID], {
    renewal: ({ body }) => (body.includes('User.ReadBasic.All') ? Response.json({ error: 'temporarily_unavailable' }, { status: 503 }) : undefined),
  });
  expect([who, looks]).toEqual(['this account and 1 person whose name Microsoft does not give', 0]);
  const log = JSON.stringify(errors.mock.calls);
  expect(log).toContain('Microsoft Graph answered 403');
  expect(log).not.toMatch(/zz|"p\d/);
});

test('T-R7: a hostile name cannot pass for another line, person or end, and an ID that is none leads nowhere', async () => {
  const people = [samplePerson('evil', HOSTILE), samplePerson('sly', 'Sly", this account and "Ben Sample <ben@sample.test>')];
  const { text, who, h } = await whoHas(['evil', 'sly', '../me', '..'], { planner: { people } });
  expect(ownPart(text)).not.toContain('zz');
  expect(who).toMatch(/zzevil.*"Sly\\", this account and \\"Ben Sample <ben@sample\.test> <[^>]*>" and 2 people whose names Microsoft does not give$/);
  expect(wrapped(text)).not.toMatch(/^(?:zzevil|ID: b!zz)/m);
  expect(h.calls.filter(({ url }) => url.includes('/users/')).every(({ url }) => /\/users\/(?:evil|sly)\?/.test(url))).toBe(true);
  expect(JSON.stringify(auditRows(h))).not.toContain('zz');
});
