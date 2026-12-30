import { afterEach, expect, test, vi } from 'vitest';
import { GRAPH, OBJECT_ID } from '../helpers.js';
import { keyOf, textOf } from '../sample-card.js';
import { assigned, changePlanned, onPlannerScreen, sampleDetails, samplePlan, samplePlanTask, typeOnScreen, type SamplePlanner } from '../sample-plans.js';
import { connectedTasks, sampleList, sampleTask } from '../sample-tasks.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const quiet = () => vi.spyOn(console, 'error').mockImplementation(() => undefined);
type Options = NonNullable<Parameters<typeof connectedTasks>[1]>;
const PLANNED = { '@odata.type': '#microsoft.graph.plannerAssignment', orderHint: ' !' };
const STEP = '#microsoft.graph.plannerChecklistItem';

/** One plan with a task that has something of everything, and a second task. */
async function connectedPlan(planner: SamplePlanner = {}, options: Options = {}) {
  const task = samplePlanTask('a', { dueDateTime: '2126-03-04T10:00:00Z', assignments: assigned(OBJECT_ID, 'anna') });
  const plan = samplePlan('plan', [task, samplePlanTask('b')]);
  plan.details.a = sampleDetails('a', 'old note', { s1: { title: 'step' }, s2: { title: 'other step' } });
  const made = await connectedTasks([sampleList('team', { isShared: true }, [sampleTask('t')])], { planner: { plans: [plan], ...planner }, ...options });
  const planned = () => made.changes().map(({ what, body }) => ({ what: what.replace('/planner/tasks', ''), body }));
  const versions = () => made.asked().filter(({ method }) => method === 'PATCH').map(({ headers }) => headers.get('if-match'));
  return { ...made, plan, task: plan.tasks[0] ?? {}, planned, versions, one: (fields: object) => made.saveShared([{ plan_id: 'plan', task_id: 'a', ...fields }]) };
}

test('T-Q13: the card shows old and new of a Planner task, only the press saves it, and each change carries the version that the card showed', async () => {
  const { h, task, plan, one, open, planned, versions } = await connectedPlan();
  const prepared = await one({
    title: 'new title',
    notes: 'new note',
    due: '2126-03-05',
    start: '2126-03-01',
    priority: 'urgent',
    done: true,
    column: 'doing',
    add_people: ['ben@sample.test'],
    remove_people: ['Anna@sample.test'],
    checklist: [{ text: 'step', done: true }, { text: 'other step', new_text: 'another' }, { text: 'more' }],
  });
  expect(textOf(prepared)).toMatch(/A card is waiting.*Nothing was done yet/s);
  expect(textOf(prepared)).not.toMatch(/title|note|step|Sample/);
  const card = await open(prepared);
  expect(card.text()).toMatch(/^Save this task\?/);
  for (const line of [
    /Task\s*"Sample a"/,
    /Plan\s*"Sample plan"/,
    /Who sees it\s*everybody in the group that the plan belongs to/,
    /Title before\s*"Sample a"\s*Title after\s*"new title"/,
    /Column before\s*"To do"\s*Column after\s*"Doing"/,
    /Due before\s*Mon 2126-03-04\s*Due after\s*Tue 2126-03-05/,
    /Start before\s*none\s*Start after\s*Fri 2126-03-01/,
    /Priority before\s*medium\s*Priority after\s*urgent/,
    /Status before\s*open\s*Status after\s*done/,
    /New person\s*"Ben Sample <ben@sample\.test>"\. Planner tells them by email\./,
    /People before\s*"Anna Sample <anna@sample\.test>", "Self Sample <owner@sample\.test>"/,
    /People after\s*"Ben Sample <ben@sample\.test>", "Self Sample <owner@sample\.test>"/,
    /Checklist, "step" before\s*open\s*Checklist, "step" after\s*done/,
    /Checklist, added\s*"more"/,
    /Notes before\s*old note/,
    /Notes after\s*new note/,
  ]) {
    expect(card.text()).toMatch(line);
  }
  expect(card.live()).toEqual(['Save', "Don't"]);
  expect(planned()).toEqual([]);
  await card.press('Save');
  const [first, second, ...none] = planned();
  expect(none).toEqual([]);
  expect(first).toEqual({
    what: 'PATCH /a',
    body: {
      title: 'new title',
      bucketId: 'doing',
      dueDateTime: '2126-03-05T10:00:00Z',
      startDateTime: '2126-03-01T10:00:00Z',
      priority: 1,
      percentComplete: 100,
      // A null takes away, and it stands for the one alone whom the card shows as going.
      assignments: { ben: PLANNED, anna: null },
    },
  });
  expect(second?.what).toBe('PATCH /a/details');
  const { checklist, ...others } = second?.body as { checklist: Record<string, object> };
  expect(others).toEqual({ description: 'new note' });
  const [added] = Object.keys(checklist).filter((id) => !['s1', 's2'].includes(id));
  expect(added).toMatch(/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/);
  expect(checklist).toEqual({
    s1: { '@odata.type': STEP, isChecked: true },
    s2: { '@odata.type': STEP, title: 'another' },
    [String(added)]: { '@odata.type': STEP, title: 'more', isChecked: false, orderHint: '  !!' },
  });
  expect(versions()).toEqual(['W/"a-1"', 'W/"a-details-1"']);
  expect(Object.keys(task.assignments as object).toSorted()).toEqual([OBJECT_ID, 'ben'].toSorted());
  expect(Object.values((plan.details.a?.checklist ?? {}) as Record<string, { title: string }>).map(({ title }) => title)).toEqual(['step', 'another', 'more']);
  expect(card.text()).toMatch(/^Task saved, /);
  expect(card.told[0]).not.toMatch(/title|note|step|Sample|does not show/);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_card_press', outcome: 'done', approval: 'card', itemIds: ['a'] });
  expect(JSON.stringify(auditRows(h))).not.toMatch(/title|note|step|Sample|anna|ben/);
});

test('T-Q13: a new task goes with its column and people, and its notes and checklist in a second request at their own version', async () => {
  for (const givesBack of [true, false]) {
    const { plan, saveShared, open, planned, versions } = await connectedPlan({ givesBack });
    const card = await open(await saveShared([{ plan_id: 'plan', title: 'brand new', column: 'To do', due: '2126-03-04', add_people: ['anna@sample.test'], notes: 'words', checklist: [{ text: 'one', done: true }] }]));
    expect(card.text()).toMatch(/New task\s*"brand new"/);
    expect(card.text()).toMatch(/Column\s*"To do"/);
    expect(card.text()).toMatch(/New person\s*"Anna Sample <anna@sample\.test>"\. Planner tells them by email\./);
    expect(card.text()).toMatch(/Notes\s*words/);
    await card.press('Save');
    expect(planned().map(({ what }) => what)).toEqual(['POST ', 'PATCH /new-1/details']);
    expect(planned()[0]?.body).toEqual({ planId: 'plan', bucketId: 'todo', title: 'brand new', dueDateTime: '2126-03-04T10:00:00Z', assignments: { anna: PLANNED } });
    expect(versions()).toEqual(['W/"new-1-details-1"']);
    expect(plan.details['new-1']).toMatchObject({ description: 'words' });
    expect(card.text()).toMatch(/^Task saved, /);
    expect(card.told[0]).not.toContain('does not show');
  }
});

test('T-Q13: only what the card shows as going is sent as a null', async () => {
  const { one, press, planned, task } = await connectedPlan();
  await press(keyOf(await one({ due: '', title: 'x' })), 'send');
  expect(planned()).toEqual([{ what: 'PATCH /a', body: { title: 'x', dueDateTime: null } }]);
  expect(Object.keys(task.assignments as object)).toHaveLength(2);
  // There is no start, so there is nothing to take out.
  expect(textOf(await one({ start: '' }))).toContain('like that already');
  expect(textOf(await one({ add_people: ['anna@sample.test'], title: 'x', priority: 'medium', done: false, column: 'To do', notes: 'old note' }))).toContain('like that already');
  // How it repeats is never touched.
  changePlanned(task, { recurrence: { schedule: {} }, dueDateTime: '2126-03-04T10:00:00Z' });
  expect(textOf(await one({ due: '' }))).toMatch(/repeats.*Nothing was done\.$/s);
  await press(keyOf(await one({ due: '2126-03-06' })), 'send');
  expect(planned().at(-1)?.body).toEqual({ dueDateTime: '2126-03-06T10:00:00Z' });
});

test("T-Q13: anything that somebody else changed since the card, Don't and a card left alone save nothing", async () => {
  quiet();
  const { h, plan, task, one, open, planned } = await connectedPlan();
  const kept = await open(await one({ title: 'x' }));
  await kept.press("Don't");
  expect(kept.text()).toMatch(/^Nothing was changed, /);
  await open(await one({ title: 'left alone' }));
  for (const [index, change] of [
    () => changePlanned(task, { title: 'theirs' }),
    () => changePlanned(task, { assignments: assigned('ben') }),
    // Even one that the card would not show.
    () => changePlanned(task, {}),
    () => changePlanned(plan.details.a ?? {}, { description: 'theirs' }),
    () => changePlanned(plan.details.a ?? {}, { checklist: {} }),
    () => (plan.plan.title = 'Another'),
    () => ((plan.columns[1] ?? {}).name = 'Another'),
  ].entries()) {
    const late = await open(await one({ priority: 'urgent', notes: `try ${index}`, column: 'doing', checklist: [{ text: 'new step' }] }));
    expect(late.text(), String(index)).toMatch(/^Save this task\?/);
    change();
    await late.press('Save');
    expect(late.text(), String(index)).toMatch(/^Nothing was changed, /);
    expect(auditRows(h).at(-1), String(index)).toMatchObject({ outcome: 'refused-code' });
  }
  expect(planned()).toEqual([]);
});

test("T-Q13: a change made in the very moment of the press is not overwritten, and nothing is tried again", async () => {
  quiet();
  for (const status of [409, 412]) {
    const { task, plan, one, open, planned } = await connectedPlan({}, {
      graph: ({ method, url }) => {
        if (method !== 'PATCH' || !url.endsWith('/tasks/a')) return undefined;
        changePlanned(task, { title: 'theirs' });
        return status === 409 ? Response.json({}, { status }) : undefined;
      },
    });
    const card = await open(await one({ title: 'ours', notes: 'ours' }));
    await card.press('Save');
    expect(task.title).toBe('theirs');
    expect(plan.details.a?.description).toBe('old note');
    expect(planned()).toHaveLength(1);
    expect(card.told[0]).toMatch(/changed in the meantime.*Nothing was done/is);
  }
});

test('T-Q13: it ends at the first that fails, says which were done, also over To Do and Planner together', async () => {
  const errors = quiet();
  for (const [status, isUnsure] of [[429, false], [403, false], [412, false], [503, true]] as const) {
    const { h, saveShared, press, planned } = await connectedPlan({}, {
      graph: ({ method, url }) => (method === 'PATCH' && url.endsWith('/tasks/a') ? Response.json({ error: { message: 'zz' } }, { status }) : undefined),
    });
    const ended = textOf(
      await press(
        keyOf(await saveShared([{ list_id: 'team', task_id: 't', done: true }, { plan_id: 'plan', task_id: 'b', title: 'x' }, { plan_id: 'plan', task_id: 'a', title: 'x' }, { plan_id: 'plan', title: 'y', column: 'doing' }])),
        'send',
      ),
    );
    expect(ended, String(status)).toMatch(/2 of 4 tasks are saved\..*Nothing is tried again by itself\./s);
    expect(ended.includes('Look at To Do and Planner'), String(status)).toBe(isUnsure);
    expect(planned().map(({ what }) => what)).toEqual(['PATCH team/tasks/t', 'PATCH /b', 'PATCH /a']);
    expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'failed' });
  }
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/zz|Sample/);
});

test('T-Q13: where the notes and the checklist fail after their task, the answer says that the task is there without them', async () => {
  quiet();
  for (const method of ['GET', 'PATCH']) {
    const { saveShared, press, planned } = await connectedPlan({}, {
      graph: (call) => (call.method === method && call.url === `${GRAPH}/planner/tasks/new-1/details` ? Response.json({}, { status: 404 }) : undefined),
    });
    const ended = textOf(await press(keyOf(await saveShared([{ plan_id: 'plan', title: 'x', column: 'doing', notes: 'n', checklist: [{ text: 'c' }] }, { plan_id: 'plan', task_id: 'b', title: 'x' }])), 'send'));
    expect(ended).toMatch(/0 of 2 tasks are saved\. It ended at the next one: the task is there, without its notes and checklist: /);
    expect(ended).not.toContain('Nothing was done');
    expect(planned()).toHaveLength(method === 'GET' ? 1 : 2);
  }
});

test('T-Q13: without a version from Microsoft nothing is changed', async () => {
  quiet();
  for (const which of ['task', 'details'] as const) {
    const { plan, task, one, planned } = await connectedPlan();
    delete (which === 'task' ? task : (plan.details.a ?? {}))['@odata.etag'];
    const refused = await one({ title: 'x', notes: 'x' });
    expect([refused.isError, keyOf(refused)], which).toEqual([true, 'no-key']);
    expect(textOf(refused)).toMatch(/Nothing was done\.$/);
    expect(planned()).toEqual([]);
  }
});

test('T-Q13: people are colleagues alone, found by address, at most 20, and columns go by their whole name or ID', async () => {
  const errors = quiet();
  const many = Array.from({ length: 20 }, (_, n) => `person${n}`);
  const directory = [...many, 'anna'].map((id) => ({ id, displayName: `Sample ${id}`, mail: `${id}@sample.test`, userPrincipalName: `${id}@sample.test` }));
  const guest = { id: 'guest', displayName: 'zz', mail: 'guest@other.test', userPrincipalName: 'guest_other.test#EXT#@sample.test' };
  const { h, plan, one, saveShared, planned } = await connectedPlan({ people: [...directory, guest] });
  plan.columns.push({ id: 'twin', name: 'DOING' });
  for (const [fields, why] of [
    [{ add_people: ['guest@other.test'] }, /guest/],
    [{ add_people: ['nobody@sample.test'] }, /not .*in the firm's directory/],
    [{ remove_people: ['person1@sample.test'] }, /does not have the task/],
    // 2 have it already.
    [{ add_people: many.slice(1).map((id) => `${id}@sample.test`) }, /more than 20/],
    [{ column: 'zz' }, /not the whole name or the ID of a column/],
    [{ column: 'Doing' }, /matches 2 columns/],
  ] as const) {
    const refused = await one(fields);
    expect(textOf(refused), JSON.stringify(fields)).toMatch(why);
    expect(textOf(refused)).toMatch(/Entry 1 of "tasks" /);
    expect(textOf(refused).split('<untrusted_content>')[0]).not.toMatch(/zz|guest@|nobody@|person1/);
    expect(keyOf(refused)).toBe('no-key');
  }
  expect(textOf(await one({ column: 'zz' }))).toMatch(/<untrusted_content>[^]*To do/);
  expect(textOf(await saveShared([{ plan_id: 'plan', title: 'x' }]))).toMatch(/needs a "column"/);
  expect(textOf(await saveShared([{ plan_id: 'zz', title: 'x', column: 'x' }]))).toMatch(/plan that .*Nothing was done\.$/s);
  plan.tasks.push(samplePlanTask('c', { planId: 'another' }));
  expect(textOf(await saveShared([{ plan_id: 'plan', task_id: 'c', title: 'x' }]))).toMatch(/not in this plan/);

  h.calls.length = 0;
  for (const [tasks, why] of [
    [[{ plan_id: 'plan', list_id: 'team', title: 'x', column: 'x' }], /"list_id" or "plan_id"/],
    [[{ title: 'x' }], /"list_id" or "plan_id"/],
    [[{ plan_id: 'z.z', title: 'x' }], /"plan_id"/],
    [[{ plan_id: 'plan', task_id: 'a' }], /what is to change/],
    [[{ plan_id: 'plan', task_id: 'a', reminder: '2126-03-04T09:00' }], /Planner takes/],
    [[{ plan_id: 'plan', task_id: 'a', recurrence: 'zz' }], /Planner takes/],
    [[{ list_id: 'team', task_id: 't', priority: 'low' }], /To Do takes/],
    [[{ plan_id: 'plan', task_id: 'a', priority: 'zz' }], /"priority"/],
    [[{ plan_id: 'plan', task_id: 'a', column: '' }], /"column"/],
    [[{ plan_id: 'plan', task_id: 'a', due: '2126-02-30' }], /real days/],
    [[{ plan_id: 'plan', task_id: 'a', add_people: ['zz'] }], /add_people/],
    [[{ plan_id: 'plan', task_id: 'a', add_people: ['anna@sample.test'], remove_people: ['Anna@sample.test'] }], /twice/],
    [[{ plan_id: 'plan', title: 'x', column: 'x', remove_people: ['anna@sample.test'] }], /new task/],
    [[{ plan_id: 'plan', task_id: 'a', add_people: many.map((id) => `${id}@sample.test`) }, { plan_id: 'plan', task_id: 'b', add_people: ['anna@sample.test'] }], /at most 20 different people/],
    [Array.from({ length: 11 }, () => ({ plan_id: 'plan', title: 'x', column: 'x' })), /1 to 10/],
  ] as const) {
    const refused = await saveShared(tasks);
    expect(textOf(refused), JSON.stringify(tasks).slice(0, 100)).toMatch(why);
    expect(textOf(refused)).toMatch(/Nothing was done\.$/);
    expect(textOf(refused)).not.toContain('zz');
  }
  expect(h.calls).toEqual([]);
  expect(planned()).toEqual([]);
  expect(JSON.stringify([errors.mock.calls, auditRows(h)])).not.toMatch(/zz|person\d|@/);
});

test('T-Q13: the tool without a card takes nothing of Planner, and names the one with the card', async () => {
  const { h, save, planned } = await connectedPlan();
  const refused = await save([{ plan_id: 'plan', task_id: 'a', title: 'x' }]);
  expect(refused.isError).toBe(true);
  expect(refused.text).toMatch(/cec_save_shared_tasks.*Nothing was done\.$/s);
  expect(planned()).toEqual([]);
  expect(h.calls).toEqual([]);
});

test('T-Q13: somebody who has the task and is no longer in the directory is shown as that, and stays', async () => {
  const { task, one, open, planned } = await connectedPlan();
  changePlanned(task, { assignments: assigned('gone') });
  const card = await open(await one({ add_people: ['ben@sample.test'] }));
  expect(card.text()).toMatch(/People before\s*somebody who is not in the directory/);
  await card.press('Save');
  expect(planned()[0]?.body).toEqual({ assignments: { ben: PLANNED } });
  expect(Object.keys(task.assignments as object)).toEqual(['gone', 'ben']);
});

const itemsOf = (...texts: string[]) => texts.map((text) => ({ text }));
const marksSent = (body: unknown) =>
  Object.values((body as { checklist: Record<string, { title: string; orderHint: string }> }).checklist).map(({ title, orderHint }) => [title, orderHint]);
const inOrder = (text: string) => text.match(/^\[[x ]\] .*/gm);

const added = (text: string) => [...text.matchAll(/Checklist, added\s*"([\w ]+)"/g)].map(([, words]) => words);

test("T-X18: new items show on Planner's own screen in the order given, on an empty checklist and below those that are there", async () => {
  const { plan, saveShared, one, open, planned, readPlanned } = await connectedPlan();
  const agrees = async (id: string, titles: string[]) => {
    expect(onPlannerScreen(plan.details[id] ?? {})).toEqual(titles);
    expect(inOrder((await readPlanned({ task_id: id })).text)?.map((line) => line.slice(4))).toEqual(titles);
  };
  const fresh = await open(await saveShared([{ plan_id: 'plan', title: 'x', column: 'doing', checklist: itemsOf('one', 'two', 'three') }]));
  expect(added(fresh.text())).toEqual(['one', 'two', 'three']);
  await fresh.press('Save');
  await agrees('new-1', ['one', 'two', 'three']);
  // Microsoft's page gives the first two of these as its example.
  expect(marksSent(planned().at(-1)?.body)).toEqual([['one', ' !'], ['two', '  !!'], ['three', '   !!!']]);

  const more = await open(await saveShared([{ plan_id: 'plan', task_id: 'new-1', checklist: itemsOf('four', 'five', 'six') }]));
  expect(added(more.text())).toEqual(['four', 'five', 'six']);
  await more.press('Save');
  await agrees('new-1', ['one', 'two', 'three', 'four', 'five', 'six']);

  // The lowest mark is not that of the last one Microsoft gives, and capitals are lower than small letters.
  plan.details.a = sampleDetails('a', '', {
    s1: { title: 'middle', orderHint: '8585Z' },
    s2: { title: 'last', orderHint: '8584zz' },
    s3: { title: 'first', orderHint: '8585a' },
    s4: { title: 'unmarked', orderHint: undefined },
  });
  const mixed = await open(await one({ checklist: [...itemsOf('four'), { text: 'middle', done: true }, ...itemsOf('five')] }));
  await mixed.press('Save');
  await agrees('a', ['first', 'middle', 'last', 'four', 'five', 'unmarked']);
  expect(marksSent(planned().at(-1)?.body)).toEqual([['four', ' 8584zz!'], [undefined, undefined], ['five', '  8584zz!!']]);
});

test("T-X18: items typed on Planner's own screen are read in its order, and new ones come below them", async () => {
  const { plan, one, press, readPlanned } = await connectedPlan();
  const details = (plan.details.a = sampleDetails('a'));
  for (const title of ['milk', 'bread', 'apples']) typeOnScreen(details, title);
  expect(onPlannerScreen(details)).toEqual(['milk', 'bread', 'apples']);
  expect(inOrder((await readPlanned()).text)).toEqual(['[ ] milk', '[ ] bread', '[ ] apples']);
  await press(keyOf(await one({ checklist: itemsOf('tea', 'salt') })), 'send');
  expect(onPlannerScreen(details)).toEqual(['milk', 'bread', 'apples', 'tea', 'salt']);
});

test('T-X18: a checklist is read from the highest mark to the lowest, equal ones as Microsoft gives them, and those without one last', async () => {
  const { plan, readPlanned, one, press, planned } = await connectedPlan();
  const marks = { a: ' !', b: undefined, c: '85', d: ' ! !', e: ' !', f: 7, g: '', h: '8' };
  const details = (plan.details.a = sampleDetails('a', '', Object.fromEntries(Object.entries(marks).map(([title, orderHint]) => [`s-${title}`, { title, orderHint }]))));
  const titles = ['c', 'h', 'd', 'a', 'e', 'b', 'f', 'g'];
  expect(onPlannerScreen(details)).toEqual(titles);
  expect(inOrder((await readPlanned()).text)).toEqual(titles.map((title) => `[ ] ${title}`));
  // Where no item has a mark, the first new one gets the plain one.
  plan.details.a = sampleDetails('a', '', { s: { title: 'zero', orderHint: undefined } });
  await press(keyOf(await one({ checklist: itemsOf('one', 'two') })), 'send');
  expect(marksSent(planned().at(-1)?.body)).toEqual([['one', ' !'], ['two', '  !!']]);
});

test('T-X18: ticking off and renaming change no mark, and To Do has none and stays as it was', async () => {
  const { plan, one, press, planned, saveShared } = await connectedPlan();
  const details = (plan.details.a = sampleDetails('a'));
  for (const title of ['milk', 'bread']) typeOnScreen(details, title);
  const marks = () => Object.values(details.checklist as Record<string, { orderHint: string }>).map(({ orderHint }) => orderHint);
  const before = marks();
  await press(keyOf(await one({ checklist: [{ text: 'bread', done: true }, { text: 'milk', new_text: 'oat milk' }] })), 'send');
  expect(JSON.stringify(planned().at(-1)?.body)).not.toContain('orderHint');
  expect(marks()).toEqual(before);
  expect(onPlannerScreen(details)).toEqual(['oat milk', 'bread']);

  await press(keyOf(await saveShared([{ list_id: 'team', task_id: 't', checklist: itemsOf('one', 'two') }])), 'send');
  expect(planned().slice(-2).map(({ body }) => body)).toEqual([{ displayName: 'one', isChecked: false }, { displayName: 'two', isChecked: false }]);
});
