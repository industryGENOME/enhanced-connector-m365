import { afterEach, expect, test, vi } from 'vitest';
import { keyOf, textOf } from '../sample-card.js';
import { ownPart } from '../sample-reading.js';
import { changeTask, connectedTasks, inUtc, sampleList, sampleTask, WEEKLY } from '../sample-tasks.js';
import { auditRows, callTool } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const quiet = () => vi.spyOn(console, 'error').mockImplementation(() => undefined);
const SHARED = [{ isShared: true }, { isOwner: false }, { isOwner: false, isShared: true }, { isShared: undefined }, { isOwner: undefined }, { isShared: null, isOwner: null }, { isShared: 'false' }];
const team = (...tasks: Record<string, unknown>[]) => sampleList('team', { isShared: true }, tasks);

test('T-Q12: a list that is shared, that belongs to somebody else, or of which Microsoft does not say it, is refused without the card', async () => {
  const errors = quiet();
  for (const fields of SHARED) {
    const { h, save, changes } = await connectedTasks([sampleList('own', {}, [sampleTask('b')]), sampleList('team', { displayName: 'zz', ...fields }, [sampleTask('a')])]);
    for (const task of [{ title: 'x' }, { task_id: 'a', done: true }]) {
      const { text, isError } = await save([{ list_id: 'own', task_id: 'b', done: true }, { list_id: 'team', ...task }]);
      expect(isError, JSON.stringify(fields)).toBe(true);
      expect(text).toMatch(/Entry 2 .*shared.*cec_save_shared_tasks.*approves on a page of this connector.*Nothing was done\.$/s);
      expect(text).not.toContain('zz');
    }
    expect(changes(), JSON.stringify(fields)).toEqual([]);
    expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'refused-input' });
  }
  expect(errors).not.toHaveBeenCalled();
});

test('T-Q12: a list that was shared a moment before the change is refused too, and what was done by then is told', async () => {
  const errors = quiet();
  for (const [looks, done] of [[1, 0], [2, 1]] as const) {
    let seen = 0;
    const own = sampleList('own', {}, [sampleTask('a'), sampleTask('b')]);
    const { save, changes } = await connectedTasks([own], {
      graph: ({ method, url }) => {
        // It is looked at once at first, and then before each change.
        if (method === 'GET' && url.endsWith('/lists/own') && (seen += 1) > looks) own.list.isShared = true;
        return undefined;
      },
    });
    const { text, isError } = await save(['a', 'b'].map((id) => ({ list_id: 'own', task_id: id, title: 'other' })));
    expect(isError).toBe(true);
    expect(text).toMatch(/shared.*cec_save_shared_tasks/s);
    expect(ownPart(text)?.includes('Nothing was done'), String(looks)).toBe(done === 0);
    expect(changes()).toHaveLength(done);
  }
  expect(JSON.stringify(errors.mock.calls)).toContain('shared');
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/other|Sample/);
});

test('T-Q12: the card shows old and new, the list and who sees it, and only the press saves it', async () => {
  const task = sampleTask('a', { body: { contentType: 'html', content: '<p>old <b>note</b></p>' }, dueDateTime: inUtc('2126-03-04T00:00'), recurrence: WEEKLY });
  const list = team(task);
  list.steps.a = [{ id: 's1', displayName: 'step', isChecked: false }];
  const { h, saveShared, open, changes } = await connectedTasks([list]);
  const prepared = await saveShared(
    [{ list_id: 'team', task_id: 'a', title: 'new title', notes: 'new note', due: '2126-03-05', reminder: '2126-03-05T09:30', importance: 'high', done: true, checklist: [{ text: 'step', done: true }, { text: 'more' }] }],
    { time_zone: 'America/New_York' },
  );
  expect(textOf(prepared)).toMatch(/A card is waiting.*Nothing was done yet/s);
  expect(textOf(prepared)).not.toMatch(/title|note|step/);
  const card = await open(prepared);
  expect(card.text()).toMatch(/^Save this task\?/);
  for (const line of [
    /Task\s*"Sample a"/,
    /List\s*"Sample team"/,
    /Who sees it\s*everybody whom the list is shared with/,
    /Title before\s*"Sample a"\s*Title after\s*"new title"/,
    /Due before\s*Mon 2126-03-04\s*Due after\s*Tue 2126-03-05/,
    /Reminder before\s*none\s*Reminder after\s*Tue, Mar 5, 2126, 9:30\sAM, America\/New_York/,
    /Importance before\s*normal\s*Importance after\s*high/,
    /Status before\s*open\s*Status after\s*done/,
    /Repeats\s*every week on Monday, from 2126-03-04 with no end/,
    /Checklist, "step" before\s*open\s*Checklist, "step" after\s*done/,
    /Checklist, added\s*"more"/,
    /Notes before\s*old note/,
    /Notes after\s*new note/,
  ]) {
    expect(card.text()).toMatch(line);
  }
  expect(card.live()).toEqual(['Save', "Don't"]);
  expect(changes()).toEqual([]);
  await card.press('Save');
  expect(changes().map(({ what }) => what)).toEqual(['PATCH team/tasks/a', 'PATCH team/tasks/a/checklistItems/s1', 'POST team/tasks/a/checklistItems']);
  expect(JSON.stringify(changes())).not.toContain('recurrence');
  expect(h.calls.find(({ method }) => method === 'PATCH')?.headers.get('if-match')).toBe('W/"a-1"');
  expect(card.text()).toMatch(/^Task saved, /);
  expect(card.told).toEqual([expect.stringMatching(/^The person pressed Save on the card\. /)]);
  expect(card.told[0]).not.toMatch(/title|note|step|Sample/);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_card_press', outcome: 'done', approval: 'card', itemIds: ['a'] });
  expect(JSON.stringify(auditRows(h))).not.toMatch(/title|note|step|Sample/);
});

test('T-Q12: several tasks are on one card, a new one shows all it has, and its end says how many', async () => {
  const { lists, saveShared, open } = await connectedTasks([team(sampleTask('a')), sampleList('theirs', { isOwner: false, isShared: true })]);
  const card = await open(await saveShared([{ list_id: 'team', task_id: 'a', done: true }, { list_id: 'theirs', title: 'brand new', notes: 'words' }, { list_id: 'team', title: 'x' }, { list_id: 'team', title: 'y' }]));
  expect(card.text()).toMatch(/^Save these 4 tasks\?/);
  expect(card.text()).toMatch(/2\. New task\s*"brand new"\s*2\. List\s*"Sample theirs"\s*2\. Who sees it\s*somebody else, whose list it is/);
  expect(card.text()).toMatch(/2\. Notes\s*words/);
  await card.press('Save');
  expect(card.text()).toMatch(/^4 tasks saved, /);
  expect(lists.map(({ tasks }) => tasks.length)).toEqual([3, 1]);
});

test("T-Q12: Don't, a card left alone, and anything that changed since the card save nothing", async () => {
  quiet();
  const list = team(sampleTask('a'));
  list.steps.a = [{ id: 's1', displayName: 'step', isChecked: false }];
  const { h, saveShared, open, changes } = await connectedTasks([list]);
  const ask = async (title: string) => open(await saveShared([{ list_id: 'team', task_id: 'a', title, checklist: [{ text: 'step', done: true }] }]));
  const kept = await ask('one');
  await kept.press("Don't");
  expect(kept.text()).toMatch(/^Nothing was changed, /);
  const task = list.tasks[0] ?? {};
  for (const [index, change] of [
    () => changeTask(task, { title: 'theirs' }),
    () => changeTask(task, { importance: 'low' }),
    () => (list.list.isOwner = false),
    () => (list.list.displayName = 'Another'),
    () => ((list.steps.a?.[0] ?? {}).displayName = 'STEP'),
  ].entries()) {
    const late = await ask(`try ${index}`);
    change();
    await late.press('Save');
    expect(late.text(), String(index)).toMatch(/^Nothing was changed, /);
    if (index < 4) expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'refused-code' });
  }
  expect(changes()).toEqual([]);
});

test('T-Q12: 11 tasks, and a flagged email in a shared list, are refused, on the page as on the card', async () => {
  const { h, token, saveShared, changes } = await connectedTasks([sampleList('team', { isShared: true, wellknownListName: 'flaggedEmails' }, [sampleTask('a')])]);
  const one = { list_id: 'team', task_id: 'a', title: 'x' };
  const eleven = await saveShared(Array.from({ length: 11 }, () => ({ list_id: 'team', title: 'x' })));
  expect([eleven.isError, keyOf(eleven)]).toEqual([true, 'no-key']);
  expect(h.calls).toEqual([]);
  expect(textOf(await saveShared([one]))).toMatch(/only be ticked off.*Nothing was done\.$/s);
  expect((await callTool(h, token, 'cec_save_shared_tasks', { alias: 'work', tasks: [one] })).text).toMatch(/only be ticked off.*Nothing was done\.$/s);
  expect(changes()).toEqual([]);
});

test('T-Q12: hostile words are text on the card, and a press that ends early says which tasks were saved', async () => {
  const errors = quiet();
  const code = '<img src=x onerror=alert(1)>"\u202e';
  const { h, saveShared, open } = await connectedTasks([sampleList('team', { isShared: true, displayName: code }, [sampleTask('a', { title: code, body: { contentType: 'text', content: code } }), sampleTask('b')])], {
    graph: ({ method, url }) => (method === 'PATCH' && url.endsWith('/tasks/b') ? Response.json({}, { status: 503 }) : undefined),
  });
  const card = await open(await saveShared([{ list_id: 'team', task_id: 'a', title: 'x', notes: 'y' }, { list_id: 'team', task_id: 'b', title: 'x' }]));
  expect(card.text()).toContain('<img src=x onerror=alert(1)>\\"[U+202E]');
  expect(card.main.all('img')).toEqual([]);
  await card.press('Save');
  expect(card.text()).toMatch(/^Not finished, .*1 of 2 tasks is saved.*State: saved.*State: Microsoft did not say whether it was done/s);
  expect(card.told[0]).toContain('1 of 2 tasks is saved');
  expect(card.told[0]).not.toMatch(/img|Sample/);
  expect(JSON.stringify([errors.mock.calls, auditRows(h)])).not.toMatch(/img|Sample/);
});
