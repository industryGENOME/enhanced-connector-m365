import { afterEach, expect, test, vi } from 'vitest';
import type { OutboundCall } from '../helpers.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { changeTask, connectedTasks, inUtc, sampleList, sampleTask, startOf, WEEKLY } from '../sample-tasks.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const quiet = () => vi.spyOn(console, 'error').mockImplementation(() => undefined);
const scopesOf = (calls: OutboundCall[]) =>
  new Set(calls.filter(({ url }) => url.includes('/oauth2/v2.0/token')).map(({ body }) => new URLSearchParams(body).get('scope')));
const TEN = Array.from({ length: 10 }, (_, index) => index + 1);
const ZONE = 'America/New_York';
const text = (content: string) => ({ content, contentType: 'text' });

test('P5-1: lists and open tasks are given wrapped, the earliest due first, and each says where it is', async () => {
  const { h, list, asked } = await connectedTasks([
    sampleList('own', { displayName: 'Errands', wellknownListName: 'defaultList' }, [
      sampleTask('late', { dueDateTime: inUtc('2126-05-01T00:00') }),
      sampleTask('none', { title: 'Buy paper', body: text('for the printer') }),
      sampleTask('done', { status: 'completed' }),
    ]),
    sampleList('team', { displayName: 'Team', isShared: true }, [
      sampleTask('early', { dueDateTime: inUtc('2126-03-04T00:00'), importance: 'high', recurrence: WEEKLY, isReminderOn: true, reminderDateTime: inUtc('2126-03-04T14:00') }),
    ]),
    sampleList('theirs', { isOwner: false, isShared: true }),
    sampleList('unclear', { isShared: undefined }),
    sampleList('flagged', { wellknownListName: 'flaggedEmails' }),
  ]);
  const all = await list({ time_zone: ZONE });
  expect(all.isError).toBe(false);
  expect(ownPart(all.text)).toMatch(/^3 open tasks and 5 lists in To Do of "work"/);
  const blocks = wrapped(all.text).split('\n\n');
  expect(blocks.slice(0, 5).map((block) => block.split('\n').slice(0, 2))).toEqual([
    ['List 1: Team', 'Shared: yes, with others'],
    ['List 2: Errands', 'Shared: no'],
    ['List 3: Sample theirs', 'Shared: yes, it belongs to somebody else'],
    ['List 4: Sample unclear', 'Shared: not known, so it counts as shared'],
    ['List 5: Sample flagged', 'Shared: no'],
  ]);
  expect(blocks[4]).toContain('flagged emails');
  expect(blocks[5]?.split('\n')).toEqual([
    'Task 1: Sample early',
    'In list 1: Team',
    'Due: Mon 2126-03-04',
    'Reminder: 2126-03-04T09:00 (America/New_York)',
    'Importance: high',
    'Repeats: every week on Monday, from 2126-03-04 with no end',
    'Task ID: early',
  ]);
  expect(blocks.slice(6).map((block) => block.split('\n')[0])).toEqual(['Task 2: Sample late', 'Task 3: Buy paper']);
  expect(blocks[7]).toContain('Notes: yes');
  expect(wrapped(all.text)).not.toContain('Sample done');

  expect(wrapped((await list({ include_done: true })).text)).toMatch(/Sample done\nIn list \d: Errands\nStatus: done/);
  expect(wrapped((await list({ words: 'PRINTER' })).text)).toContain('Buy paper');
  expect(wrapped((await list({ words: 'printer' })).text)).not.toContain('Task 2');
  expect(wrapped((await list({ due_from: '2126-03-04', due_to: '2126-04-30' })).text).match(/^Task \d.*/gm)).toEqual(['Task 1: Sample early']);
  const one = wrapped((await list({ list_id: 'own' })).text);
  expect([one.match(/^List \d.*/gm), one.match(/^Task \d.*/gm)]).toEqual([['List 1: Errands'], ['Task 1: Sample late', 'Task 2: Buy paper']]);

  expect(asked().every(({ method }) => method === 'GET')).toBe(true);
  expect([...scopesOf(h.calls)]).toEqual(['https://graph.microsoft.com/Tasks.ReadWrite https://graph.microsoft.com/Tasks.ReadWrite.Shared offline_access']);
  expect(auditRows(h).find(({ tool }) => tool === 'cec_list_tasks')).toMatchObject({ outcome: 'done', itemIds: ['early', 'late', 'none'] });
  expect(JSON.stringify(auditRows(h))).not.toMatch(/Errands|paper|printer/i);
});

test('P5-1: more than 50 tasks, more than one page and a filter that Microsoft does not take are handled, and said', async () => {
  const many = (count: number) => Array.from({ length: count }, (_, index) => sampleTask(`t${index}`, { status: index < 5 ? 'completed' : 'notStarted' }));
  for (const takesFilter of [true, false]) {
    const { h, list } = await connectedTasks([sampleList('own', {}, many(75)), ...TEN.map((n) => sampleList(`more${n}`, {}, [sampleTask(`x${n}`)]))], { perPage: 20, takesFilter });
    const { text: given, isError } = await list();
    expect(isError).toBe(false);
    expect(wrapped(given).match(/^Task ID: /gm)).toHaveLength(50);
    expect(wrapped(given)).not.toContain('Status: done');
    expect(ownPart(given)).toContain('80 were found');
    expect(h.limit.refused).toBe(0);
    expect(Math.max(...h.limit.most.values())).toBeLessThanOrEqual(3);
  }
  // Far more than one call goes through.
  const { list, asked } = await connectedTasks([sampleList('own', {}, many(3000))], { perPage: 10 });
  expect(ownPart((await list({ words: 'zz' })).text)).toContain('some may be missing');
  expect(asked().length).toBeLessThan(110);
  // Long names stay within the size of one answer, and what is left out is said.
  const long = 'n'.repeat(255);
  const id = (n: number) => `${'i'.repeat(150)}${n}`;
  const big = await connectedTasks(Array.from({ length: 50 }, (_, n) => sampleList(id(n), { displayName: long }, [sampleTask(id(n), { title: long })])));
  const answer = (await big.list()).text;
  expect(answer.length).toBeLessThan(22_000);
  expect(ownPart(answer)).toMatch(/40 were found.*lists are not given.*some may be missing/s);
});

test('P5-1: one task is read with its notes and checklist, page code as plain text, and a long one in parts', async () => {
  const steps = { a: [{ id: 's1', displayName: 'first\nstep', isChecked: true }, { id: 's2', displayName: 'second', isChecked: false }] };
  const task = sampleTask('a', {
    status: 'inProgress',
    dueDateTime: inUtc('2126-03-04T05:00'),
    startDateTime: inUtc('2126-03-01T00:00'),
    recurrence: WEEKLY,
    hasAttachments: true,
    body: { contentType: 'html', content: '<p>one<script>zz</script></p><p>two</p>' },
  });
  const { h, read } = await connectedTasks([sampleList('own', {}, [task, sampleTask('long', { body: text('n'.repeat(30_000)) })], steps)]);
  const { text: given } = await read();
  expect(wrapped(given).split('\n')).toEqual([
    'Task: Sample a',
    'In list: Sample own',
    'Shared: no',
    'Status: in progress',
    'Due: Mon 2126-03-04',
    'Start: Fri 2126-03-01',
    'Reminder: none',
    'Importance: normal',
    'Repeats: every week on Monday, from 2126-03-04 with no end',
    'Files: yes, and they are not read here',
    'Task ID: a',
    'List ID: own',
    'Text:',
    'Checklist:',
    '[x] first step',
    '[ ] second',
    '',
    'Notes:',
    'one',
    'two',
  ]);
  expect(ownPart((await read({ task_id: 'long' })).text)).toContain('Part 1 of 2');
  expect(wrapped((await read({ task_id: 'long', part: 2 })).text)).toContain('nnn');
  expect((await read({ task_id: 'long', part: 3 })).text).toContain('only 2 parts');
  expect((await read({ task_id: 'zz' })).text).toMatch(/no task with this ID in this list.*Nothing was done\.$/s);
  expect((await read({ list_id: 'zz' })).text).not.toContain('zz');
  expect(JSON.stringify(auditRows(h))).not.toMatch(/first|second|Sample/);
});

test('T-Q11: 10 own tasks are added, changed and ticked off in one call, at no more than 3 requests at once', async () => {
  const { h, lists, save, changes } = await connectedTasks([sampleList('own')]);
  const added = await save(
    TEN.map((n) => ({ list_id: 'own', title: `new ${n}`, notes: 'line\nline', due: '2126-03-04', start: '2126-03-01', reminder: '2126-03-04T09:30', importance: 'high', checklist: [{ text: 'one' }, { text: 'two', done: true }] })),
    { time_zone: ZONE },
  );
  expect(added.isError, added.text).toBe(false);
  expect(ownPart(added.text)).toMatch(/10 tasks saved/);
  expect(ownPart(added.text)).not.toContain('does not show');
  expect(wrapped(added.text)).toMatch(/^1\. new 1\nState: saved\nTask ID: new-1\nList ID: own/);
  expect(lists[0]?.tasks).toHaveLength(10);
  expect(changes().slice(0, 3)).toEqual([
    {
      what: 'POST own/tasks',
      body: {
        title: 'new 1',
        body: text('line\nline'),
        dueDateTime: { dateTime: '2126-03-04T00:00:00', timeZone: ZONE },
        startDateTime: { dateTime: '2126-03-01T00:00:00', timeZone: ZONE },
        isReminderOn: true,
        reminderDateTime: { dateTime: '2126-03-04T09:30:00', timeZone: ZONE },
        importance: 'high',
      },
    },
    { what: 'POST own/tasks/new-1/checklistItems', body: { displayName: 'one', isChecked: false } },
    { what: 'POST own/tasks/new-1/checklistItems', body: { displayName: 'two', isChecked: true } },
  ]);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_save_tasks', outcome: 'done', approval: 'none', itemIds: TEN.map((n) => `new-${n}`) });

  h.calls.length = 0;
  const changed = await save(
    TEN.map((n) => ({ list_id: 'own', task_id: `new-${n}`, title: `other ${n}`, notes: '', due: '', reminder: '', importance: 'low', checklist: [{ text: 'one', done: true }, { text: 'two', new_text: 'three' }, { text: 'four' }] })),
  );
  expect(changed.isError, changed.text).toBe(false);
  expect(changes().slice(0, 4)).toEqual([
    { what: 'PATCH own/tasks/new-1', body: { title: 'other 1', body: text(''), dueDateTime: null, isReminderOn: false, importance: 'low' } },
    { what: 'PATCH own/tasks/new-1/checklistItems/step-1', body: { isChecked: true } },
    { what: 'PATCH own/tasks/new-1/checklistItems/step-2', body: { displayName: 'three' } },
    { what: 'POST own/tasks/new-1/checklistItems', body: { displayName: 'four', isChecked: false } },
  ]);
  expect(h.calls.find(({ method }) => method === 'PATCH')?.headers.get('if-match')).toBe('W/"new-1-2"');

  h.calls.length = 0;
  const ticked = await save(TEN.map((n) => ({ list_id: 'own', task_id: `new-${n}`, done: true })));
  expect(ticked.isError, ticked.text).toBe(false);
  expect(changes()).toEqual(TEN.map((n) => ({ what: `PATCH own/tasks/new-${n}`, body: { status: 'completed' } })));
  expect(lists[0]?.tasks.every(({ status }) => status === 'completed')).toBe(true);
  expect(h.limit.refused).toBe(0);
  expect(Math.max(...h.limit.most.values())).toBeLessThanOrEqual(3);
  expect(JSON.stringify(auditRows(h))).not.toMatch(/other|three|line/);
});

test('T-Q11: 11 tasks, and arguments that are not right, are refused before Microsoft is asked', async () => {
  const { h, save, list, read } = await connectedTasks([sampleList('own', {}, [sampleTask('a')])]);
  const eleven = await save([...TEN, 11].map((n) => ({ list_id: 'own', title: `zz ${n}` })));
  expect(eleven).toEqual({ isError: true, text: expect.stringMatching(/1 to 10.*Nothing was done\.$/s) });
  const zone = { time_zone: ZONE };
  for (const [tasks, args] of [
    [[], {}],
    ['zz', {}],
    [[7], {}],
    [[{ title: 'zz' }], {}],
    [[{ list_id: '../zz', title: 'x' }], {}],
    [[{ list_id: 'own' }], {}],
    [[{ list_id: 'own', task_id: 'a' }], {}],
    [[{ list_id: 'own', task_id: 'a/../zz.', done: true }], {}],
    [[{ list_id: 'own', title: '' }], {}],
    [[{ list_id: 'own', title: 'zz\nzz' }], {}],
    [[{ list_id: 'own', title: 'x', zz: 1 }], {}],
    [[{ list_id: 'own', title: 'x', recurrence: 'zz' }], {}],
    [[{ list_id: 'own', title: 'x', notes: 'z'.repeat(20_001) }], {}],
    [[{ list_id: 'own', title: 'x', due: '2126-03-04' }], {}],
    [[{ list_id: 'own', title: 'x', due: '2126-02-30' }], zone],
    [[{ list_id: 'own', title: 'x', due: '2126-03-04T00:00' }], zone],
    [[{ list_id: 'own', title: 'x', due: '2126-03-04' }], { time_zone: 'zz' }],
    // The clocks go forward over it.
    [[{ list_id: 'own', title: 'x', reminder: '2026-03-08T02:30' }], zone],
    [[{ list_id: 'own', title: 'x', reminder: '2126-03-04' }], zone],
    [[{ list_id: 'own', title: 'x', importance: 'zz' }], {}],
    [[{ list_id: 'own', title: 'x', done: 'zz' }], {}],
    [[{ list_id: 'own', title: 'x', checklist: [] }], {}],
    [[{ list_id: 'own', title: 'x', checklist: ['zz'] }], {}],
    [[{ list_id: 'own', title: 'x', checklist: [{ text: 'zz', new_text: 'x' }] }], {}],
    [[{ list_id: 'own', title: 'x', checklist: [{ text: 'zz' }, { text: 'zz' }] }], {}],
    [[{ list_id: 'own', task_id: 'a', done: true }, { list_id: 'own', task_id: 'a', title: 'zz' }], {}],
    [[{ list_id: 'own', title: 'x' }], { zz: 1 }],
  ] as const) {
    const given = await save(tasks, args);
    expect(given.isError, JSON.stringify(tasks).slice(0, 200)).toBe(true);
    expect(given.text).toMatch(/Nothing was done\.$/);
    expect(given.text).not.toContain('zz');
  }
  for (const args of [{ zz: 1 }, { list_id: 'z.z' }, { words: '  ' }, { due_from: 'zz' }, { due_from: '2126-03-05', due_to: '2126-03-04' }, { count: 51 }, { include_done: 'zz' }, { time_zone: 'zz' }]) {
    expect((await list(args)).isError, JSON.stringify(args)).toBe(true);
  }
  for (const args of [{ task_id: 'z.z' }, { list_id: 7 }, { part: 0 }, { zz: 1 }]) expect((await read(args)).isError, JSON.stringify(args)).toBe(true);
  expect((await list({ alias: 'personal' })).text).toContain('work accounts only');
  expect(h.calls).toEqual([]);
});

test('T-Q11: a repeating task keeps its repeats, whatever is changed or ticked off', async () => {
  const { lists, save, changes } = await connectedTasks([
    sampleList('own', {}, [sampleTask('a', { recurrence: WEEKLY, dueDateTime: inUtc('2126-03-04T00:00') }), sampleTask('b', { recurrence: WEEKLY, dueDateTime: inUtc('2126-03-04T00:00') })]),
  ]);
  const changed = await save([{ list_id: 'own', task_id: 'a', title: 'other', due: '2126-03-11', notes: 'x' }, { list_id: 'own', task_id: 'b', done: true }], { time_zone: ZONE });
  expect(changed.isError, changed.text).toBe(false);
  expect(changed.text).not.toContain('does not show');
  const all = lists[0]?.tasks ?? [];
  expect(all.find(({ id }) => id === 'a')?.recurrence).toEqual(WEEKLY);
  expect(all.find(({ id }) => id === 'b-next')?.recurrence).toEqual(WEEKLY);
  // Without a day it could not repeat any more.
  const emptied = await save([{ list_id: 'own', task_id: 'a', due: '' }]);
  expect(emptied.text).toMatch(/Entry 1 .*repeats.*Nothing was done\.$/s);
  expect(changes()).toHaveLength(2);
  expect(JSON.stringify(changes())).not.toContain('recurrence');
});

test('T-Q11: repeats that Microsoft does not give back after the change are told', async () => {
  const task = sampleTask('a', { recurrence: WEEKLY });
  const { save } = await connectedTasks([sampleList('own', {}, [task])], {
    graph: ({ method }) => (method === 'PATCH' ? Response.json({ ...task, title: 'other', recurrence: null }) : undefined),
  });
  expect(ownPart((await save([{ list_id: 'own', task_id: 'a', title: 'other' }])).text)).toMatch(/does not show entry 1 as asked/);
});

test('T-Q11: a day stays the same day in every time zone, however Microsoft keeps it', async () => {
  const zones = [...Intl.supportedValuesOf('timeZone').filter((zone) => zone.includes('/')), 'UTC'];
  expect(zones.length).toBeGreaterThan(300);
  // Around both changes of the clocks, and the ends of a year.
  const days = ['2026-01-01', '2026-03-29', '2026-04-24', '2026-07-01', '2026-09-06', '2026-10-25', '2026-12-31'];
  const { lists, list, h } = await connectedTasks([sampleList('own')]);
  const own = lists[0];
  if (!own) throw new Error('no list');
  for (const zone of zones) {
    h.calls.length = 0;
    // Midnight there, and midnight UTC.
    own.tasks = days.flatMap((day) => [startOf(day, zone), `${day}T00:00`].map((at, index) => sampleTask(`${day}-${index}`, { dueDateTime: inUtc(at) })));
    const given = wrapped((await list({ time_zone: zone })).text);
    expect(given.match(/(?<=Due: ... )\S+/g), zone).toEqual(days.flatMap((day) => [day, day]));
  }
});

test('T-Q11: a day that is saved goes and comes back as the same day, and without a zone the nearest midnight counts', async () => {
  for (const keeps of ['day', 'moment'] as const) {
    for (const zone of ['Pacific/Pago_Pago', 'Pacific/Honolulu', ZONE, 'UTC', 'Europe/Berlin', 'Asia/Kolkata', 'Asia/Tokyo', 'Pacific/Auckland', 'Pacific/Kiritimati']) {
      const { save, read, changes } = await connectedTasks([sampleList('own')], { keeps });
      const due = '2126-07-04';
      const saved = await save([{ list_id: 'own', title: 'x', due, reminder: '2126-07-03T23:30' }], { time_zone: zone });
      expect(saved.isError, saved.text).toBe(false);
      expect(saved.text, `${keeps} ${zone}`).not.toContain('does not show');
      expect(changes()[0]?.body.dueDateTime).toEqual({ dateTime: `${due}T00:00:00`, timeZone: zone });
      const given = (await read({ task_id: 'new-1', time_zone: zone })).text;
      expect(given).toContain('Due: Thu 2126-07-04');
      expect(given).toContain(`Reminder: 2126-07-03T23:30 (${zone})`);
      // The same again is nothing to change.
      expect((await save([{ list_id: 'own', task_id: 'new-1', due }], { time_zone: zone })).text).toContain('like that already');
      if (!['Pacific/Pago_Pago', 'Pacific/Kiritimati'].includes(zone)) expect((await read({ task_id: 'new-1' })).text).toContain('Due: Thu 2126-07-04');
    }
  }
});

test('P5-2: a task of the list for flagged emails can only be ticked off', async () => {
  for (const wellknownListName of ['flaggedEmails', 'unknownFutureValue', undefined]) {
    const { save, changes } = await connectedTasks([sampleList('own', { wellknownListName }, [sampleTask('a')])]);
    for (const task of [{ title: 'x' }, { task_id: 'a', title: 'x' }, { task_id: 'a', done: true, notes: 'x' }, { task_id: 'a', checklist: [{ text: 'x' }] }]) {
      expect((await save([{ list_id: 'own', ...task }])).text).toMatch(/Entry 1 .*only be ticked off.*Nothing was done\.$/s);
    }
    expect(changes()).toEqual([]);
    expect((await save([{ list_id: 'own', task_id: 'a', done: true }])).isError).toBe(false);
    expect(changes()).toEqual([{ what: 'PATCH own/tasks/a', body: { status: 'completed' } }]);
  }
});

test('P5-2: it ends at the first that fails, says which were done, and tries nothing again', async () => {
  const errors = quiet();
  for (const [status, state, isUnsure] of [
    [429, 'Microsoft was busy', false],
    [400, 'Microsoft refused it', false],
    [412, 'it was changed in the meantime', false],
    [503, 'Microsoft did not say whether it was done', true],
  ] as const) {
    const { h, save, changes } = await connectedTasks([sampleList('own', {}, [sampleTask('a'), sampleTask('b'), sampleTask('c')])], {
      graph: ({ method, url }) => (method === 'PATCH' && url.endsWith('/tasks/b') ? Response.json({ error: { message: 'zz' } }, { status }) : undefined),
    });
    const { text: given, isError } = await save(['a', 'b', 'c'].map((id) => ({ list_id: 'own', task_id: id, title: 'other' })));
    expect(isError).toBe(true);
    expect(ownPart(given)).toMatch(/1 of 3 tasks is saved\..*Nothing is tried again by itself\./s);
    expect(ownPart(given)?.includes('Look at'), String(status)).toBe(isUnsure);
    expect(wrapped(given).match(/(?<=State: ).*/g)).toEqual(['saved', state, 'not begun']);
    expect(changes()).toHaveLength(2);
    expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'failed' });
  }
  // The first one: nothing was done at all, and that is certain.
  const first = await connectedTasks([sampleList('own', {}, [sampleTask('a')])], {
    graph: ({ method }) => (method === 'PATCH' ? Response.json({}, { status: 429 }) : undefined),
  });
  expect((await first.save([{ list_id: 'own', task_id: 'a', title: 'other' }])).text).toMatch(/Microsoft was busy.*Nothing was done/);
  expect(first.changes()).toHaveLength(1);
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/zz|other|Sample/);
});

test('P5-2: a checklist that fails after its task is told as that, and one that cannot be told apart is refused', async () => {
  quiet();
  const { save, changes } = await connectedTasks([sampleList('own')], {
    graph: ({ method, url }) => (method === 'POST' && url.includes('/checklistItems') ? Response.json({}, { status: 400 }) : undefined),
  });
  const { text: given, isError } = await save([{ list_id: 'own', title: 'x', checklist: [{ text: 'one' }, { text: 'two' }] }, { list_id: 'own', title: 'y' }]);
  expect(isError).toBe(true);
  expect(wrapped(given)).toMatch(/State: the task is there, without all of its checklist: Microsoft refused it\nTask ID: new-1/);
  expect(wrapped(given)).toContain('State: not begun');
  expect(ownPart(given)).not.toContain('Nothing was done');
  expect(changes()).toHaveLength(2);

  const same = { displayName: 'same', isChecked: false };
  const twice = await connectedTasks([sampleList('own', {}, [sampleTask('a')], { a: [{ id: 's1', ...same }, { id: 's2', ...same }] })]);
  expect((await twice.save([{ list_id: 'own', task_id: 'a', checklist: [{ text: 'same', done: true }] }])).text).toMatch(/Entry 1 .*more than one.*Nothing was done\.$/s);
  expect((await twice.save([{ list_id: 'own', task_id: 'a', checklist: [{ text: 'none', new_text: 'x' }] }])).text).toMatch(/Entry 1 .*not in the checklist.*Nothing was done\.$/s);
  expect(twice.changes()).toEqual([]);
});

test('P5-2: a task that is changed between the look and the change is not overwritten', async () => {
  quiet();
  const task = sampleTask('a');
  const { save } = await connectedTasks([sampleList('own', {}, [task])], {
    graph: ({ method }) => {
      if (method === 'PATCH') changeTask(task, { title: 'theirs' });
      return undefined;
    },
  });
  expect((await save([{ list_id: 'own', task_id: 'a', title: 'ours' }])).text).toMatch(/changed in the meantime.*Nothing was done/s);
  expect(task.title).toBe('theirs');
});
