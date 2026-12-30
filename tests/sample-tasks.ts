import { clockIn, instantOf } from '../src/microsoft/create-event.js';
import { GRAPH, type HarnessOptions, type OutboundCall } from './helpers.js';
import { callCard, cardOf, cardPage, openCard, type Answer, type CallTool } from './sample-card.js';
import { connectedMail } from './sample-mail.js';
import { plannerStub, type SamplePlanner } from './sample-plans.js';
import { callTool } from './sample-tools.js';

type Fields = Record<string, unknown>;
export interface SampleList {
  list: Fields;
  tasks: Fields[];
  /** The checklist of each task, by its ID. */
  steps: Record<string, Fields[]>;
}

/** A list as Microsoft gives it: the account's own, and shared with nobody. */
export const sampleList = (id: string, fields: Fields = {}, tasks: Fields[] = [], steps: SampleList['steps'] = {}): SampleList => ({
  list: { '@odata.etag': `W/"${id}"`, id, displayName: `Sample ${id}`, isOwner: true, isShared: false, wellknownListName: 'none', ...fields },
  tasks,
  steps,
});

export const sampleTask = (id: string, fields: Fields = {}): Fields => ({
  '@odata.etag': `W/"${id}-1"`,
  id,
  title: `Sample ${id}`,
  status: 'notStarted',
  importance: 'normal',
  isReminderOn: false,
  hasAttachments: false,
  categories: [],
  body: { content: '', contentType: 'text' },
  ...fields,
});

export const inUtc = (local: string) => ({ dateTime: `${local}:00.0000000`, timeZone: 'UTC' });
export const WEEKLY = {
  pattern: { type: 'weekly', interval: 1, month: 0, dayOfMonth: 0, daysOfWeek: ['monday'], firstDayOfWeek: 'sunday', index: 'first' },
  range: { type: 'noEnd', startDate: '2126-03-04', endDate: '0001-01-01', recurrenceTimeZone: 'UTC', numberOfOccurrences: 0 },
};

/** Changes one as somebody else would, so that Microsoft gives it another version. */
export function changeTask(task: Fields, fields: Fields) {
  const version = Number(/-(\d+)"$/.exec(String(task['@odata.etag']))?.[1] ?? 0) + 1;
  Object.assign(task, fields, { '@odata.etag': `W/"${String(task.id)}-${version}"` });
}

/**
 * How Microsoft may keep the day of a task. Which of the two it is, is not proven: `day` is midnight UTC of that day, and
 * `moment` the midnight in the zone that was sent, given in UTC.
 */
export type Keeps = 'day' | 'moment';

/** The first moment of a day there. In some zones the clocks go forward at midnight, so that it begins later. */
export function startOf(day: string, zone: string): string {
  const clock = clockIn(zone);
  const at = clock && (instantOf(`${day}T00:00`, clock) ?? instantOf(`${day}T01:00`, clock));
  if (at === undefined) throw new Error(`No such day: ${day} in ${zone}`);
  return new Date(at).toISOString().slice(0, 16);
}

/** A time as Microsoft gives it back, always in UTC. */
function kept(value: unknown, keeps: Keeps, isDay: boolean): unknown {
  if (value === null) return undefined;
  const { dateTime, timeZone } = value as { dateTime: string; timeZone: string };
  const day = dateTime.slice(0, 10);
  if (isDay) return inUtc(keeps === 'day' ? `${day}T00:00` : startOf(day, timeZone));
  const clock = clockIn(timeZone);
  return inUtc(new Date((clock && instantOf(dateTime.slice(0, 16), clock)) ?? 0).toISOString().slice(0, 16));
}

const PAGE = 'sample-page';

function sampleTodo(lists: SampleList[], perPage: number, keeps: Keeps, takesFilter: boolean) {
  let made = 0;
  const missing = () => Response.json({ error: { code: 'ErrorItemNotFound' } }, { status: 404 });
  const paged = (url: string, all: unknown[]) => {
    const { searchParams } = new URL(url);
    const from = Number(searchParams.get(PAGE) ?? 0);
    const to = from + Math.min(perPage, Number(searchParams.get('$top') ?? 20));
    const next = new URL(url);
    next.searchParams.set(PAGE, String(to));
    return Response.json({ value: all.slice(from, to), ...(to < all.length ? { '@odata.nextLink': next.href } : {}) });
  };
  const change = (there: SampleList, task: Fields, fields: Fields) => {
    const { recurrence } = task;
    const next = { ...fields };
    for (const [name, isDay] of [['dueDateTime', true], ['startDateTime', true], ['reminderDateTime', false]] as const) {
      if (name in next) next[name] = kept(next[name], keeps, isDay);
    }
    changeTask(task, next);
    // Its next date is a task of its own, and the one that is done repeats no more.
    if (recurrence && fields.status === 'completed') {
      there.tasks.push(sampleTask(`${String(task.id)}-next`, { title: task.title, recurrence }));
      delete task.recurrence;
    }
  };
  return ({ method, url, body, headers }: OutboundCall): Response | undefined => {
    const { pathname, searchParams } = new URL(url);
    const path = /\/me\/todo\/lists(?:\/([^/]+)(?:\/(tasks)(?:\/([^/]+)(?:\/(checklistItems)(?:\/([^/]+))?)?)?)?)?$/.exec(decodeURIComponent(pathname));
    if (!path) return undefined;
    const [, listId, tasks, taskId, items, itemId] = path;
    if (listId === undefined) return method === 'GET' ? paged(url, lists.map(({ list }) => list)) : undefined;
    const there = lists.find(({ list }) => list.id === listId);
    if (!there) return missing();
    if (!tasks) return method === 'GET' ? Response.json(there.list) : undefined;
    const given = () => JSON.parse(body) as Fields;
    if (taskId === undefined) {
      if (method === 'POST') {
        const task = sampleTask(`new-${(made += 1)}`);
        change(there, task, given());
        there.tasks.push(task);
        return Response.json(task, { status: 201 });
      }
      const filter = searchParams.get('$filter');
      if (filter !== null && (!takesFilter || filter !== "status ne 'completed'")) return Response.json({ error: { code: 'invalidRequest' } }, { status: 400 });
      return paged(url, there.tasks.filter(({ status }) => filter === null || status !== 'completed'));
    }
    const task = there.tasks.find(({ id }) => id === taskId);
    if (!task) return missing();
    if (items) {
      const steps = (there.steps[taskId] ??= []);
      if (method === 'GET') return paged(url, steps);
      if (method === 'POST') {
        const step = { id: `step-${steps.length + 1}`, isChecked: false, ...given() };
        steps.push(step);
        return Response.json(step, { status: 201 });
      }
      const step = steps.find(({ id }) => id === itemId);
      if (!step || method !== 'PATCH') return missing();
      return Response.json(Object.assign(step, given()));
    }
    if (method === 'GET') return Response.json(task);
    if (method !== 'PATCH') return undefined;
    const version = headers.get('if-match');
    if (version !== null && version !== task['@odata.etag']) return Response.json({ error: { code: 'ErrorIrresolvableConflict' } }, { status: 412 });
    change(there, task, given());
    return Response.json(task);
  };
}

interface Options extends HarnessOptions {
  perPage?: number;
  keeps?: Keeps;
  takesFilter?: boolean;
  /** What there is in Planner. Nothing if not given. */
  planner?: SamplePlanner;
}

/** Claude connected with the tools for tasks on, for a client that shows the card. */
export async function connectedTasks(lists: SampleList[] = [], { perPage = 1000, keeps = 'day', takesFilter = true, planner = {}, graph, ...options }: Options = {}) {
  const stub = sampleTodo(lists, perPage, keeps, takesFilter);
  const plannerToo = plannerStub(planner);
  const mail = await connectedMail({
    sendEnabled: false,
    approvalBoxEnabled: true,
    approvalCardEnabled: true,
    tasksEnabled: true,
    workName: 'owner@sample.test',
    graph: (call) => graph?.(call) ?? stub(call) ?? plannerToo(call),
    ...options,
  });
  const { h, token } = mail;
  const call: CallTool = (name, args) => callCard(h, token, name, args);
  const html = await cardPage(h, token);
  const asked = () => h.calls.filter(({ url }) => url.startsWith(GRAPH));
  return {
    ...mail,
    ...cardOf(h, token),
    lists,
    asked,
    list: (args: Fields = {}) => callTool(h, token, 'cec_list_tasks', { alias: 'work', ...args }),
    read: (args: Fields = {}) => callTool(h, token, 'cec_read_task', { alias: 'work', list_id: 'own', task_id: 'a', ...args }),
    plans: (args: Fields = {}) => callTool(h, token, 'cec_list_plans', { alias: 'work', ...args }),
    readPlanned: (args: Fields = {}) => callTool(h, token, 'cec_read_task', { alias: 'work', plan_id: 'plan', task_id: 'a', ...args }),
    save: (tasks: unknown, args: Fields = {}) => callTool(h, token, 'cec_save_tasks', { alias: 'work', tasks, ...args }),
    saveShared: (tasks: unknown, args: Fields = {}) => callCard(h, token, 'cec_save_shared_tasks', { alias: 'work', tasks, ...args }),
    open: (prepared: Answer) => openCard(html, prepared, call),
    /** Everything that was asked of Microsoft besides looking. */
    changes: () =>
      asked()
        .filter(({ method }) => method !== 'GET')
        .map(({ method, url, body }) => ({ what: `${method} ${url.slice(GRAPH.length).replace('/me/todo/lists/', '')}`, body: JSON.parse(body) as Fields })),
  };
}
