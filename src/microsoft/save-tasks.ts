import type { LinkedAccount } from '../accounts/store.js';
import { BUSY, BUSY_REASON } from '../busy.js';
import { quoted, type LabelledText } from '../guardrails/shown.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { NotBegun, ToolFailure, type Refusal, type RunContext, type ToolResult, type WriteTool } from '../tools.js';
import { repeatsOf, withWeekday } from './calendar.js';
import { CopyNotWritten } from '../guardrails/audit-copy.js';
import { whyNot } from './copy-move.js';
import { clockIn, dayAndTime, instantOf, isLocalTime } from './create-event.js';
import { fewAtATime } from './drive.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { MAX_TEXT, problemWithListId, problemWithTaskId, takesOnly } from './input.js';
import type { LeftAlone } from './own-event.js';
import { PRIORITIES } from './plans.js';
import { isPlanned, isPlannedWork, planEntry, Planner, problemWithEverybody, problemWithPlanned, type PlannedWork, type PlanWish } from './save-planned.js';
import {
  dayIn,
  dayShown,
  importanceOf,
  isDone,
  isLeftAlone,
  isOnlyTicked,
  isOwnAlone,
  itemIdOf,
  leave,
  listNameOf,
  listPath,
  MAX_STEPS,
  MAX_TITLE,
  notesOf,
  problemWithSteps,
  problemWithTaskAccount,
  problemWithWords,
  problemWithZone,
  readItem,
  readSteps,
  reminderIn,
  statusOf,
  stepsPath,
  stepTextOf,
  TASK_PERMISSIONS,
  taskPath,
  tasksPath,
  titleOf,
  whoSees,
  ZONE_INPUT,
  type Clock,
  type Fields,
  type Item,
  type StepWish,
} from './tasks.js';

/** The most tasks of one call, with and without the card. */
const MAX_TASKS = 10;
const AT_ONCE = 3;
const IMPORTANCE = ['low', 'normal', 'high'];
const DAYS = [
  ['due', 'dueDateTime', 'Due'],
  ['start', 'startDateTime', 'Start'],
] as const;

interface Wish {
  list_id: string;
  task_id?: string;
  title?: string;
  notes?: string;
  due?: string;
  start?: string;
  reminder?: string;
  importance?: string;
  done?: boolean;
  checklist?: StepWish[];
}
const CHANGED = ['title', 'notes', 'due', 'start', 'reminder', 'importance', 'done', 'checklist'];
const ALL = ['list_id', 'task_id', ...CHANGED];
/** One entry of a call: a task in To Do, or on the card also one in Planner. */
type Entry = Wish | PlanWish;

/** The zone of the days and times of a call. */
interface Zone {
  name: string;
  clock: Clock;
}

// What is wrong with an argument, never repeating it.

function problemWithTask(entry: unknown, clock: Clock | undefined, takesPlans: boolean): string | undefined {
  const place = takesPlans ? 'either "list_id" or "plan_id"' : '"list_id"';
  if (typeof entry !== 'object' || entry === null || Array.isArray(entry)) return `It must hold ${place} and what is to be saved.`;
  if (takesPlans && 'plan_id' in entry === 'list_id' in entry) return `It must hold ${place}: a task is in a list of To Do or in a plan of Planner.`;
  if ('plan_id' in entry) return takesPlans ? problemWithPlanned(entry as Fields) : 'The tool for tasks in Planner is cec_save_shared_tasks, where the person approves on a card.';
  const { list_id: listId, task_id: taskId, title, notes, due, start, reminder, importance, done, checklist, ...others } = entry as Fields;
  if (Object.keys(others).length > 0) return `A task in To Do takes ${ALL.slice(0, -1).join(', ')} and ${ALL.at(-1) ?? ''} only. How a task repeats is never set or changed.`;
  const wrong = problemWithListId(listId) ?? (taskId === undefined ? undefined : problemWithTaskId(taskId));
  if (wrong !== undefined) return wrong;
  if (taskId === undefined && title === undefined) return 'A new task needs a "title".';
  if (CHANGED.every((name) => (entry as Fields)[name] === undefined)) return 'Give what is to change.';
  const words = problemWithWords({ title, notes, due, start, done });
  if (words !== undefined) return words;
  if (reminder !== undefined && reminder !== '' && !isLocalTime(reminder)) return '"reminder" must be a real local date and time written as YYYY-MM-DDTHH:MM, or empty for none.';
  if ([due, start, reminder].some((value) => value !== undefined && value !== '') && !clock) return 'A day or a reminder needs "time_zone".';
  if (reminder && clock && instantOf(String(reminder), clock) === undefined) return '"reminder" does not exist in that time zone, because the clocks go forward then.';
  if (importance !== undefined && !IMPORTANCE.includes(importance as string)) return '"importance" must be low, normal or high.';
  return checklist === undefined ? undefined : problemWithSteps(checklist, taskId === undefined);
}

const problemFor = (takesPlans: boolean) => ({ tasks, time_zone: zone, ...others }: Fields, account: LinkedAccount): string | undefined => {
  const problem = problemWithTaskAccount(account);
  if (problem !== undefined) return problem;
  if (Object.keys(others).length > 0) return takesOnly(['alias', 'tasks', 'time_zone'], true);
  if (!Array.isArray(tasks) || tasks.length < 1 || tasks.length > MAX_TASKS) return `"tasks" must be a list of 1 to ${MAX_TASKS} tasks.`;
  const wrongZone = problemWithZone(zone);
  if (wrongZone !== undefined) return wrongZone;
  const clock = clockIn(zone);
  for (const [index, entry] of tasks.entries()) {
    const wrong = problemWithTask(entry, clock, takesPlans);
    if (wrong !== undefined) return `Entry ${index + 1} of "tasks" is not right. ${wrong}`;
  }
  const ids = (tasks as Entry[]).flatMap(({ task_id: id }) => id ?? []);
  if (new Set(ids).size < ids.length) return 'A task is named twice in "tasks". Name each once.';
  return problemWithEverybody(tasks as Fields[]);
};

/** What there is now: the list, and where one is changed the task, with its checklist where that is to change. */
interface Looked {
  list: Item;
  task?: Item;
  steps: Item[];
}

/** One request for the checklist: an item that is there, or a new one without `id`. */
interface StepChange {
  id?: string;
  fields: Fields;
}

interface Worked extends Looked {
  fields: Fields;
  stepChanges: StepChange[];
  /** For the card. */
  facts: [label: string, value: string][];
  texts: LabelledText[];
}

const FLAGGED = leave(
  'is in the list for flagged emails, or in one of a kind that is not known, and there a task can only be ticked off.',
  'the list is for flagged emails or of a kind that is not known',
);
const SHARED = leave(
  'is in a list that is shared, or of which Microsoft does not say that it is not, and this tool does not change those. The tool for that is cec_save_shared_tasks, where the person approves on a card.',
  'the list is shared, or Microsoft does not say that it is not',
);

/** What changes, as Microsoft takes it and as the card shows it. */
function workOut({ list, task, steps }: Looked, wish: Wish, zone: Zone | undefined): Worked | LeftAlone {
  if (isOnlyTicked(list) && !(task && wish.done === true && CHANGED.every((name) => name === 'done' || wish[name as keyof Wish] === undefined))) return FLAGGED;
  const fields: Fields = {};
  const facts: Worked['facts'] = [];
  const texts: LabelledText[] = [];
  const note = (label: string, before: string, after: string) => facts.push(...(task ? ([[`${label} before`, before], [`${label} after`, after]] as const) : ([[label, after]] as const)).map(([name, value]): [string, string] => [name, value]));
  facts.push([task ? 'Task' : 'New task', quoted(task ? titleOf(task) : (wish.title ?? ''))], ['List', quoted(listNameOf(list))], ['Who sees it', whoSees(list)]);

  if (wish.title !== undefined && wish.title !== task?.title) {
    fields.title = wish.title;
    if (task) note('Title', quoted(titleOf(task)), quoted(wish.title));
  }
  if (wish.notes !== undefined && (task ? notesOf(task) !== wish.notes : wish.notes !== '')) {
    fields.body = { content: wish.notes, contentType: 'text' };
    texts.push(...(task ? [{ label: 'Notes before', text: notesOf(task) }, { label: 'Notes after', text: wish.notes }] : [{ label: 'Notes', text: wish.notes }]));
  }
  for (const [name, field, label] of DAYS) {
    const day = wish[name];
    if (day === undefined) continue;
    const there = task ? dayIn(task[field], zone?.clock) : null;
    if (there === (day || null)) continue;
    // Microsoft counts the repeats from it, so that without one there would be none.
    if (day === '' && task?.recurrence) return leave('repeats, and without its day it would not any more. How a task repeats is never changed here.', 'a day of a repeating task was to be taken out');
    // The midnight of the person's own zone, which is that day whichever way Microsoft keeps it.
    fields[field] = day === '' ? null : { dateTime: `${day}T00:00:00`, timeZone: zone?.name };
    note(label, dayShown(task?.[field], zone?.clock), day === '' ? 'none' : withWeekday(day));
  }
  if (wish.reminder !== undefined) {
    const there = task ? reminderIn(task, zone?.clock) : null;
    if (there !== (wish.reminder || null)) {
      fields.isReminderOn = wish.reminder !== '';
      if (wish.reminder !== '') fields.reminderDateTime = { dateTime: `${wish.reminder}:00`, timeZone: zone?.name };
      const shown = (local: string, where = 'UTC') => `${dayAndTime(local)}, ${where}`;
      note('Reminder', there === null ? 'none' : there === undefined ? 'not known' : shown(there, zone?.name), wish.reminder === '' ? 'none' : shown(wish.reminder, zone?.name));
    }
  }
  if (wish.importance !== undefined && wish.importance !== (task ? task.importance : 'normal')) {
    fields.importance = wish.importance;
    note('Importance', task ? importanceOf(task) : '', wish.importance);
  }
  if (wish.done !== undefined && wish.done !== (task !== undefined && isDone(task))) {
    fields.status = wish.done ? 'completed' : 'notStarted';
    note('Status', task ? statusOf(task) : '', wish.done ? 'done' : 'open');
  }
  if (task?.recurrence) facts.push(['Repeats', repeatsOf(task)]);

  const stepChanges: StepChange[] = [];
  for (const { text, done, new_text: next } of wish.checklist ?? []) {
    const [there, another] = steps.filter((step) => stepTextOf(step) === text);
    if (another) return leave('names something that is in its checklist more than one time, so it is not known which is meant.', 'an item of the checklist is there twice');
    if (!there) {
      if (next !== undefined) return leave('gives a "new_text" for something that is not in the checklist.', 'an item of the checklist is not there');
      stepChanges.push({ fields: { displayName: text, isChecked: done === true } });
      facts.push(['Checklist, added', `${quoted(text)}${done ? ', done' : ''}`]);
      continue;
    }
    const isChecked = there.isChecked === true;
    const change = { ...(next !== undefined && next !== text ? { displayName: next } : {}), ...(done !== undefined && done !== isChecked ? { isChecked: done } : {}) };
    if (Object.keys(change).length === 0) continue;
    stepChanges.push({ id: itemIdOf(there), fields: change });
    const label = `Checklist, ${quoted(text)}`;
    if (change.isChecked !== undefined) note(label, isChecked ? 'done' : 'open', done ? 'done' : 'open');
    if (change.displayName !== undefined) note(`${label}, text`, quoted(text), quoted(change.displayName));
  }
  return { list, task, steps, fields, stepChanges, facts, texts };
}

type Work = Worked | PlannedWork;
const isNothing = (work: Work) => (isPlannedWork(work) ? work.isNothing : Object.keys(work.fields).length === 0 && work.stepChanges.length === 0);

/** How it repeats, without the first day, which follows from the day that it is due. */
function repeatPartsOf({ recurrence }: Item): string {
  const { pattern, range } = (recurrence ?? {}) as { pattern?: unknown; range?: Fields };
  return recurrence ? JSON.stringify([pattern, range?.type, range?.endDate, range?.numberOfOccurrences]) : '';
}

/** Whether Microsoft's answer shows what was sent, and that a repeating task still repeats as it did. */
function isAsSent(given: Item, { fields, task }: Worked, wish: Wish, zone: Zone | undefined): boolean {
  // A date of a repeating task that is ticked off repeats no more: the next one does. What its answer shows is not known.
  const isTicked = fields.status === 'completed' && Boolean(task?.recurrence);
  const trimmed = (text: string) => text.replace(/\r\n?/g, '\n').trimEnd();
  return (
    (fields.title === undefined || given.title === fields.title) &&
    (fields.body === undefined || trimmed(notesOf(given)) === trimmed(wish.notes ?? '')) &&
    DAYS.every(([name, field]) => !(field in fields) || dayIn(given[field], zone?.clock) === (wish[name] || null)) &&
    (fields.isReminderOn === undefined || reminderIn(given, zone?.clock) === (wish.reminder || null)) &&
    (fields.importance === undefined || given.importance === fields.importance) &&
    (isTicked || ((fields.status === undefined || given.status === fields.status) && (!task?.recurrence || repeatPartsOf(given) === repeatPartsOf(task))))
  );
}

/** Something that was seen right before a change, because of which it is not made. */
class Stopped extends Error {
  constructor(readonly why: LeftAlone) {
    super('Stopped');
  }
}

/** `inPlanner` because Planner can say 409 as well as 412 for a version that is not the newest. */
function whyEnded(error: unknown, index: number, inPlanner: boolean): { why: string; isCertain: boolean; reason: string } {
  if (error instanceof Stopped) return { why: `entry ${index + 1} of "tasks" ${error.why.refused.replace(/\.$/, '')}`, isCertain: true, reason: error.why.reason };
  // From looking, before anything was done with it.
  if (error instanceof NotBegun) return { why: 'Microsoft did not give the task', isCertain: true, reason: error.reason };
  // The line for what was just made: that is there, and nothing more was begun.
  if (error instanceof CopyNotWritten) return { why: 'the audit log cannot be written', isCertain: true, reason: reasonOf(error) };
  const { why, isCertain } = whyNot(error);
  const status = error instanceof GraphError ? error.status : undefined;
  const words = status === 412 || (status === 409 && inPlanner) ? 'it was changed in the meantime' : status === 409 ? 'Microsoft refused it' : why;
  return { why: words, isCertain, reason: reasonOf(error) };
}

/** Where the tasks of a call are, in the words for the person. */
function placeOf(wishes: readonly Entry[]): string {
  const [inPlanner, inTodo] = [wishes.some(isPlanned), !wishes.every(isPlanned)];
  return [...(inTodo ? ['To Do'] : []), ...(inPlanner ? ['Planner'] : [])].join(' and ');
}

const count = (all: readonly unknown[]) => `${all.length} task${all.length === 1 ? '' : 's'}`;

/** One after the other. It ends at the first that fails, and nothing is tried again. `ready` gives one as it is right before its change. */
async function saveAll(
  graph: GraphClient,
  pass: string,
  { alias }: LinkedAccount,
  wishes: readonly Entry[],
  names: readonly string[],
  zone: Zone | undefined,
  ready: (index: number) => Promise<Work | LeftAlone>,
  { saveItemIds }: RunContext,
): Promise<ToolResult> {
  const place = placeOf(wishes);
  const ids = wishes.map(({ task_id: id }) => id);
  const known = () => ids.filter((id) => id !== undefined);
  const notShown: number[] = [];
  const describe = (stateOf: (index: number) => string) =>
    wishes
      .map((wish, index) => [`${index + 1}. ${names[index] ?? ''}`, `State: ${stateOf(index)}`, `Task ID: ${onOneLine(ids[index] ?? 'not given')}`, isPlanned(wish) ? `Plan ID: ${wish.plan_id}` : `List ID: ${wish.list_id}`].join('\n'))
      .join('\n\n');
  for (const [at, wish] of wishes.entries()) {
    // Whether anything of this one is saved, and what is missing of it where the rest fails.
    let isBegun = false;
    let missing: string | undefined;
    try {
      const worked = await ready(at);
      if (isLeftAlone(worked)) throw new Stopped(worked);
      if (isPlannedWork(worked)) {
        missing = worked.second && `its ${worked.second}`;
        const isShown = await worked.save(async (id) => {
          isBegun = true;
          if (id === undefined || id === ids[at]) return;
          ids[at] = id;
          await saveItemIds(known());
        });
        if (!isShown) notShown.push(at + 1);
        continue;
      }
      // What Planner has was told apart by now.
      if (isPlanned(wish)) continue;
      const { task, fields, stepChanges } = worked;
      if (stepChanges.length > 0) missing = 'all of its checklist';
      if (Object.keys(fields).length > 0) {
        const version = task?.['@odata.etag'];
        const answer = task
          ? await graph.request(pass, 'PATCH', taskPath(wish.list_id, itemIdOf(task)), fields, undefined, undefined, typeof version === 'string' && version ? version : undefined)
          : await graph.request(pass, 'POST', tasksPath(wish.list_id), fields);
        isBegun = true;
        const given = (await answer.json().catch(() => ({}))) as Item;
        if (!task && typeof given.id === 'string' && given.id) {
          ids[at] = given.id;
          // At once, so that a crash on the way leaves the ID.
          await saveItemIds(known());
        }
        if (!isAsSent(given, worked, wish, zone)) notShown.push(at + 1);
      }
      for (const { id, fields: step } of stepChanges) {
        const taskId = ids[at];
        if (taskId === undefined) throw new GraphError('Microsoft Graph gave no ID for the task it made');
        const path = stepsPath(wish.list_id, taskId);
        await (id === undefined ? graph.request(pass, 'POST', path, step) : graph.request(pass, 'PATCH', `${path}/${encodeURIComponent(id)}`, step));
        isBegun = true;
      }
    } catch (error) {
      const { why, isCertain, reason } = whyEnded(error, at, isPlanned(wish));
      if (at === 0 && !isBegun && isCertain) {
        if (reason === BUSY_REASON) throw new NotBegun(BUSY, BUSY_REASON);
        throw new NotBegun(`${why.charAt(0).toUpperCase()}${why.slice(1)}. Nothing was done.`, reason);
      }
      const ended = isBegun ? `the task is there, ${missing ? `without ${missing}: ` : 'but '}${why}` : why;
      throw new ToolFailure(
        [
          `${at} of ${count(wishes)} ${at === 1 ? 'is' : 'are'} saved. It ended at the next one: ${ended}.`,
          ...(isCertain ? [] : [`Look at ${place} before you do anything more.`]),
          'Nothing is tried again by itself.',
        ].join(' '),
        `saving tasks ended early: ${reason}`,
        describe((index) => (index < at ? 'saved' : index === at ? ended : 'not begun')),
      );
    }
  }
  const check =
    notShown.length === 0 ? undefined : `Microsoft took it, but does not show ${notShown.length === 1 ? 'entry' : 'entries'} ${notShown.join(', ')} as asked: look at ${notShown.length === 1 ? 'it' : 'them'} in ${place}.`;
  return {
    itemIds: known(),
    text: [`${count(wishes)} saved in ${place} of "${alias}".`, ...(check === undefined ? [] : [check])].join(' '),
    microsoftText: describe(() => 'saved'),
    check,
  };
}

/** Looks at the list and the task of one entry, or says why it is left alone. `listAt` gives a list, which can be known already. */
async function look(graph: GraphClient, pass: string, wish: Wish, listAt = (id: string) => readItem(graph, pass, listPath(id))): Promise<Looked | LeftAlone> {
  const { list_id: listId, task_id: taskId, checklist } = wish;
  try {
    const [list, task] = await Promise.all([listAt(listId), taskId === undefined ? undefined : readItem(graph, pass, taskPath(listId, taskId))]);
    if (!list) return leave('names a list that is not in To Do of this account.', 'there is no such list');
    if (taskId !== undefined && !task) return leave('names a task that is not in this list.', 'there is no such task');
    return { list, task, steps: task && checklist ? await readSteps(graph, pass, listId, itemIdOf(task)) : [] };
  } catch (error) {
    throw new NotBegun('Microsoft did not give what the connector has to look at first. Nothing was done.', reasonOf(error));
  }
}

const refusalOf = (index: number, { refused, microsoftText }: LeftAlone): Refusal => ({ refused: `Entry ${index + 1} of "tasks" ${refused}`, microsoftText });

/** What both tools do. `onlyOwn` is for the one without a card, which leaves every shared list alone. */
async function planTasks(graph: GraphClient, account: LinkedAccount, args: Fields, personId: string, onlyOwn: boolean) {
  const { tasks: wishes, time_zone: name } = args as unknown as { tasks: Entry[]; time_zone?: string };
  const clock = clockIn(name);
  const zone = name !== undefined && clock ? { name, clock } : undefined;
  const pass = await graph.passFor(personId, account, TASK_PERMISSIONS, 'Nothing was done.');
  const work = (looked: Looked | LeftAlone, wish: Wish) => {
    if (isLeftAlone(looked)) return looked;
    return onlyOwn && !isOwnAlone(looked.list) ? SHARED : workOut(looked, wish, zone);
  };
  // Each list once, for now.
  const lists = new Map<string, Promise<Item | undefined>>();
  const listAt = (id: string) => {
    const known = lists.get(id) ?? readItem(graph, pass, listPath(id));
    lists.set(id, known);
    return known;
  };
  const planner = new Planner(graph, pass, personId, account, clock);
  const planned = async (wish: PlanWish) => {
    try {
      return await planEntry(planner, wish);
    } catch (error) {
      if (error instanceof NotBegun) throw error;
      throw new NotBegun('Microsoft did not give what the connector has to look at first. Nothing was done.', reasonOf(error));
    }
  };
  const found = await fewAtATime(wishes, async (wish): Promise<Work | LeftAlone> => (isPlanned(wish) ? planned(wish) : work(await look(graph, pass, wish, listAt), wish)), AT_ONCE);
  const worked: Work[] = [];
  for (const [index, each] of found.entries()) {
    if (isLeftAlone(each)) return refusalOf(index, each);
    if (isNothing(each)) return refusalOf(index, leave('is like that already. Leave it out.', 'there is nothing to change'));
    worked.push(each);
  }
  const names = worked.map(({ task }, index) => (task ? titleOf(task) : onOneLine(wishes[index]?.title ?? '')));
  return {
    worked,
    itemIds: worked.flatMap(({ task }) => (task ? [itemIdOf(task)] : [])),
    run: (context: RunContext) =>
      saveAll(
        graph,
        pass,
        account,
        wishes,
        names,
        zone,
        async (index) => {
          const wish = wishes[index] as Entry;
          // Again, right before the change, as nobody approves this: the list may be shared by now. After a press on the card
          // everything was looked at just now, and is what the card showed.
          return onlyOwn && !isPlanned(wish) ? work(await look(graph, pass, wish), wish) : (worked[index] as Work);
        },
        context,
      ),
  };
}

const INPUT = {
  tasks: {
    type: 'array',
    minItems: 1,
    maxItems: MAX_TASKS,
    description: 'The tasks to add or change, saved in this order.',
    items: {
      type: 'object',
      properties: {
        list_id: { type: 'string', description: 'The list: its ID exactly as cec_list_tasks gives it.' },
        task_id: { type: 'string', description: 'Only to change a task: its ID exactly as cec_list_tasks gives it. Without it a new one is added.' },
        title: { type: 'string', maxLength: MAX_TITLE, description: 'One line of text. A new task needs it.' },
        notes: { type: 'string', maxLength: MAX_TEXT, description: 'Plain text. It takes the place of all the notes that are there.' },
        due: { type: 'string', description: 'The day it is due, as YYYY-MM-DD. Empty for none.' },
        start: { type: 'string', description: 'The day it starts, as YYYY-MM-DD. Empty for none.' },
        reminder: { type: 'string', description: 'Local time as YYYY-MM-DDTHH:MM, with no offset. Empty for none.' },
        importance: { type: 'string', enum: IMPORTANCE },
        done: { type: 'boolean', description: 'True ticks it off, and false opens it again.' },
        checklist: {
          type: 'array',
          minItems: 1,
          maxItems: MAX_STEPS,
          description: 'Items of its checklist to add or change. The others stay. None is ever taken out.',
          items: {
            type: 'object',
            properties: {
              text: { type: 'string', maxLength: MAX_TITLE, description: 'The item, by its whole text as it is there. One that is not there is added.' },
              done: { type: 'boolean', description: 'Whether it is ticked off.' },
              new_text: { type: 'string', maxLength: MAX_TITLE, description: 'Another text for an item that is there.' },
            },
            required: ['text'],
            additionalProperties: false,
          },
        },
      },
      required: ['list_id'],
      additionalProperties: false,
    },
  },
  time_zone: { ...ZONE_INPUT, description: `${ZONE_INPUT.description} Needed with a day or a reminder.` },
};
/** The same with what is in Planner alone. */
const SHARED_INPUT = {
  ...INPUT,
  tasks: {
    ...INPUT.tasks,
    items: {
      ...INPUT.tasks.items,
      properties: {
        ...INPUT.tasks.items.properties,
        list_id: { type: 'string', description: 'For a task in To Do: the ID of its list, exactly as cec_list_tasks gives it.' },
        plan_id: { type: 'string', description: 'For a task in Planner, in place of "list_id": the ID of its plan, exactly as cec_list_plans or cec_list_tasks gives it.' },
        reminder: { type: 'string', description: 'To Do alone. Local time as YYYY-MM-DDTHH:MM, with no offset. Empty for none.' },
        importance: { type: 'string', enum: IMPORTANCE, description: 'To Do alone.' },
        priority: { type: 'string', enum: Object.keys(PRIORITIES), description: 'Planner alone.' },
        column: { type: 'string', description: 'Planner alone: the whole name or the ID of a column of the plan. A new task needs it.' },
        add_people: { type: 'array', items: { type: 'string' }, minItems: 1, maxItems: 20, description: 'Planner alone: email addresses of colleagues who get the task, besides those who have it. Planner tells them by email.' },
        remove_people: { type: 'array', items: { type: 'string' }, minItems: 1, maxItems: 20, description: 'Planner alone: email addresses of those who are taken off the task.' },
      },
      required: [],
    },
  },
  time_zone: { ...ZONE_INPUT, description: `${ZONE_INPUT.description} Needed with a day or a reminder in To Do.` },
};
const LIMITS = 'Only what is given changes. A repeating task keeps its repeats, which are never set or changed here. Tasks of the list for flagged emails can only be ticked off. It deletes nothing. It ends at the first task that fails and says which were saved.';

/** cec_save_tasks, without a card. It exists only on a copy where the tools for tasks are switched on: see `createApp`. */
export function saveTasksTool(graph: GraphClient): WriteTool {
  return {
    kind: 'write',
    guarded: false,
    name: 'cec_save_tasks',
    title: 'Tasks: save own tasks',
    description: `Adds, changes or ticks off up to ${MAX_TASKS} tasks in the To Do lists of a linked work account that nobody else sees. It is done at once. ${LIMITS} For a list that is shared, or that belongs to somebody else, there is cec_save_shared_tasks, where the person approves on a card. So it is for tasks in Planner.`,
    input: INPUT,
    required: ['tasks'],
    problemWith: problemFor(false),
    async plan(account, args, personId) {
      const planned = await planTasks(graph, account, args, personId, true);
      if ('refused' in planned) return planned;
      const { itemIds, worked, run } = planned;
      return { itemIds, summary: `save ${count(worked)} in To Do of "${account.alias}"`, run };
    },
  };
}

/** cec_save_shared_tasks for To Do and Planner, by the card or the approval page alone. It is there where cec_save_tasks is. */
export function saveSharedTasksTool(graph: GraphClient): WriteTool {
  const description = `Adds, changes or ticks off up to ${MAX_TASKS} tasks in To Do lists that other people see, and in basic plans of Planner. In Planner it can also change the column, priority and people of a task. This call only prepares it: a card in the chat shows old and new of each task, its list or plan and who sees it to the person, who saves it or leaves it there. ${LIMITS} For the lists of a linked work account that nobody else sees there is cec_save_tasks, which needs no card.`;
  return {
    kind: 'write',
    guarded: true,
    isCardOnly: true,
    name: 'cec_save_shared_tasks',
    title: 'Tasks: save shared tasks',
    description,
    onCard: description,
    input: SHARED_INPUT,
    required: ['tasks'],
    problemWith: problemFor(true),
    async plan(account, args, personId) {
      const planned = await planTasks(graph, account, args, personId, false);
      if ('refused' in planned) return planned;
      const { itemIds, worked, run } = planned;
      const isOne = worked.length === 1;
      const place = placeOf((args as { tasks: Entry[] }).tasks);
      const labelled = (label: string, index: number) => (isOne ? label : `${index + 1}. ${label}`);
      return {
        itemIds,
        summary: `save ${count(worked)} in ${place} of "${account.alias}"`,
        // All of it, also what the card does not show: whatever else changed since then stops it too.
        boundIds: worked.map((work) => {
          if (isPlannedWork(work)) return JSON.stringify(work.bound);
          const { list, task, steps } = work;
          return JSON.stringify([
            ['id', 'displayName', 'isOwner', 'isShared', 'wellknownListName'].map((name) => list[name] ?? null),
            ['id', 'title', 'body', 'dueDateTime', 'startDateTime', 'isReminderOn', 'reminderDateTime', 'importance', 'status', 'recurrence'].map((name) => task?.[name] ?? null),
            steps.map(({ id, displayName, isChecked }) => [id, displayName, isChecked]),
          ]);
        }),
        shown: {
          action: `Save ${count(worked)} in ${place} of "${account.alias}"`,
          facts: worked.flatMap(({ facts }, index) => facts.map(([label, value]) => [labelled(label, index), value] as const)),
          texts: worked.flatMap(({ texts }, index) => texts.map(({ label, text }) => ({ label: labelled(label, index), text }))),
          fileChange: isOne ? 'saveTask' : 'saveTasks',
          count: worked.length,
        },
        cardTitle: isOne ? 'Save this task?' : `Save these ${worked.length} tasks?`,
        run,
      };
    },
  };
}
