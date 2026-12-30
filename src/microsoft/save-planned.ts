import { randomUUID } from 'node:crypto';
import type { LinkedAccount } from '../accounts/store.js';
import { quoted, type LabelledText } from '../guardrails/shown.js';
import { withWeekday } from './calendar.js';
import { fewAtATime } from './drive.js';
import { GraphError, type GraphClient } from './graph.js';
import { problemWithAddresses, problemWithPlanId, problemWithTaskId } from './input.js';
import type { LeftAlone } from './own-event.js';
import { lookUpPeople, PEOPLE_PERMISSIONS, PERSON_FIELDS, toPerson, type Person } from './people.js';
import {
  assignedIds,
  columnNameOf,
  detailsPath,
  planDayIn,
  planDayShown,
  planMoment,
  planNotesOf,
  planPath,
  PLAN_TASKS_PATH,
  planStatusOf,
  planStepsOf,
  planTaskPath,
  PRIORITIES,
  priorityOf,
  readColumns,
  readPlanItem,
  whoSeesPlan,
  type Priority,
} from './plans.js';
import { itemIdOf, leave, problemWithSteps, problemWithWords, titleOf, type Clock, type Fields, type Item, type StepWish } from './tasks.js';

/** The most people of one task, which is also what Planner takes, and the most that one call may name. */
const MAX_PEOPLE = 20;
const MAX_NAME = 255;
const MAX_CHOICES = 50;
/** What stands alone. Planner makes its own mark of it. */
const ALONE = ' !';
/** Right below another on Planner's own screen, which goes from the highest mark to the lowest. */
const below = (mark: string | undefined) => (mark === undefined ? ALONE : ` ${mark}!`);
/** Without it Planner answers a change with nothing, and there would be nothing to compare. */
const GIVE_BACK = 'return=representation';

export interface PlanWish {
  plan_id: string;
  task_id?: string;
  title?: string;
  notes?: string;
  due?: string;
  start?: string;
  priority?: Priority;
  done?: boolean;
  column?: string;
  add_people?: string[];
  remove_people?: string[];
  checklist?: StepWish[];
}
const CHANGED = ['title', 'notes', 'due', 'start', 'priority', 'done', 'column', 'add_people', 'remove_people', 'checklist'];
const DAYS = [
  ['due', 'dueDateTime', 'Due'],
  ['start', 'startDateTime', 'Start'],
] as const;

export const isPlanned = (wish: object): wish is PlanWish => 'plan_id' in wish;

/** What is wrong with an entry for Planner, never repeating it. */
export function problemWithPlanned(entry: Fields): string | undefined {
  const { plan_id: planId, task_id: taskId, title, notes, due, start, done, priority, column, add_people: added, remove_people: removed, checklist, ...others } = entry;
  if (Object.keys(others).length > 0) return `A task in Planner takes plan_id, task_id, ${CHANGED.slice(0, -1).join(', ')} and checklist only. How a task repeats is never set or changed.`;
  const wrong = problemWithPlanId(planId) ?? (taskId === undefined ? undefined : problemWithTaskId(taskId));
  if (wrong !== undefined) return wrong;
  if (taskId === undefined && title === undefined) return 'A new task needs a "title".';
  if (CHANGED.every((name) => entry[name] === undefined)) return 'Give what is to change.';
  const words = problemWithWords({ title, notes, due, start, done });
  if (words !== undefined) return words;
  if (priority !== undefined && !(typeof priority === 'string' && Object.hasOwn(PRIORITIES, priority))) return '"priority" must be urgent, important, medium or low.';
  if (column !== undefined && !(typeof column === 'string' && column !== '' && column.length <= MAX_NAME)) return '"column" must be the whole name or the ID of a column.';
  if (taskId === undefined && removed !== undefined) return '"remove_people" is not for a new task.';
  const named: string[] = [];
  for (const [name, list] of [['add_people', added], ['remove_people', removed]] as const) {
    if (list === undefined) continue;
    const problem = problemWithAddresses(name, list, MAX_PEOPLE);
    if (problem !== undefined) return problem;
    named.push(...(list as string[]).map((address) => address.toLowerCase()));
  }
  if (new Set(named).size < named.length) return 'Somebody is named twice. Give each address once.';
  return checklist === undefined ? undefined : problemWithSteps(checklist, taskId === undefined);
}

/** All entries of a call together: "at most 20" is taken for the whole call too, as nothing says it is not. */
export function problemWithEverybody(wishes: readonly Fields[]): string | undefined {
  const all = wishes.flatMap(({ add_people: added = [], remove_people: removed = [] }) => [added, removed].flat() as string[]);
  return new Set(all.map((address) => address.toLowerCase())).size > MAX_PEOPLE ? `One call can name at most ${MAX_PEOPLE} different people.` : undefined;
}

/** One entry as it is worked out: what the card shows, and the way to save it. */
export interface PlannedWork {
  /** Undefined for a new one. */
  task?: Item;
  facts: [label: string, value: string][];
  texts: LabelledText[];
  /** All that the approval must hold for, versions included. */
  bound: unknown;
  isNothing: boolean;
  /** What is missing where the second request fails. */
  second: string;
  /** Saves it, and says whether Microsoft's answer shows what was sent. `onSaved` is called after each request, with the ID, and waited for. */
  save(onSaved: (id: string | undefined) => Promise<void>): Promise<boolean>;
}
export const isPlannedWork = (work: object): work is PlannedWork => 'save' in work;

/** Every change in Planner names the version it is for. Without one it is not made. */
function versionOf(item: Item): string {
  const version = item['@odata.etag'];
  if (typeof version !== 'string' || !version) throw new GraphError('Microsoft Graph gave something in Planner without its version');
  return version;
}

/** What one call looks up once, however many of its entries need it. */
export class Planner {
  readonly #known = new Map<string, Promise<unknown>>();

  constructor(
    readonly graph: GraphClient,
    readonly pass: string,
    readonly personId: string,
    readonly account: LinkedAccount,
    readonly clock: Clock | undefined,
  ) {}

  #once<T>(key: string, look: () => Promise<T>): Promise<T> {
    const known = (this.#known.get(key) as Promise<T> | undefined) ?? look();
    this.#known.set(key, known);
    return known;
  }

  plan = (id: string) => this.#once(`plan ${id}`, () => readPlanItem(this.graph, this.pass, planPath(id)));
  columns = (id: string) => this.#once(`columns ${id}`, () => readColumns(this.graph, this.pass, id));
  /** Asked for only where people of a task change. */
  #peoplePass = () => this.#once('pass', () => this.graph.passFor(this.personId, this.account, PEOPLE_PERMISSIONS, 'Nothing was done.'));

  /** By address, as for a Teams message. */
  find = (address: string) =>
    this.#once(`address ${address.toLowerCase()}`, async () => {
      const [found] = await lookUpPeople(this.graph, await this.#peoplePass(), [address]);
      return found as Person | 'none' | 'several';
    });

  /** Somebody who has a task already, for the card. */
  named = (id: string) =>
    this.#once(`person ${id}`, async () => {
      try {
        const found = await this.graph.request(await this.#peoplePass(), 'GET', `/users/${encodeURIComponent(id)}?${PERSON_FIELDS}`);
        return quoted(toPerson(await found.json()).shown);
      } catch (error) {
        if (error instanceof GraphError && error.status === 404) return 'somebody who is not in the directory';
        throw error;
      }
    });
}

/** The one column with this ID or this whole name, capitals aside. Never the closest match, as for teams and channels. */
function columnOf(columns: readonly Item[], wanted: string | undefined): Item | LeftAlone {
  const matches = columns.filter(({ id, name }) => wanted !== undefined && (id === wanted || String(name).toLowerCase() === wanted.toLowerCase()));
  const [match, another] = matches;
  if (match && !another) return match;
  const choices = (match ? matches : columns).slice(0, MAX_CHOICES).map((column) => `${columnNameOf(column)} (${itemIdOf(column)})`);
  const why =
    wanted === undefined
      ? 'is new and needs a "column" of its plan.'
      : match
        ? `has a "column" that matches ${matches.length} columns of its plan: give the ID of one.`
        : 'has a "column" that is not the whole name or the ID of a column of its plan.';
  return leave(why, 'the column was not named, or not found, or named more than one', choices.join('\n'));
}

/** Who is added and taken off, as Planner takes it. A null takes somebody off, so it stands for those alone whom the card shows as going. */
async function peopleOf(planner: Planner, task: Item | undefined, wish: PlanWish): Promise<{ assignments?: Fields; facts: PlannedWork['facts'] } | LeftAlone> {
  const before = task ? assignedIds(task) : [];
  const sameAs = (id: string) => before.find((there) => there.toLowerCase() === id.toLowerCase());
  const assignments: Fields = {};
  const added: string[] = [];
  const newPeople: Person[] = [];
  for (const [name, addresses] of [['add_people', wish.add_people ?? []], ['remove_people', wish.remove_people ?? []]] as const) {
    const found = await fewAtATime(addresses, planner.find, 3);
    for (const [index, person] of found.entries()) {
      const refuse = (why: string) => leave(`cannot be saved: entry ${index + 1} of its "${name}" ${why}.`, 'somebody cannot be added to the task or taken off it');
      if (person === 'none') return refuse("was not found in the firm's directory");
      if (person === 'several') return refuse("matches more than one person in the firm's directory");
      const there = sameAs(person.id);
      if (person.id in assignments || (there !== undefined && there in assignments)) return refuse('is the same person as an earlier one');
      if (name === 'remove_people') {
        if (there === undefined) return refuse('does not have the task');
        assignments[there] = null;
        continue;
      }
      if (person.isGuest) return refuse('is a guest, not someone in the firm');
      if (there !== undefined) continue;
      assignments[person.id] = { '@odata.type': '#microsoft.graph.plannerAssignment', orderHint: ALONE };
      added.push(person.id);
      newPeople.push(person);
    }
  }
  if (Object.keys(assignments).length === 0) return { facts: [] };
  const after = [...before.filter((id) => assignments[id] !== null), ...added];
  if (after.length > MAX_PEOPLE) return leave(`would have more than ${MAX_PEOPLE} people.`, 'too many people for one task');
  // Those who are new are known already.
  const names = new Map(newPeople.map(({ id, shown }) => [id, quoted(shown)]));
  const shown = async (ids: readonly string[]) => {
    const all = await fewAtATime(ids, async (id) => names.get(id) ?? planner.named(id), 3);
    // In an order of our own, because the card must be the same for the same people.
    return all.toSorted().join(', ') || 'nobody';
  };
  return {
    assignments,
    facts: [
      ...newPeople.map(({ shown: person }): [string, string] => ['New person', `${quoted(person)}. Planner tells them by email.`]),
      ...(task ? [['People before', await shown(before)] as [string, string], ['People after', await shown(after)] as [string, string]] : []),
    ],
  };
}

/** The changes of the checklist, or why they cannot be made. */
function stepsOf(details: Item, wishes: readonly StepWish[]): { checklist: Fields; facts: PlannedWork['facts'] } | LeftAlone {
  const steps = planStepsOf(details);
  const type = { '@odata.type': '#microsoft.graph.plannerChecklistItem' };
  const checklist: Fields = {};
  const facts: PlannedWork['facts'] = [];
  // New items each go below the one before, the first of them below the lowest that is there.
  let mark = steps.findLast((step) => step.mark !== undefined)?.mark;
  for (const { text, done, new_text: next } of wishes) {
    const [there, another] = steps.filter((step) => step.text === text);
    if (another) return leave('names something that is in its checklist more than one time, so it is not known which is meant.', 'an item of the checklist is there twice');
    if (!there) {
      if (next !== undefined) return leave('gives a "new_text" for something that is not in the checklist.', 'an item of the checklist is not there');
      // Planner takes the ID of a new item from whoever makes it.
      mark = below(mark);
      checklist[randomUUID()] = { ...type, title: text, isChecked: done === true, orderHint: mark };
      facts.push(['Checklist, added', `${quoted(text)}${done ? ', done' : ''}`]);
      continue;
    }
    const isRenamed = next !== undefined && next !== text;
    const isTurned = done !== undefined && done !== there.isChecked;
    if (!isRenamed && !isTurned) continue;
    checklist[there.id] = { ...type, ...(isRenamed ? { title: next } : {}), ...(isTurned ? { isChecked: done } : {}) };
    const label = `Checklist, ${quoted(text)}`;
    if (isTurned) facts.push([`${label} before`, there.isChecked ? 'done' : 'open'], [`${label} after`, done ? 'done' : 'open']);
    if (isRenamed) facts.push([`${label}, text before`, quoted(text)], [`${label}, text after`, quoted(next)]);
  }
  return { checklist, facts };
}

/** Whether Microsoft's answer shows what was sent. Where it gives nothing back there is nothing to compare. */
function isAsSent(given: Item, fields: Fields, task: Item | undefined, wish: PlanWish, clock: Clock | undefined): boolean {
  if (given.id === undefined) return true;
  // What a repeating task shows once it is ticked off is not known.
  const isTicked = fields.percentComplete === 100 && Boolean(task?.recurrence);
  const ids = assignedIds(given).map((id) => id.toLowerCase());
  return (
    ['title', 'bucketId', 'priority'].every((name) => !(name in fields) || given[name] === fields[name]) &&
    (isTicked || !('percentComplete' in fields) || given.percentComplete === fields.percentComplete) &&
    DAYS.every(([name, field]) => !(field in fields) || planDayIn(given[field], clock) === (wish[name] || null)) &&
    Object.entries((fields.assignments ?? {}) as Fields).every(([id, value]) => ids.includes(id.toLowerCase()) === (value !== null))
  );
}

/** Looks at the plan and the task of one entry, and works out what changes, or why it is left alone. Changes nothing. */
export async function planEntry(planner: Planner, wish: PlanWish): Promise<PlannedWork | LeftAlone> {
  const { graph, pass, clock } = planner;
  const { plan_id: planId, task_id: taskId } = wish;
  const plan = await planner.plan(planId);
  if (!plan) return leave('names a plan that Microsoft does not give this account.', 'there is no such plan');
  const task = taskId === undefined ? undefined : await readPlanItem(graph, pass, planTaskPath(taskId));
  if (taskId !== undefined && task?.planId !== planId) return leave('names a task that is not in this plan.', 'there is no such task');

  const facts: PlannedWork['facts'] = [
    [task ? 'Task' : 'New task', quoted(task ? titleOf(task) : (wish.title ?? ''))],
    ['Plan', quoted(titleOf(plan))],
    ['Who sees it', whoSeesPlan(plan)],
  ];
  const note = (label: string, before: string, after: string) => {
    if (task) facts.push([`${label} before`, before], [`${label} after`, after]);
    else facts.push([label, after]);
  };
  const fields: Fields = {};
  if (wish.title !== undefined && wish.title !== task?.title) {
    fields.title = wish.title;
    if (task) note('Title', quoted(titleOf(task)), quoted(wish.title));
  }
  if (!task || wish.column !== undefined) {
    const columns = await planner.columns(planId);
    const column = columnOf(columns, wish.column);
    if ('refused' in column) return column as LeftAlone;
    if (column.id !== task?.bucketId) {
      fields.bucketId = itemIdOf(column);
      const old = columns.find(({ id }) => id === task?.bucketId);
      note('Column', old ? quoted(columnNameOf(old)) : 'not known', quoted(columnNameOf(column)));
    }
  }
  for (const [name, field, label] of DAYS) {
    const day = wish[name];
    if (day === undefined || planDayIn(task?.[field], clock) === (day || null)) continue;
    if (day === '' && task?.recurrence) return leave('repeats, and without its day it might not any more. How a task repeats is never changed here.', 'a day of a repeating task was to be taken out');
    fields[field] = day === '' ? null : planMoment(day);
    note(label, planDayShown(task?.[field], clock), day === '' ? 'none' : withWeekday(day));
  }
  if (wish.priority !== undefined && wish.priority !== (task ? priorityOf(task) : 'medium')) {
    fields.priority = PRIORITIES[wish.priority];
    note('Priority', task ? priorityOf(task) : '', wish.priority);
  }
  if (wish.done !== undefined && wish.done !== (task !== undefined && planStatusOf(task) === 'done')) {
    fields.percentComplete = wish.done ? 100 : 0;
    note('Status', task ? planStatusOf(task) : '', wish.done ? 'done' : 'open');
  }
  if (task?.recurrence) facts.push(['Repeats', 'yes, and that stays as it is']);
  const people = await peopleOf(planner, task, wish);
  if ('refused' in people) return people;
  if (people.assignments) fields.assignments = people.assignments;
  facts.push(...people.facts);

  // The notes and the checklist, which have a version of their own.
  const texts: LabelledText[] = [];
  const later: Fields = {};
  const looksFurther = wish.notes !== undefined || wish.checklist !== undefined;
  const details = task && looksFurther ? await readPlanItem(graph, pass, detailsPath(itemIdOf(task))) : undefined;
  if (task && looksFurther && !details) throw new GraphError('Microsoft Graph gave no notes and checklist for a task');
  if (wish.notes !== undefined && planNotesOf(details ?? {}) !== wish.notes.replace(/\r\n?/g, '\n')) {
    later.description = wish.notes;
    texts.push(...(details ? [{ label: 'Notes before', text: planNotesOf(details) }, { label: 'Notes after', text: wish.notes }] : [{ label: 'Notes', text: wish.notes }]));
  }
  const steps = stepsOf(details ?? {}, wish.checklist ?? []);
  if ('refused' in steps) return steps;
  if (Object.keys(steps.checklist).length > 0) later.checklist = steps.checklist;
  facts.push(...steps.facts);

  const hasFields = Object.keys(fields).length > 0;
  const hasLater = Object.keys(later).length > 0;
  // Those that the card shows, looked at right here, so that a change without one never begins.
  const version = task && versionOf(task);
  const detailsVersion = details && versionOf(details);
  return {
    task,
    facts,
    texts,
    bound: [plan.title ?? null, plan.container ?? null, task ?? null, details ?? null, facts, fields.bucketId ?? null],
    isNothing: !hasFields && !hasLater,
    second: ['description', 'checklist'].filter((name) => name in later).map((name) => (name === 'checklist' ? name : 'notes')).join(' and '),
    async save(onSaved) {
      let id = taskId;
      let isShown = true;
      if (hasFields) {
        const answer = task
          ? await graph.request(pass, 'PATCH', planTaskPath(itemIdOf(task)), fields, GIVE_BACK, undefined, version)
          : await graph.request(pass, 'POST', PLAN_TASKS_PATH, { planId, ...fields });
        const given = (await answer.json().catch(() => ({}))) as Item;
        if (!task && typeof given.id === 'string' && given.id) id = given.id;
        await onSaved(id);
        isShown = isAsSent(given, fields, task, wish, clock);
      }
      if (hasLater) {
        if (id === undefined) throw new GraphError('Microsoft Graph gave no ID for the task it made');
        // Those of a new task are there with a version as soon as it is, and nobody has seen it yet.
        const at = detailsVersion ?? versionOf((await (await graph.request(pass, 'GET', detailsPath(id))).json()) as Item);
        const answer = await graph.request(pass, 'PATCH', detailsPath(id), later, GIVE_BACK, undefined, at);
        const given = (await answer.json().catch(() => ({}))) as Item;
        await onSaved(id);
        const isKept = given.id === undefined || later.description === undefined || planNotesOf(given).trimEnd() === String(later.description).replace(/\r\n?/g, '\n').trimEnd();
        isShown &&= isKept;
      }
      return isShown;
    },
  };
}
