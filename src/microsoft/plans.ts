import type { LinkedAccount } from '../accounts/store.js';
import { quoted } from '../guardrails/shown.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { dayOf, withWeekday } from './calendar.js';
import { fewAtATime } from './drive.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { listMessages } from './mail.js';
import { PEOPLE_PERMISSIONS, PERSON_FIELDS, toPerson } from './people.js';
import { dayIn, itemIdOf, type Clock, type Item } from './tasks.js';

/** GP-15. */
export const PLAN_PERMISSIONS = ['Tasks.ReadWrite'];

export const PLANS_PATH = '/me/planner/plans';
/** The tasks that the account has, of all plans. */
export const ASSIGNED_PATH = '/me/planner/tasks';
export const PLAN_TASKS_PATH = '/planner/tasks';
export const planPath = (planId: string) => `/planner/plans/${encodeURIComponent(planId)}`;
export const columnPath = (columnId: string) => `/planner/buckets/${encodeURIComponent(columnId)}`;
export const planTaskPath = (taskId: string) => `${PLAN_TASKS_PATH}/${encodeURIComponent(taskId)}`;
/** The notes and the checklist, which Microsoft keeps apart from the task, with a version of their own. */
export const detailsPath = (taskId: string) => `${planTaskPath(taskId)}/details`;

/** From Microsoft, so only ever shown wrapped or `quoted`. */
export const columnNameOf = ({ name }: Item) => (typeof name === 'string' && onOneLine(name).trim()) || '(no name)';

/** Undefined for one that is not there or that the account may not see: Planner can say 403 for both. */
export async function readPlanItem(graph: GraphClient, pass: string, path: string): Promise<Item | undefined> {
  try {
    const item = (await (await graph.request(pass, 'GET', path)).json()) as Item;
    itemIdOf(item);
    return item;
  } catch (error) {
    if (error instanceof GraphError && (error.status === 403 || error.status === 404)) return undefined;
    throw error;
  }
}

/** All columns of a plan, without which nobody could tell which one is meant. */
export async function readColumns(graph: GraphClient, pass: string, planId: string): Promise<Item[]> {
  const { messages, isCut } = await listMessages(graph, pass, `${planPath(planId)}/buckets`, { what: 'columns' });
  if (isCut) throw new GraphError('Microsoft Graph gave a list of columns that is too long to look through');
  return messages;
}

/** The status in the words that To Do has. Planner keeps it as a number from 0 to 100. */
export function planStatusOf({ percentComplete: part }: Item): string {
  if (typeof part !== 'number') return 'not known';
  return part >= 100 ? 'done' : part > 0 ? 'in progress' : 'open';
}
export const isPlanTaskDone = (task: Item) => planStatusOf(task) === 'done';

/** What Planner itself writes for each of its four. The numbers between them count as well. */
export const PRIORITIES = { urgent: 1, important: 3, medium: 5, low: 9 } as const;
export type Priority = keyof typeof PRIORITIES;
export function priorityOf({ priority }: Item): string {
  if (typeof priority !== 'number' || priority < 0 || priority > 10) return 'not known';
  return priority <= 1 ? 'urgent' : priority <= 4 ? 'important' : priority <= 7 ? 'medium' : 'low';
}

/**
 * A day as it goes to Planner, which keeps a moment. 10:00 UTC is on that day from UTC-10 to UTC+13, whichever way it is
 * read. That Planner's own app does the same is assumed.
 */
export const planMoment = (day: string) => `${day}T10:00:00Z`;
/** The day of a task in Planner. Null for none, undefined where it is not known. */
export function planDayIn(value: unknown, clock?: Clock): string | null | undefined {
  if (value === undefined || value === null) return null;
  const [, day, time] = /^(\d{4}-\d\d-\d\d)T(\d\d:\d\d)(?::\d\d(?:\.\d+)?)?Z$/.exec(typeof value === 'string' ? value : '') ?? [];
  if (day === undefined || dayOf(day) === undefined) return undefined;
  return time === '10:00' ? day : dayIn({ dateTime: value, timeZone: 'UTC' }, clock);
}
export function planDayShown(value: unknown, clock?: Clock): string {
  const day = planDayIn(value, clock);
  return day === null ? 'none' : day === undefined ? 'not known' : withWeekday(day);
}

/** The IDs of those who have a task. */
export const assignedIds = ({ assignments }: Item): string[] =>
  Object.entries((assignments ?? {}) as Fields).flatMap(([id, value]) => (value === null ? [] : [id]));
type Fields = Record<string, unknown>;

/** The IDs of the others who have a task, and whether the account itself has it. */
function holdersOf(task: Item, { identity }: LinkedAccount): { others: string[]; isMine: boolean } {
  const own = identity.slice(identity.indexOf('.') + 1).toLowerCase();
  const ids = assignedIds(task);
  const others = ids.filter((id) => id.toLowerCase() !== own);
  return { others, isMine: others.length < ids.length };
}

/** The most people of a task who are named. */
const MAX_NAMED = 20;
/** Nothing that could lead to another address. */
const PERSON_ID = /^[\w-]{1,100}$/;

/** Names and addresses of these people, as far as the firm's directory gives them. It never throws. */
async function namesOf(graph: GraphClient, personId: string, account: LinkedAccount, ids: readonly string[]): Promise<string[]> {
  let isOver = false;
  const noteWhy = (error: unknown) => {
    isOver = true;
    console.error(`The names of people who have a task were not given: ${reasonOf(error)}`);
  };
  try {
    const pass = await graph.passFor(personId, account, PEOPLE_PERMISSIONS, 'Nothing was read.');
    const names = await fewAtATime(
      ids,
      async (id) => {
        if (isOver || !PERSON_ID.test(id)) return [];
        try {
          const found = await graph.request(pass, 'GET', `/users/${encodeURIComponent(id)}?${PERSON_FIELDS}`);
          return [quoted(toPerson(await found.json()).shown)];
        } catch (error) {
          // Somebody may have left the firm. Anything else would most likely fail for the next one too.
          if (!(error instanceof GraphError && error.status === 404)) noteWhy(error);
          return [];
        }
      },
      3,
    );
    return names.flat();
  } catch (error) {
    noteWhy(error);
    return [];
  }
}

/** Who has it, by name and address. Planner gives IDs alone, so others are looked up, and only where there are any. */
export async function whoHasItByName(graph: GraphClient, personId: string, account: LinkedAccount, task: Item): Promise<string> {
  const { others, isMine } = holdersOf(task, account);
  const asked = others.slice(0, MAX_NAMED - (isMine ? 1 : 0));
  const names = asked.length > 0 ? await namesOf(graph, personId, account, asked) : [];
  const [unnamed, more] = [asked.length - names.length, others.length - asked.length];
  const all = [
    ...(isMine ? ['this account'] : []),
    ...names,
    ...(unnamed > 0 ? [unnamed === 1 ? '1 person whose name Microsoft does not give' : `${unnamed} people whose names Microsoft does not give`] : []),
    ...(more > 0 ? [`${more} more ${more === 1 ? 'person' : 'people'}`] : []),
  ];
  return all.length < 2 ? (all[0] ?? 'nobody') : `${all.slice(0, -1).join(', ')} and ${all.at(-1)}`;
}

/** How many have it, for a list, where nobody is looked up. */
export function whoHasIt(task: Item, account: LinkedAccount): string {
  const { others: ids, isMine } = holdersOf(task, account);
  const others = ids.length;
  if (others === 0 && !isMine) return 'nobody';
  if (others === 0) return 'this account';
  return `${isMine ? 'this account and ' : ''}${others} ${isMine ? 'other ' : ''}${others === 1 ? 'person' : 'people'}`;
}

/** An item of a checklist in Planner. */
export interface PlanStep {
  id: string;
  text: string;
  isChecked: boolean;
  /** Where it stands among the others, as Planner writes it. Undefined where Microsoft does not say. */
  mark: string | undefined;
}
/**
 * As Planner's own screen has them: from the highest mark to the lowest, compared character by character, and those without one
 * last. Equal ones stay as Microsoft gives them.
 */
export const planStepsOf = ({ checklist }: Item): PlanStep[] =>
  Object.entries((checklist ?? {}) as Record<string, { title?: unknown; isChecked?: unknown; orderHint?: unknown } | null>)
    .flatMap(([id, step]) => {
      if (!step) return [];
      const { title, isChecked, orderHint } = step;
      return [{ id, text: typeof title === 'string' ? title : '', isChecked: isChecked === true, mark: typeof orderHint === 'string' && orderHint ? orderHint : undefined }];
    })
    .sort(({ mark: a }, { mark: b }) => (a === b ? 0 : a === undefined ? 1 : b === undefined ? -1 : a > b ? -1 : 1));
export const planNotesOf = ({ description }: Item) => (typeof description === 'string' ? description.replace(/\r\n?/g, '\n') : '');

/** For the card. Microsoft is not asked who is in the group. */
export function whoSeesPlan({ container }: Item): string {
  const { type } = (container ?? {}) as { type?: unknown };
  return `${type === 'group' ? 'everybody in the group that the plan belongs to' : 'everybody whom the plan is shared with'}. The connector does not look up who they are`;
}
