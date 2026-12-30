import type { LinkedAccount } from '../accounts/store.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { DAY_MS, dayOf, isoDay, withWeekday } from './calendar.js';
import { clockIn } from './create-event.js';
import { GraphError, type GraphClient } from './graph.js';
import { isOneLine, problemWithBody } from './input.js';
import { listMessages } from './mail.js';
import type { LeftAlone } from './own-event.js';
import { plainOf } from './plain-text.js';

/** GP-15 and GP-16. */
export const TASK_PERMISSIONS = ['Tasks.ReadWrite', 'Tasks.ReadWrite.Shared'];

export type Fields = Record<string, unknown>;
/** A list of To Do, a task, or an item of its checklist, as Microsoft gives it. */
export type Item = Fields;
export type Clock = (instant: number) => string;

export const LISTS_PATH = '/me/todo/lists';
export const listPath = (listId: string) => `${LISTS_PATH}/${encodeURIComponent(listId)}`;
export const tasksPath = (listId: string) => `${listPath(listId)}/tasks`;
export const taskPath = (listId: string, taskId: string) => `${tasksPath(listId)}/${encodeURIComponent(taskId)}`;
export const stepsPath = (listId: string, taskId: string) => `${taskPath(listId, taskId)}/checklistItems`;

export function problemWithTaskAccount({ type }: LinkedAccount): string | undefined {
  return type === 'personal' ? 'The tools for tasks are for work accounts only.' : undefined;
}

export const ZONE_INPUT = {
  type: 'string',
  description: 'IANA name of the time zone of the person, such as America/New_York. Ask the person if it is not clear.',
};
export function problemWithZone(zone: unknown): string | undefined {
  return zone === undefined || clockIn(zone) ? undefined : '"time_zone" must be a known IANA name of a place, such as America/New_York, or UTC.';
}

export const itemIdOf = ({ id }: Item): string => {
  if (typeof id !== 'string' || !id) throw new GraphError('Microsoft Graph gave a list or a task without an ID');
  return id;
};
const line = (value: unknown, none: string) => (typeof value === 'string' && onOneLine(value).trim()) || none;
/** From Microsoft, so only ever shown wrapped or `quoted`. */
export const listNameOf = ({ displayName }: Item) => line(displayName, '(no name)');
export const titleOf = ({ title }: Item) => line(title, '(no title)');
export const stepTextOf = ({ displayName }: Item) => (typeof displayName === 'string' ? displayName : '');

/** Only where Microsoft says both: that it belongs to the account, and that it is not shared. */
export const isOwnAlone = ({ isOwner, isShared }: Item) => isOwner === true && isShared === false;
export function sharedOf({ isOwner, isShared }: Item): string {
  if (isOwner === false) return 'yes, it belongs to somebody else';
  if (isShared === true) return 'yes, with others';
  return isOwner === true && isShared === false ? 'no' : 'not known, so it counts as shared';
}
/** For the card. Microsoft gives no list of the people of a list. */
export function whoSees(list: Item): string {
  if (list.isOwner === false) return 'somebody else, whose list it is, and everybody whom it is shared with. Microsoft does not say who they are';
  if (list.isShared === true) return 'everybody whom the list is shared with. Microsoft does not say who they are';
  return isOwnAlone(list) ? 'only you' : 'not known: Microsoft does not say whether the list is shared';
}
/** The list for flagged emails, or one of a kind that is not known. What is in it can only be ticked off. */
export const isOnlyTicked = ({ wellknownListName: kind }: Item) => kind !== 'none' && kind !== 'defaultList';

const STATUS = new Map([
  ['notStarted', 'open'],
  ['inProgress', 'in progress'],
  ['completed', 'done'],
  ['waitingOnOthers', 'waiting for others'],
  ['deferred', 'deferred'],
]);
export const statusOf = ({ status }: Item) => STATUS.get(String(status)) ?? 'not known';
export const isDone = ({ status }: Item) => status === 'completed';
export const importanceOf = ({ importance }: Item) => (['low', 'normal', 'high'].includes(String(importance)) ? String(importance) : 'not known');

/** The notes as plain text, with one kind of line break. */
export function notesOf({ body }: Item): string {
  const { content, contentType } = (body ?? {}) as { content?: unknown; contentType?: unknown };
  if (typeof content !== 'string') return '';
  return String(contentType).toLowerCase() === 'text' ? content.replace(/\r\n?/g, '\n') : plainOf(content, { withLinks: true });
}

/** A time as Microsoft gives it, cut to `YYYY-MM-DDTHH:MM`. Null where there is none, and undefined for one that cannot be read. */
function timeIn(value: unknown): { local: string; isUtc: boolean } | null | undefined {
  if (value === undefined || value === null) return null;
  const { dateTime, timeZone } = value as { dateTime?: unknown; timeZone?: unknown };
  const local = /^\d{4}-\d\d-\d\dT\d\d:\d\d/.exec(typeof dateTime === 'string' ? dateTime : '')?.[0];
  return local === undefined || dayOf(local.slice(0, 10)) === undefined ? undefined : { local, isUtc: timeZone === 'UTC' };
}

/**
 * The day of a task, which has no time of its own. Whether Microsoft keeps it as midnight UTC or as the midnight of the
 * person's zone is not proven, so both are read. Midnight by `clock` counts first, and otherwise the
 * midnight that is nearest, which is right from UTC-10 to UTC+13. Beyond that, as in American Samoa, Kiribati and the summer of the
 * Chatham Islands, it needs `clock`. Null for none, undefined where it is not known.
 */
export function dayIn(value: unknown, clock?: Clock): string | null | undefined {
  const time = timeIn(value);
  if (!time) return time;
  const { local, isUtc } = time;
  if (!isUtc || local.endsWith('T00:00')) return local.slice(0, 10);
  const instant = Date.parse(`${local}Z`);
  const there = clock?.(instant);
  // In some zones the clocks go forward at midnight, and such a day begins at 1:00.
  if (there !== undefined && there.slice(11) <= '01:00') return there.slice(0, 10);
  return isoDay(instant + (13 * DAY_MS) / 24);
}
export function dayShown(value: unknown, clock?: Clock): string {
  const day = dayIn(value, clock);
  return day === null ? 'none' : day === undefined ? 'not known' : withWeekday(day);
}

/** The reminder by this clock, or in UTC without one. Null for none, undefined where it is not known. */
export function reminderIn({ isReminderOn, reminderDateTime }: Item, clock?: Clock): string | null | undefined {
  if (isReminderOn !== true) return null;
  const time = timeIn(reminderDateTime);
  // One in another zone than UTC, which Microsoft was not asked for, is not guessed at.
  if (!time?.isUtc) return undefined;
  return clock ? clock(Date.parse(`${time.local}Z`)) : time.local;
}

/** For sorting: the earliest day first, and those without one last. */
export function byDay(a: { due?: string | null }, b: { due?: string | null }): number {
  const [first, second] = [a.due ?? '9999', b.due ?? '9999'];
  return first < second ? -1 : first > second ? 1 : 0;
}

/** All of a checklist, without which nobody could tell what is in it. */
export async function readSteps(graph: GraphClient, pass: string, listId: string, taskId: string): Promise<Item[]> {
  const { messages, isCut } = await listMessages(graph, pass, stepsPath(listId, taskId), { what: 'checklist items' });
  if (isCut) throw new GraphError('Microsoft Graph gave a checklist that is too long to look through');
  return messages;
}

export async function readItem(graph: GraphClient, pass: string, path: string): Promise<Item | undefined> {
  try {
    const item = (await (await graph.request(pass, 'GET', path)).json()) as Item;
    itemIdOf(item);
    return item;
  } catch (error) {
    if (error instanceof GraphError && error.status === 404) return undefined;
    throw error;
  }
}

// What follows is for the tools that save tasks, in To Do and in Planner.

// Of a title or an item, and the items of one task in one call. Our own choice of number.
export const MAX_TITLE = 255;
export const MAX_STEPS = 10;

export interface StepWish {
  text: string;
  done?: boolean;
  new_text?: string;
}

/** `refused` goes after "Entry 2 of ...", and `microsoftText` helps to choose. */
export const leave = (refused: string, reason: string, microsoftText = ''): LeftAlone => ({ refused, reason, ...(microsoftText ? { microsoftText } : {}) });
export const isLeftAlone = <T extends object>(found: T | LeftAlone): found is LeftAlone => 'refused' in found;

// What is wrong with an argument, never repeating it.

export function problemWithSteps(value: unknown, isNew: boolean): string | undefined {
  const wrong = `"checklist" must be a list of 1 to ${MAX_STEPS} items, each with "text", and with "done" or "new_text" where wanted.`;
  if (!Array.isArray(value) || value.length < 1 || value.length > MAX_STEPS) return wrong;
  const isText = (text: unknown) => isOneLine(text, MAX_TITLE) && text.trim() !== '';
  for (const entry of value as unknown[]) {
    if (typeof entry !== 'object' || entry === null) return wrong;
    const { text, done, new_text: next, ...others } = entry as Fields;
    if (Object.keys(others).length > 0 || !isText(text) || (done !== undefined && typeof done !== 'boolean') || (next !== undefined && !isText(next))) return wrong;
    if (isNew && next !== undefined) return '"new_text" is only for an item that is there already.';
  }
  return new Set((value as StepWish[]).map(({ text }) => text)).size < value.length ? '"checklist" names an item twice. Name each once.' : undefined;
}

/** What a task in To Do and one in Planner have in common. */
export function problemWithWords({ title, notes, due, start, done }: Fields): string | undefined {
  if (title !== undefined && !(isOneLine(title, MAX_TITLE) && title.trim() !== '')) return `"title" must be one line of text of at most ${MAX_TITLE} characters, and not empty.`;
  const long = notes === undefined ? undefined : problemWithBody(notes, '"notes"');
  if (long !== undefined) return long;
  if ([due, start].some((day) => day !== undefined && day !== '' && dayOf(day) === undefined)) return '"due" and "start" must be real days written as YYYY-MM-DD, or empty for none.';
  return done !== undefined && typeof done !== 'boolean' ? '"done" must be true or false.' : undefined;
}
