import type { LinkedAccount } from '../accounts/store.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { ToolFailure, type ReadTool } from '../tools.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { problemWithEventId, takesOnly } from './input.js';
import { AS_TEXT, listMessages, personOf, subjectOf, textOf } from './mail.js';
import { partsOf } from './read-mail.js';
import { inZone, timeZoneOf } from './time-zone.js';

/** GP-11. The approved list has none that only reads: that nothing is changed rests on GET requests alone. */
const PERMISSIONS = ['Calendars.ReadWrite'];

const MAX_DAYS = 31;
const PER_PART = 50;
const PAGE_SIZE = 100;
export const DAY_MS = 86_400_000;

const LIST_FIELDS = '$select=id,subject,start,end,isAllDay,isCancelled,isOnlineMeeting,sensitivity,type,seriesMasterId,location,organizer';
const FIELDS = `${LIST_FIELDS},isOrganizer,responseStatus,recurrence,attendees,body`;

type Event = Record<string, unknown>;

/** Midnight UTC of a real day written as `YYYY-MM-DD`. Undefined for anything else. */
export function dayOf(value: unknown): number | undefined {
  if (typeof value !== 'string' || !/^(?:19|20|21)\d\d-\d\d-\d\d$/.test(value)) return undefined;
  const time = Date.parse(value);
  // Written back, 30 February would come out as a day in March.
  return !Number.isNaN(time) && new Date(time).toISOString().startsWith(value) ? time : undefined;
}

export const isoDay = (time: number) => new Date(time).toISOString().slice(0, 10);

export function problemWithAccount({ type }: LinkedAccount): string | undefined {
  return type === 'personal' ? 'The calendar tools are for work accounts only.' : undefined;
}

/** What is wrong with the two days a tool looks between, both of them counted, or undefined. */
export function problemWithDays(first: unknown, last: unknown, most: number): string | undefined {
  const [from, to] = [dayOf(first), dayOf(last)];
  if (from === undefined || to === undefined) return '"first_day" and "last_day" must be real days written as YYYY-MM-DD.';
  if (to < from) return '"last_day" must not be before "first_day".';
  return (to - from) / DAY_MS >= most ? `One call covers at most ${most} days.` : undefined;
}

export function problemWithPart(part: unknown): string | undefined {
  return part === undefined || (Number.isSafeInteger(part) && Number(part) >= 1) ? undefined : '"part" must be a whole number, 1 or more.';
}

function eventIdOf({ id }: Event): string {
  if (typeof id !== 'string' || !id) throw new GraphError('Microsoft Graph gave an event without an ID');
  return id;
}

/** A local time as Microsoft gives it, cut to `YYYY-MM-DDTHH:MM`, and its zone. */
export function clockOf(value: unknown): { local: string; zone: string } {
  const { dateTime, timeZone } = (value ?? {}) as { dateTime?: unknown; timeZone?: unknown };
  const local = /^\d{4}-\d\d-\d\dT\d\d:\d\d/.exec(typeof dateTime === 'string' ? dateTime : '')?.[0];
  if (local === undefined || dayOf(local.slice(0, 10)) === undefined) throw new GraphError('Microsoft Graph gave an event without a usable time');
  return { local, zone: typeof timeZone === 'string' ? onOneLine(timeZone) : '' };
}

const WEEKDAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
export const withWeekday = (day: string) => `${WEEKDAYS[new Date(day).getUTCDay()]} ${day}`;

/** When an event is, in one line. `zone` is the one that was asked for: another is named. */
export function timeOf({ start, end, isAllDay }: Event, zone: string): string {
  const [from, to] = [clockOf(start), clockOf(end)];
  const [firstDay, firstHour] = [from.local.slice(0, 10), from.local.slice(11)];
  const [lastDay, lastHour] = [to.local.slice(0, 10), to.local.slice(11)];
  if (isAllDay === true && firstHour === '00:00' && lastHour === '00:00') {
    // It ends at the midnight after its last day.
    const last = isoDay(Date.parse(lastDay) - DAY_MS);
    return last > firstDay ? `${withWeekday(firstDay)} to ${withWeekday(last)}, all day` : `${withWeekday(firstDay)}, all day`;
  }
  const notes = [
    ...(isAllDay === true ? ['all day in another time zone'] : []),
    ...(to.local < from.local ? ['the clocks go back in between'] : []),
    ...(from.zone !== zone || to.zone !== zone ? [[...new Set([from.zone, to.zone])].map((name) => name || 'time zone not given').join(' and ')] : []),
  ];
  const until = lastDay === firstDay ? lastHour : `${withWeekday(lastDay)} ${lastHour}`;
  return `${withWeekday(firstDay)} ${firstHour} to ${until}${notes.length > 0 ? ` (${notes.join(', ')})` : ''}`;
}

/**
 * Whether only its time may be listed. Microsoft has two more marks than `private`, and what it does not mark counts as
 * private too.
 */
const isPrivate = ({ sensitivity }: Event) => sensitivity !== 'normal';

/** For each tool that marks an event as private, or takes the mark off. */
export const PRIVATE_INPUT = {
  type: 'boolean',
  description: 'True marks it as private: somebody who can see this calendar then sees only that the time is taken, unless they were given more. False takes the mark off.',
};
export const problemWithPrivate = (value: unknown) => (value === undefined || typeof value === 'boolean' ? undefined : '"private" must be true or false.');
export const markFor = (toBePrivate: boolean) => (toBePrivate ? 'private' : 'normal');

/** What to say where Microsoft's answer does not have the mark that was asked for, or undefined. */
export function checkOfMark({ sensitivity }: Event, wanted: boolean | undefined): string | undefined {
  if (wanted === undefined || sensitivity === markFor(wanted)) return undefined;
  return `Microsoft does not show that it is ${wanted ? 'marked as private' : 'no longer private'}: look at it in the calendar.`;
}

function placeOf({ location }: Event): string {
  const { displayName } = (location ?? {}) as { displayName?: unknown };
  return (typeof displayName === 'string' && onOneLine(displayName)) || 'none';
}

const DAY_NAMES = new Map(['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'].map((day) => [day, day.charAt(0).toUpperCase() + day.slice(1)]));
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const WHICH = ['first', 'second', 'third', 'fourth', 'last'];

/** How a series repeats, in words of our own. Anything Microsoft adds to its forms is told as not known. */
export function repeatsOf({ recurrence }: Event): string {
  const { pattern = {}, range = {} } = (recurrence ?? {}) as { pattern?: Record<string, unknown>; range?: Record<string, unknown> };
  const { type, interval, daysOfWeek, dayOfMonth, index, month } = pattern;
  const [, unit] = /^(?:absolute|relative)?(daily|weekly|monthly|yearly)$/i.exec(String(type)) ?? [];
  const word = { daily: 'day', weekly: 'week', monthly: 'month', yearly: 'year' }[unit?.toLowerCase() ?? ''];
  const days = Array.isArray(daysOfWeek) ? daysOfWeek.map((day) => DAY_NAMES.get(String(day).toLowerCase())) : [];
  const end =
    range.type === 'noEnd'
      ? ' with no end'
      : range.type === 'endDate' && dayOf(range.endDate) !== undefined
        ? ` until ${String(range.endDate)}`
        : range.type === 'numbered' && Number.isSafeInteger(range.numberOfOccurrences)
          ? `, ${String(range.numberOfOccurrences)} times`
          : undefined;
  const onDays = days.length > 0 && !days.includes(undefined) ? days.join(', ') : undefined;
  const which = WHICH.includes(String(index)) && onDays !== undefined ? `the ${String(index)} ${onDays}` : undefined;
  const dayNumber = Number.isSafeInteger(dayOfMonth) ? String(dayOfMonth) : undefined;
  const monthName = MONTHS[Number(month) - 1];
  // Undefined where a part of the rule is missing, so that never half of one is told.
  const on = {
    daily: '',
    weekly: onDays && ` on ${onDays}`,
    absoluteMonthly: dayNumber && ` on day ${dayNumber}`,
    relativeMonthly: which && ` on ${which}`,
    absoluteYearly: dayNumber && monthName && ` on ${monthName} ${dayNumber}`,
    relativeYearly: which && monthName && ` on ${which} of ${monthName}`,
  }[String(type)];
  if (!word || !Number.isSafeInteger(interval) || on === undefined || end === undefined || dayOf(range.startDate) === undefined) {
    return 'in a way that is not known here';
  }
  return `every ${interval === 1 ? word : `${String(interval)} ${word}s`}${on}, from ${String(range.startDate)}${end}`;
}

/** What it says of the series it belongs to, if any (SRC-60). */
function seriesOf(event: Event): string[] {
  const { type, seriesMasterId } = event;
  if (type === 'seriesMaster') return [`Series: the whole series, which repeats ${repeatsOf(event)}`];
  if (type !== 'occurrence' && type !== 'exception' && !seriesMasterId) return [];
  const id = typeof seriesMasterId === 'string' && seriesMasterId ? onOneLine(seriesMasterId) : 'not given';
  return [`Series: one date of a repeating event (series ID: ${id})`];
}

const organizerOf = ({ organizer }: Event) => personOf(organizer) ?? 'not given';

/** One event of the list. */
function describe(event: Event, number: number, zone: string): string {
  const time = `${number}. ${timeOf(event, zone)}`;
  // Its ID as well, without which nobody could ask for the rest.
  const id = `Event ID: ${onOneLine(eventIdOf(event))}`;
  if (isPrivate(event)) return [time, 'Private entry', id].join('\n');
  return [
    time,
    ...(event.isCancelled === true ? ['Cancelled by its organizer'] : []),
    `Subject: ${subjectOf(event)}`,
    `Place: ${placeOf(event)}`,
    `Organizer: ${organizerOf(event)}`,
    ...seriesOf(event),
    id,
  ].join('\n');
}

const ANSWERS = new Map([
  ['none', 'no answer yet'],
  ['notResponded', 'no answer yet'],
  ['accepted', 'accepted'],
  ['tentativelyAccepted', 'tentative'],
  ['declined', 'declined'],
  ['organizer', 'organizer'],
]);
export const answerOf = (status: unknown) => ANSWERS.get(String((status as { response?: unknown } | null | undefined)?.response)) ?? 'answer not known';

const KINDS = new Map([['required', 'Required'], ['optional', 'Optional'], ['resource', 'Room']]);

/** Everyone on it, one kind on each line. */
function peopleOf({ attendees }: Event): string[] {
  // Never "none" for a list that did not come.
  if (!Array.isArray(attendees)) return ['People: not known'];
  const lines = new Map<string, string[]>();
  for (const entry of attendees as Record<string, unknown>[]) {
    const kind = KINDS.get(String(entry.type)) ?? 'Others';
    lines.set(kind, [...(lines.get(kind) ?? []), `${personOf(entry) ?? '(no name)'} (${answerOf(entry.status)})`]);
  }
  if (lines.size === 0) return ['People: nobody else'];
  return [...lines].map(([kind, people]) => `${kind}: ${people.join(', ')}`);
}

/** Everything about one event but its text, one line each. */
function headOf(event: Event, zone: string): string {
  return [
    `Event ID: ${onOneLine(eventIdOf(event))}`,
    `Time: ${timeOf(event, zone)}`,
    ...(isPrivate(event) ? ['Marked as private'] : []),
    ...(event.isCancelled === true ? ['Cancelled by its organizer'] : []),
    `Subject: ${subjectOf(event)}`,
    `Place: ${placeOf(event)}`,
    `Online meeting: ${event.isOnlineMeeting === true ? 'yes' : 'no'}`,
    `Organizer: ${event.isOrganizer === true ? 'this account' : organizerOf(event)}`,
    ...(event.isOrganizer === true ? [] : [`Answer of this account: ${answerOf(event.responseStatus)}`]),
    ...seriesOf(event),
    ...peopleOf(event),
  ].join('\n');
}

/** The zone the times of an answer are in, the wish for it, and what the answer says of it. The name is Microsoft's, so it is wrapped. */
export async function zoneFor(graph: GraphClient, personId: string, account: LinkedAccount) {
  const zone = await timeZoneOf(graph, personId, account);
  return zone === undefined
    ? { zone: 'UTC', prefer: undefined, own: "The mailbox's time zone could not be read, so times are in UTC.", named: [] }
    : { zone, prefer: inZone(zone), own: "Times are in the mailbox's own time zone.", named: [`Time zone: ${zone}`] };
}

/** cec_list_events. It exists only on a copy where the calendar is switched on: see `createApp`. */
export function listEventsTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_list_events',
    title: 'Calendar: list events',
    description: `Lists the events in the calendar of one linked account between two days. It gives the time, subject, place and organizer of each, and its event ID for cec_read_event, at most ${MAX_DAYS} days in one call and ${PER_PART} events at a time. Each date of a repeating event is listed by itself. An entry marked private is listed by its time alone. Changes nothing.`,
    input: {
      first_day: { type: 'string', description: "The first day, as YYYY-MM-DD, in the mailbox's own time zone." },
      last_day: { type: 'string', description: `The last day, written in the same way and listed as well. At most ${MAX_DAYS} days in all.` },
      part: { type: 'integer', minimum: 1, description: `Which ${PER_PART} events of a long list. The first if not given.` },
    },
    required: ['first_day', 'last_day'],
    problemWith({ first_day: first, last_day: last, part, ...others }, account) {
      const problem = problemWithAccount(account);
      if (problem !== undefined) return problem;
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'first_day', 'last_day', 'part'], true);
      return problemWithDays(first, last, MAX_DAYS) ?? problemWithPart(part);
    },

    async read(account, args, personId) {
      const { first_day: first, last_day: last, part = 1 } = args as { first_day: string; last_day: string; part?: number };
      const pass = await graph.passFor(personId, account, PERMISSIONS, 'Nothing was read.');
      const { zone, prefer, own, named } = await zoneFor(graph, personId, account);
      // Microsoft takes moments, and the mailbox's zone has a name of Microsoft's own that gives none. So a day more is
      // asked for on each side, two at the end as the last day counts, and the local times decide.
      const query = `startDateTime=${isoDay(Date.parse(first) - DAY_MS)}T00:00:00Z&endDateTime=${isoDay(Date.parse(last) + 2 * DAY_MS)}T00:00:00Z`;
      const [begins, ends] = [`${first}T00:00`, `${isoDay(Date.parse(last) + DAY_MS)}T00:00`];
      const isWanted = ({ start, end }: Event) => {
        const [from, to] = [clockOf(start).local, clockOf(end).local];
        // One without length at the very start of the first day counts too.
        return from < ends && (to > begins || from >= begins);
      };
      const before = (part - 1) * PER_PART;
      try {
        const { messages: events, isCut } = await listMessages(
          graph,
          pass,
          `/me/calendarView?${query}&${LIST_FIELDS}&$orderby=${encodeURIComponent('start/dateTime')}&$top=${PAGE_SIZE}`,
          { prefer, what: 'events', isEnough: (soFar) => soFar.filter(isWanted).length > before + PER_PART },
        );
        const wanted = events.filter(isWanted);
        const given = wanted.slice(before, before + PER_PART);
        const hasNext = wanted.length > before + PER_PART;
        // Never "none" where Microsoft had more than was looked through.
        const cut = isCut && !hasNext ? ['There are too many to look through, so some may be missing: ask for fewer days.'] : [];
        if (given.length === 0 && part > 1 && !isCut) return { refused: 'There is no such part.' };
        const found =
          given.length === 0
            ? `No event found on these days in the calendar of "${account.alias}".`
            : `${given.length} event${given.length === 1 ? '' : 's'} in the calendar of "${account.alias}", earliest first.`;
        const more = hasNext ? [`There are more than these: call again with part ${part + 1} for the next.`] : [];
        return {
          itemIds: given.map(eventIdOf),
          text: [found, ...more, ...cut, own].join(' '),
          ...(given.length > 0
            ? { microsoftText: [...named, ...given.map((event, index) => describe(event, before + index + 1, zone))].join('\n\n') }
            : {}),
        };
      } catch (error) {
        throw new ToolFailure('Microsoft did not give the events. Nothing was changed.', reasonOf(error));
      }
    },
  };
}

/** cec_read_event. It exists only on a copy where the calendar is switched on: see `createApp`. */
export function readEventTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_read_event',
    title: 'Calendar: read an event',
    description:
      'Opens one event in the calendar of a linked account. It gives the time, place, organizer, people with their answers, and the text. With a series ID it opens the whole series and says how it repeats. A long text comes in parts. Changes nothing, and answers no invitation.',
    input: {
      event_id: { type: 'string', description: 'The event ID or series ID, exactly as cec_list_events gives it.' },
      part: { type: 'integer', minimum: 1, description: 'Which part of a long text. The first if not given.' },
    },
    required: ['event_id'],
    problemWith({ event_id: id, part, ...others }, account) {
      const problem = problemWithAccount(account);
      if (problem !== undefined) return problem;
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'event_id', 'part'], true);
      return problemWithEventId(id) ?? problemWithPart(part);
    },

    async read(account, args, personId) {
      const { event_id: id, part = 1 } = args as { event_id: string; part?: number };
      const pass = await graph.passFor(personId, account, PERMISSIONS, 'Nothing was read.');
      const { zone, prefer, own, named } = await zoneFor(graph, personId, account);
      try {
        const wishes = [AS_TEXT, ...(prefer ? [prefer] : [])].join(', ');
        const answer = await graph.request(pass, 'GET', `/me/events/${encodeURIComponent(id)}?${FIELDS}`, undefined, wishes);
        const event = (await answer.json()) as Event;
        const parts = partsOf([{ head: [...named, headOf(event, zone)].join('\n'), text: textOf(event.body) }], '');
        const microsoftText = parts[part - 1];
        if (microsoftText === undefined) return { refused: parts.length === 1 ? 'There is only 1 part.' : `There are only ${parts.length} parts.` };
        const next = part < parts.length ? ` Call again with part ${part + 1} for the next.` : '';
        const which = parts.length === 1 ? '' : ` Part ${part} of ${parts.length}.${next}`;
        return { itemIds: [eventIdOf(event)], text: `1 event in the calendar of "${account.alias}".${which} ${own}`, microsoftText };
      } catch (error) {
        if (error instanceof GraphError && error.status === 404) {
          return { refused: `There is no event with this ID in the calendar of "${account.alias}".` };
        }
        throw new ToolFailure('Microsoft did not give the event. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
