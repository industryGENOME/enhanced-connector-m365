import type { LinkedAccount } from '../accounts/store.js';
import { NotBegun, ToolFailure, type Refusal } from '../tools.js';
import { clockOf, DAY_MS, dayOf, isoDay, withWeekday, zoneFor } from './calendar.js';
import { reasonOf, type GraphClient } from './graph.js';
import { listMessages } from './mail.js';
import { addressIn, eventPath, isSelf, momentOf, readEvent, type KnownEvent } from './own-event.js';
import { inZone } from './time-zone.js';

/**
 * How far the dates of a series are looked for: to the end of the third year after this one or that of its start, under the
 * five years that Microsoft takes for a calendar view. Our own choice of number.
 */
const YEARS_AHEAD = 3;
/** A date of a series may have been moved to before its first one. */
const DAYS_BEFORE = 31;
const PAGE_SIZE = 100;

/** The most days from one date of a series to the next, for an interval of 1. */
const STEPS = new Map([['daily', 1], ['weekly', 7], ['absoluteMonthly', 31], ['relativeMonthly', 35], ['absoluteYearly', 366], ['relativeYearly', 371]]);

const OVER: Refusal = { refused: 'This meeting is over.' };

type Attendee = Record<string, unknown>;

/** What is still to come of a whole series. */
interface ToCome {
  /** Its dates, in words. */
  dates: string;
  /** Those who are on a date of it and not on the series. */
  added: Attendee[];
  /** Whether every date was looked at, with everybody on it, so that nobody else can have been added. */
  hasAll: boolean;
}

/** A meeting that is not over, as the card shows it. */
export interface StillAhead {
  /** With its times in the mailbox's own zone. */
  found: KnownEvent;
  /** For a whole series alone. */
  toCome?: ToCome;
  /** Whether its start, or the first date of a series, is past. */
  hasBegun: boolean;
}

interface Recurrence {
  pattern?: Record<string, unknown>;
  range?: Record<string, unknown>;
}
const recurrenceOf = ({ event }: KnownEvent) => (event.recurrence ?? {}) as Recurrence;

/** A day by which a series has ended for certain. No number where that cannot be told. */
function endedBy(series: KnownEvent): number {
  const { pattern = {}, range = {} } = recurrenceOf(series);
  if (range.type === 'endDate') return dayOf(range.endDate) ?? NaN;
  if (range.type !== 'numbered') return NaN;
  const step = STEPS.get(String(pattern.type)) ?? NaN;
  return (dayOf(range.startDate) ?? NaN) + step * Number(pattern.interval) * Number(range.numberOfOccurrences) * DAY_MS;
}

/** What of a series is not over, or undefined where there is nothing left. */
async function lookAtDates(graph: GraphClient, pass: string, account: LinkedAccount, series: KnownEvent, startsAt: number, prefer: string | undefined): Promise<ToCome | undefined> {
  const now = Date.now();
  const from = Math.max(now, startsAt - DAYS_BEFORE * DAY_MS);
  // The end of a year, because it is on the card, which must not change from one day to the next.
  const until = Date.UTC(new Date(Math.max(now, startsAt)).getUTCFullYear() + YEARS_AHEAD + 1, 0, 1);
  const hasNoEnd = recurrenceOf(series).range?.type === 'noEnd';
  const { messages, isCut } = await listMessages(
    graph,
    pass,
    `${eventPath(series.id)}/instances?startDateTime=${new Date(from).toISOString()}&endDateTime=${new Date(until).toISOString()}&$select=id,start,end,isCancelled,attendees&$top=${PAGE_SIZE}`,
    // How many there are is not told of one without an end, so its first page is enough.
    { prefer, what: 'dates', isEnough: () => hasNoEnd },
  );
  const dates = messages.filter(({ isCancelled }) => isCancelled !== true);
  if (dates.length === 0 && !isCut) return undefined;

  const known = new Set((series.attendees ?? []).map(addressIn));
  const added = new Map<string, Attendee>();
  for (const entry of dates.flatMap(({ attendees }) => (Array.isArray(attendees) ? (attendees as Attendee[]) : []))) {
    if (!known.has(addressIn(entry)) && !isSelf(account, entry)) added.set(addressIn(entry), entry);
  }
  const isWhole = !isCut && endedBy(series) < until;
  const inWords = () => {
    if (hasNoEnd) return 'every date from now on, as it has no end';
    const days = dates.map(({ start }) => clockOf(start).local.slice(0, 10)).sort();
    const [first, last] = [days[0], days.at(-1)];
    if (first === undefined || last === undefined || isCut) return `more than ${days.length} dates`;
    const [count, which] = days.length === 1 ? ['1 date', `on ${withWeekday(first)}`] : [`${days.length} dates`, `the first on ${withWeekday(first)}, the last on ${withWeekday(last)}`];
    // Never as if these were all where there may be more.
    return isWhole ? `${count}, ${which}` : `${count} up to ${isoDay(until - DAY_MS)}, and there may be more after that: ${which}`;
  };
  return { dates: inWords(), added: [...added.values()], hasAll: isWhole && startsAt >= now && dates.every(({ attendees }) => Array.isArray(attendees)) };
}

/**
 * A meeting for the card, or why it is left alone: what `refusalFor` says, or that it is over. Nothing here changes
 * anything.
 */
export async function lookAhead(
  graph: GraphClient,
  pass: string,
  personId: string,
  account: LinkedAccount,
  id: string,
  refusalFor: (found: KnownEvent) => Refusal | undefined,
): Promise<StillAhead | Refusal> {
  // First in UTC, because the mailbox's zone has a name of Microsoft's own, which does not tell the moment.
  const inUtc = await readEvent(graph, pass, account, id, inZone('UTC'));
  if ('refused' in inUtc) return inUtc;
  const refusal = refusalFor(inUtc);
  if (refusal) return refusal;
  const isSeries = inUtc.kind === 'series';
  let ahead: Omit<StillAhead, 'found'>;
  let prefer: string | undefined;
  try {
    const startsAt = momentOf(inUtc.event.start);
    if (!isSeries && momentOf(inUtc.event.end) <= Date.now()) return OVER;
    ({ prefer } = await zoneFor(graph, personId, account));
    const toCome = isSeries ? await lookAtDates(graph, pass, account, inUtc, startsAt, prefer) : undefined;
    if (isSeries && !toCome) return OVER;
    ahead = { hasBegun: startsAt < Date.now(), toCome };
  } catch (error) {
    if (error instanceof ToolFailure) throw error;
    throw new NotBegun('Microsoft did not give the dates of the meeting as they were asked for. Nothing was done.', reasonOf(error));
  }
  // Last of all, so that at a press as little as possible comes between this look and what is done.
  const found = await readEvent(graph, pass, account, id, prefer);
  return 'refused' in found ? found : (refusalFor(found) ?? { found, ...ahead });
}
