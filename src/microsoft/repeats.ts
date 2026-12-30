import { DAY_MS, dayOf, isoDay, repeatsOf, withWeekday } from './calendar.js';

/** How a new event repeats, as Claude gives it. */
export interface Repeats {
  every: 'day' | 'week' | 'month';
  interval?: number;
  on?: string[];
  until?: string;
  times?: number;
}

const DAYS = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
const FIELDS = ['every', 'interval', 'on', 'until', 'times'];
const MAX_INTERVAL = 99;
/** No year has more dates than this. */
const MAX_TIMES = 366;

export const REPEATS_INPUT = {
  type: 'object',
  description: 'Only when the event is to repeat. It always has an end, "until" or "times", at most one year from today.',
  properties: {
    every: { type: 'string', enum: ['day', 'week', 'month'], description: 'With "month" it is on the day of the month of the start.' },
    interval: { type: 'integer', minimum: 1, maximum: MAX_INTERVAL, description: '2 for every second day, week or month. 1 if not given.' },
    on: { type: 'array', items: { type: 'string', enum: DAYS }, minItems: 1, description: 'With "week": its days, that of the start among them. The day of the start if not given.' },
    until: { type: 'string', description: 'The last day it may be on, as YYYY-MM-DD.' },
    times: { type: 'integer', minimum: 2, maximum: MAX_TIMES, description: 'How many dates there are in all, the first one included.' },
  },
  required: ['every'],
  additionalProperties: false,
};

const weekdayOf = (time: number) => DAYS[new Date(time).getUTCDay()] ?? '';

/** Its dates, earliest first and without an end, counted as Microsoft does: weeks begin on Monday, as `recurrenceOf` says. */
function* datesFrom(first: number, { every, interval = 1, on = [weekdayOf(first)] }: Repeats): Generator<number> {
  const start = new Date(first);
  const monday = first - ((start.getUTCDay() + 6) % 7) * DAY_MS;
  for (let round = 0; ; round += interval) {
    if (every === 'day') {
      yield first + round * DAY_MS;
    } else if (every === 'week') {
      for (let day = 0; day < 7; day += 1) {
        const date = monday + (round * 7 + day) * DAY_MS;
        if (date >= first && on.includes(weekdayOf(date))) yield date;
      }
    } else {
      const [year, month] = [start.getUTCFullYear(), start.getUTCMonth() + round];
      // That a shorter month has it on its last day is assumed of Microsoft.
      const lastOfMonth = new Date(Date.UTC(year, month + 1, 0)).getUTCDate();
      yield Date.UTC(year, month, Math.min(start.getUTCDate(), lastOfMonth));
    }
  }
}

/** The dates up to its end, and none after `limit`. `isOver` says that there would be. */
function datesOf(start: string, repeats: Repeats, limit = '9999-12-31'): { dates: string[]; isOver: boolean } {
  const { until, times = Infinity } = repeats;
  const dates: string[] = [];
  for (const time of datesFrom(Date.parse(start.slice(0, 10)), repeats)) {
    const date = isoDay(time);
    if (dates.length === times || (until !== undefined && date > until)) break;
    if (date > limit) return { dates, isOver: true };
    dates.push(date);
  }
  return { dates, isOver: until !== undefined && until > limit };
}

/** What is wrong with it, or undefined. `start` is a real local time, and `today` the day it is there now. */
export function problemWithRepeats(value: unknown, start: string, today: string): string | undefined {
  if (value === null || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some((name) => !FIELDS.includes(name))) {
    return '"repeats" must hold "every", with "until" or "times", and may hold "interval" and "on". Nothing else.';
  }
  const { every, interval = 1, on, until, times } = value as Record<string, unknown>;
  if (every !== 'day' && every !== 'week' && every !== 'month') return '"every" must be day, week or month.';
  if (!Number.isSafeInteger(interval) || Number(interval) < 1 || Number(interval) > MAX_INTERVAL) return `"interval" must be a whole number from 1 to ${MAX_INTERVAL}.`;
  if (on !== undefined) {
    if (every !== 'week') return '"on" goes with "every": "week" only.';
    if (!Array.isArray(on) || on.length === 0 || new Set(on).size < on.length || on.some((day) => !DAYS.includes(day as string))) {
      return '"on" must be a list of days such as monday, each once.';
    }
    if (!on.includes(weekdayOf(Date.parse(start.slice(0, 10))))) return 'The day of the start must be among the days in "on".';
  }
  if ((until === undefined) === (times === undefined)) return 'A repeating event needs an end: give "until" or "times", and not both.';
  if (until !== undefined && dayOf(until) === undefined) return '"until" must be a real day written as YYYY-MM-DD.';
  if (times !== undefined && (!Number.isSafeInteger(times) || Number(times) < 2 || Number(times) > MAX_TIMES)) {
    return `"times" must be a whole number from 2 to ${MAX_TIMES}.`;
  }
  // From today and not from the first date, which is the stricter reading. The same day of the
  // next year, compared as text, so that 29 February needs no care.
  const limit = `${Number(today.slice(0, 4)) + 1}${today.slice(4)}`;
  const { dates, isOver } = datesOf(start, value as Repeats, limit);
  if (isOver) return 'A repeating event ends at most one year ahead, counted from today.';
  return dates.length < 2 ? 'With this end there is only one date, so it does not repeat.' : undefined;
}

/** As Microsoft takes it. */
export function recurrenceOf({ every, interval = 1, on, until, times }: Repeats, start: string, timeZone: string) {
  const startDate = start.slice(0, 10);
  const pattern = {
    day: { type: 'daily', interval },
    week: { type: 'weekly', interval, daysOfWeek: on ?? [weekdayOf(Date.parse(startDate))], firstDayOfWeek: 'monday' },
    month: { type: 'absoluteMonthly', interval, dayOfMonth: Number(startDate.slice(8)) },
  }[every];
  const end = until === undefined ? { type: 'numbered', numberOfOccurrences: times } : { type: 'endDate', endDate: until };
  return { pattern, range: { ...end, startDate, recurrenceTimeZone: timeZone } };
}

/** The same in words for the card, with how many dates that makes. */
export function wordsOf(repeats: Repeats, start: string): string {
  const { dates } = datesOf(start, repeats);
  const isLate = repeats.every === 'month' && Number(start.slice(8, 10)) > 28;
  const last = `${dates.length} dates, the last on ${withWeekday(dates.at(-1) ?? '')}`;
  return `${repeatsOf({ recurrence: recurrenceOf(repeats, start, '') })}: ${last}${isLate ? ' (on the last day of a shorter month)' : ''}`;
}
