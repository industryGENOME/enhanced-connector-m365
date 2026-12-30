import { ToolFailure, type ReadTool } from '../tools.js';
import { clockOf, DAY_MS, isoDay, problemWithAccount, problemWithDays, withWeekday, zoneFor } from './calendar.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { problemWithAddresses, takesOnly } from './input.js';
import { lookUpPeople, PEOPLE_PERMISSIONS, type Person } from './people.js';

/** GP-06 to know who is in the firm and GP-11 for free and busy times. GP-12 is for suggested times alone. */
const PERMISSIONS = [...PEOPLE_PERMISSIONS, 'Calendars.ReadWrite'];
const SUGGESTING = 'Calendars.Read.Shared';

/** As many as Microsoft takes in one request. */
const MAX_COLLEAGUES = 20;
/** Our own choice of number. */
const MAX_DAYS = 14;
const MAX_SUGGESTED = 10;
const [SHORTEST, LONGEST] = [15, 480];
const HALF_HOUR = 1_800_000;
/** No time zone is further from UTC than this, on either side. */
const FURTHEST = 14 * 3_600_000;

type Entry = Record<string, unknown>;

/** The days that are asked about, `after` being the one after the last, and the zone their times are in. */
interface Span {
  first: string;
  after: string;
  zone: string;
  prefer: string | undefined;
}

/** All that is ever taken over from an entry in a colleague's calendar. */
interface Taken {
  status: string;
  from: string;
  to: string;
  zone: string;
}

const STATUSES = new Map([
  ['free', 'free'],
  ['tentative', 'tentative'],
  ['busy', 'busy'],
  ['oof', 'out of office'],
  ['workingElsewhere', 'working elsewhere'],
]);

/** The status in our own words, and the times. Subject, place and all else that Microsoft may send stay behind here. */
function takenOf({ status, start, end }: Entry): Taken {
  const [from, to] = [clockOf(start), clockOf(end)];
  if (from.zone !== to.zone) throw new GraphError('Microsoft Graph gave a time in two time zones');
  return { status: STATUSES.get(String(status)) ?? 'not free, status not known', from: from.local, to: to.local, zone: from.zone };
}

/** What Microsoft tells of one calendar, or undefined where that cannot be known. Never an empty list for want of an answer. */
function takenIn({ error, scheduleItems, availabilityView }: Entry): Taken[] | undefined {
  if (error || !Array.isArray(scheduleItems)) return undefined;
  // The short form has a sign for each half hour. When it alone says that somebody is busy, the entries are missing.
  if (scheduleItems.length === 0 && !/^0+$/.test(String(availabilityView))) return undefined;
  return (scheduleItems as Entry[]).map(takenOf).filter(({ status }) => status !== 'free');
}

const midnight = (day: string, timeZone: string) => ({ dateTime: `${day}T00:00:00`, timeZone });

/** Free and busy times by address, in small letters. A POST that only looks: Microsoft takes the question this way. */
async function askTaken(graph: GraphClient, pass: string, addresses: readonly string[], { first, after, zone, prefer }: Span) {
  const question = { schedules: addresses, startTime: midnight(first, zone), endTime: midnight(after, zone), availabilityViewInterval: 30 };
  const { value } = (await (await graph.request(pass, 'POST', '/me/calendar/getSchedule', question, prefer)).json()) as { value?: unknown };
  if (!Array.isArray(value)) throw new GraphError('Microsoft Graph gave no list of free and busy times');
  return new Map((value as Entry[]).map((schedule) => [String(schedule.scheduleId).toLowerCase(), takenIn(schedule)]));
}

/** One line for each day on which something is, with what follows at once and has the same status in one piece. */
function linesOf(taken: readonly Taken[], { first, after, zone }: Span): string[] {
  const lines: string[] = [];
  for (const other of [...new Set([zone, ...taken.map((entry) => entry.zone)])]) {
    const inZone = taken.filter((entry) => entry.zone === other).sort((a, b) => (a.from < b.from ? -1 : 1));
    // In another zone than was asked for the days begin at another time, so one more is looked at on each side.
    const wider = other === zone ? 0 : DAY_MS;
    for (let day = Date.parse(first) - wider; day < Date.parse(after) + wider; day += DAY_MS) {
      const [begins, ends] = [`${isoDay(day)}T00:00`, `${isoDay(day + DAY_MS)}T00:00`];
      const pieces: { status: string; from: string; to: string; note: string }[] = [];
      for (const { status, from, to } of inZone) {
        const goesBack = to < from;
        if (goesBack ? from < begins || from >= ends : from >= ends || to <= begins) continue;
        const piece = {
          status,
          from: from < begins ? '00:00' : from.slice(11),
          to: to >= ends ? '24:00' : to.slice(11),
          note: goesBack ? ' (the clocks go back in between)' : '',
        };
        const last = pieces.findLast((earlier) => earlier.status === status);
        if (last && !last.note && !piece.note && piece.from <= last.to) last.to = piece.to > last.to ? piece.to : last.to;
        else pieces.push(piece);
      }
      if (pieces.length === 0) continue;
      const told = pieces.map(({ status, from, to, note }) => (from === '00:00' && to === '24:00' ? `${status} all day` : `${status} ${from} to ${to}${note}`));
      lines.push(`${withWeekday(isoDay(day))}${other === zone ? '' : ` (${other || 'time zone not given'})`}: ${told.join(', ')}`);
    }
  }
  return lines;
}

interface Wish {
  minutes: number;
  anyHour: boolean;
}

const isFree = (availability: unknown) => availability === 'free' || availability === 'workingElsewhere';

/**
 * Times at which Microsoft finds this account and all of these free, earliest first, and how many more it gave without
 * saying whether everybody is. A POST that only looks.
 */
async function askSuggested(graph: GraphClient, pass: string, people: readonly Person[], { first, after, zone, prefer }: Span, { minutes, anyHour }: Wish) {
  const now = Date.now();
  // The first day may have begun: the mailbox's zone has a name that gives no distance from UTC, so now is told in UTC.
  // Whatever Microsoft then finds before that day is left out below.
  const mayHaveBegun = now > Date.parse(first) - FURTHEST;
  const soon = new Date(Math.ceil(now / HALF_HOUR) * HALF_HOUR).toISOString().slice(0, 19);
  const question = {
    attendees: people.map(({ address }) => ({ type: 'required', emailAddress: { address } })),
    timeConstraint: {
      activityDomain: anyHour ? 'unrestricted' : 'work',
      timeSlots: [{ start: mayHaveBegun ? { dateTime: soon, timeZone: 'UTC' } : midnight(first, zone), end: midnight(after, zone) }],
    },
    meetingDuration: `PT${minutes}M`,
    // More than are told, as some may be left out.
    maxCandidates: 50,
    isOrganizerOptional: false,
    returnSuggestionReasons: false,
    minimumAttendeePercentage: 100,
  };
  const answer = (await (await graph.request(pass, 'POST', '/me/findMeetingTimes', question, prefer)).json()) as Entry;
  if (!Array.isArray(answer.meetingTimeSuggestions)) throw new GraphError('Microsoft Graph gave no list of suggested times');
  const suggestions = (answer.meetingTimeSuggestions as Entry[]).map(({ organizerAvailability, attendeeAvailability, meetingTimeSlot }) => {
    const attendees = Array.isArray(attendeeAvailability) ? (attendeeAvailability as Entry[]).map(({ availability }) => availability) : [];
    const said = [organizerAvailability, ...attendees];
    return { meetingTimeSlot, isSaid: attendees.length >= people.length && !said.includes(undefined), isForAll: said.every(isFree) };
  });
  const slots = suggestions
    .filter(({ isSaid, isForAll }) => isSaid && isForAll)
    .map(({ meetingTimeSlot }) => {
      const { start, end } = (meetingTimeSlot ?? {}) as Entry;
      return takenOf({ start, end });
    })
    .sort((a, b) => (a.from < b.from ? -1 : 1));
  // In another zone there is no telling which of them are before the first day.
  if (mayHaveBegun && slots.some((slot) => slot.zone !== zone)) throw new GraphError('Microsoft Graph gave suggested times in another time zone');
  const times = slots
    .filter((slot) => slot.zone !== zone || slot.from >= `${first}T00:00`)
    .slice(0, MAX_SUGGESTED)
    .map(({ from, to, zone: other }) => {
      const until = to.slice(0, 10) === from.slice(0, 10) ? to.slice(11) : `${withWeekday(to.slice(0, 10))} ${to.slice(11)}`;
      return `${withWeekday(from.slice(0, 10))} ${from.slice(11)} to ${until}${other === zone ? '' : ` (${other || 'time zone not given'})`}`;
    });
  return { times, unsaid: suggestions.filter(({ isSaid }) => !isSaid).length };
}

/** Why someone's calendar is not known, without who it is. */
const UNKNOWN = {
  none: "is not in the firm's directory",
  several: "matches more than one person in the firm's directory",
  guest: 'is a guest, not someone in the firm',
};

/** cec_find_times. It exists only on a copy where the calendar is switched on: see `createApp`. */
export function findTimesTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_find_times',
    title: 'Calendar: find free times',
    description: `Tells when colleagues are free or busy, and suggests times for a meeting with them. It takes up to ${MAX_COLLEAGUES} people of the firm and at most ${MAX_DAYS} days, and gives only their status and its times, never what is in their calendars. With "minutes" it also suggests times when this account and all of them are free, within working hours unless "any_hour" is true. The calendar of someone outside the firm is not known. Changes nothing and invites nobody.`,
    input: {
      people: { type: 'array', items: { type: 'string' }, minItems: 1, maxItems: MAX_COLLEAGUES, description: 'The email addresses of the colleagues. cec_find_people gives them.' },
      first_day: { type: 'string', description: "The first day, as YYYY-MM-DD, in the mailbox's own time zone." },
      last_day: { type: 'string', description: `The last day, written in the same way and looked at as well. At most ${MAX_DAYS} days in all.` },
      minutes: { type: 'integer', minimum: SHORTEST, maximum: LONGEST, description: 'How long the meeting is to be. Leave it out for no suggestions.' },
      any_hour: { type: 'boolean', description: 'True to suggest times outside working hours as well. Only when the person asks for that.' },
    },
    required: ['people', 'first_day', 'last_day'],
    problemWith({ people, first_day: first, last_day: last, minutes, any_hour: anyHour, ...others }, account) {
      const problem = problemWithAccount(account);
      if (problem !== undefined) return problem;
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'people', 'first_day', 'last_day', 'minutes', 'any_hour'], true);
      const wrong = problemWithAddresses('people', people, MAX_COLLEAGUES) ?? problemWithDays(first, last, MAX_DAYS);
      if (wrong !== undefined) return wrong;
      const addresses = (people as string[]).map((address) => address.toLowerCase());
      if (new Set(addresses).size < addresses.length) return 'Somebody is named twice. Give each address once.';
      if (anyHour !== undefined && typeof anyHour !== 'boolean') return '"any_hour" must be true or false.';
      if (minutes === undefined) return anyHour === undefined ? undefined : '"any_hour" needs "minutes".';
      if (!Number.isSafeInteger(minutes) || Number(minutes) < SHORTEST || Number(minutes) > LONGEST) {
        return `"minutes" must be a whole number from ${SHORTEST} to ${LONGEST}.`;
      }
      return Date.parse(String(last)) + DAY_MS + FURTHEST <= Date.now() ? 'Times can only be suggested for days to come.' : undefined;
    },

    async read(account, args, personId) {
      const { people, first_day: first, last_day: last, minutes, any_hour: anyHour = false } = args as {
        people: string[];
        first_day: string;
        last_day: string;
        minutes?: number;
        any_hour?: boolean;
      };
      const pass = await graph.passFor(personId, account, minutes === undefined ? PERMISSIONS : [...PERMISSIONS, SUGGESTING], 'Nothing was read.');
      try {
        const found = await lookUpPeople(graph, pass, people);
        const colleagues = new Map<string, Person>();
        const unknown: string[] = [];
        for (const [index, person] of found.entries()) {
          const why = typeof person === 'string' ? person : person.isGuest ? 'guest' : undefined;
          if (why !== undefined) unknown.push(`Entry ${index + 1} of "people" ${UNKNOWN[why]}, so their calendar is not known.`);
          // By ID, as one person can have two addresses.
          else if (typeof person !== 'string') colleagues.set(person.id, person);
        }
        const all = [...colleagues.values()];
        // Microsoft is not asked about anybody outside: it may know their calendar from another firm.
        if (all.length === 0) return { itemIds: [], text: unknown.join(' ') };

        const { zone, prefer, own, named } = await zoneFor(graph, personId, account);
        const span: Span = { first, after: isoDay(Date.parse(last) + DAY_MS), zone, prefer };
        const taken = await askTaken(graph, pass, all.map(({ address }) => address), span);
        const takenBy = (person: Person) => taken.get(person.address.toLowerCase());
        const blocks = all.map((person) => {
          const entries = takenBy(person);
          if (entries === undefined) return `${person.shown}\nNot known: Microsoft did not give the times.`;
          const lines = linesOf(entries, span);
          return [person.shown, ...lines, lines.length > 0 ? 'Free at all other times.' : 'Free on all of these days.'].join('\n');
        });
        const known = all.filter((person) => takenBy(person) !== undefined);

        const told = [`Free and busy times of ${known.length} colleague${known.length === 1 ? '' : 's'}.`, ...unknown, own];
        if (minutes !== undefined && known.length === 0) told.push('No times are suggested, because nobody else is known to be free.');
        if (minutes !== undefined && known.length > 0) {
          const ownId = account.identity.slice(account.identity.indexOf('.') + 1).toLowerCase();
          const others = known.filter(({ id }) => id.toLowerCase() !== ownId);
          const hours = anyHour ? 'at any hour' : 'within working hours';
          try {
            const { times: suggested, unsaid } = await askSuggested(graph, pass, others, span, { minutes, anyHour });
            told.push(suggested.length === 0 ? `Microsoft suggests no time ${hours} when all of them are free.` : `Suggested times: ${suggested.length}, ${hours}, when this account and all of them are free.`);
            if (unsaid > 0) told.push(`Suggestions left out because Microsoft did not say whether everybody is free: ${unsaid}.`);
            if (suggested.length > 0) blocks.push(['Suggested times:', ...suggested.map((time, index) => `${index + 1}. ${time}`)].join('\n'));
          } catch (error) {
            // What is known is given all the same.
            console.error(`Suggested times were not given: ${reasonOf(error)}`);
            told.push('Microsoft did not give suggested times.');
          }
          if (unknown.length > 0 || known.length < all.length) told.push('Whoever is not known is left out of the suggestions.');
        }
        return { itemIds: [], text: told.join(' '), microsoftText: [...named, ...blocks].join('\n\n') };
      } catch (error) {
        throw new ToolFailure('Microsoft did not give the free and busy times. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
