import type { LinkedAccount } from '../accounts/store.js';
import { quoted, visible, type Addressee } from '../guardrails/shown.js';
import { NotBegun, ToolFailure, type Refusal } from '../tools.js';
import { clockOf, markFor, problemWithPrivate, repeatsOf, timeOf } from './calendar.js';
import { clockIn, dayAndTime, IN_THE_PAST, instantOf, problemWithTimes } from './create-event.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { problemWithPlace, problemWithSubject } from './input.js';
import { personOf } from './mail.js';

/** GP-11. */
export const EVENT_PERMISSIONS = ['Calendars.ReadWrite'];

/** Not the text: no tool that changes an event needs it. */
const FIELDS =
  '$select=id,subject,start,end,isAllDay,isCancelled,sensitivity,isOrganizer,organizer,responseStatus,isOnlineMeeting,onlineMeeting,onlineMeetingUrl,type,seriesMasterId,recurrence,location,attendees';

type Fields = Record<string, unknown>;

/** An event as Microsoft has it now, whoever organized it. */
export interface KnownEvent {
  id: string;
  /** Goes along with the change, so that Microsoft can refuse one of another version. Whether it does is not proven (SRC-60). */
  version: string | undefined;
  subject: string;
  place: string;
  kind: 'single' | 'date' | 'series';
  /** Also where Microsoft does not say that it is none. */
  isOnline: boolean;
  /** Undefined where Microsoft gives no list. */
  attendees: Fields[] | undefined;
  /** All that was asked for. */
  event: Fields;
}

/** Why an event is left alone: `refused` for Claude, and `reason` for the app's log, with every reason and no names. */
export interface LeftAlone extends Refusal {
  reason: string;
}

/** What may change of an event besides its people and its text. The three of the time come together or not at all. */
export interface Wanted {
  subject?: string;
  start?: string;
  end?: string;
  time_zone?: string;
  place?: string;
  private?: boolean;
}

/** For a refusal: the link is in the text, and a new text would lose it (SRC-60). */
export const KEEPS_LINK = 'The text of a meeting with an online link is never changed, because Microsoft keeps the link inside the text.';
export const ROOM_NOT_BOOKED = 'A room is not booked until it has accepted.';

export const eventPath = (id: string) => `/me/events/${encodeURIComponent(id)}`;

/** In small letters, or '' where Microsoft gives none. */
export function addressIn({ emailAddress }: Fields): string {
  const { address } = (emailAddress ?? {}) as { address?: unknown };
  return typeof address === 'string' ? address.toLowerCase() : '';
}

/** Whether an entry of the list of people is the account itself, or the organizer, who can be on it as well. */
export const isSelf = ({ signInName }: LinkedAccount, entry: Fields) =>
  addressIn(entry) === signInName.toLowerCase() || (entry.status as { response?: unknown } | null | undefined)?.response === 'organizer';

/** What is wrong with the arguments that both tools have, or undefined. */
export function problemWithWanted({ subject, start, end, time_zone: zone, place, private: mark }: Fields): string | undefined {
  const hasTime = [start, end, zone].some((value) => value !== undefined);
  return (
    (subject === undefined ? undefined : problemWithSubject(subject)) ??
    (place === undefined ? undefined : problemWithPlace(place)) ??
    problemWithPrivate(mark) ??
    // Whether the start may be in the past is known only once it is known whether this is a series.
    (hasTime ? problemWithTimes(start, end, zone, true) : undefined)
  );
}

function kindOf({ type, seriesMasterId }: Fields): KnownEvent['kind'] {
  if (type === 'seriesMaster') return 'series';
  if (type === 'occurrence' || type === 'exception') return 'date';
  if (type === 'singleInstance' && !seriesMasterId) return 'single';
  throw new GraphError('Microsoft Graph did not say whether an event is part of a series');
}

/** The event with its times in the zone of `prefer`, or that there is none. */
export async function readEvent(graph: GraphClient, pass: string, account: LinkedAccount, id: string, prefer: string | undefined): Promise<KnownEvent | LeftAlone> {
  try {
    const event = (await (await graph.request(pass, 'GET', `${eventPath(id)}?${FIELDS}`, undefined, prefer)).json()) as Fields;
    if (typeof event.id !== 'string' || !event.id) throw new GraphError('Microsoft Graph gave an event without an ID');
    const { displayName } = (event.location ?? {}) as { displayName?: unknown };
    const version = event['@odata.etag'];
    return {
      id: event.id,
      version: typeof version === 'string' && version ? version : undefined,
      subject: typeof event.subject === 'string' ? event.subject : '',
      place: typeof displayName === 'string' ? displayName : '',
      kind: kindOf(event),
      isOnline: event.isOnlineMeeting !== false || Boolean(event.onlineMeeting) || Boolean(event.onlineMeetingUrl),
      attendees: Array.isArray(event.attendees) ? (event.attendees as Fields[]) : undefined,
      event,
    };
  } catch (error) {
    if (error instanceof GraphError && error.status === 404) {
      return { refused: `There is no event with this ID in the calendar of "${account.alias}".`, reason: 'there is no such event' };
    }
    throw new NotBegun('Microsoft did not give the event. Nothing was done.', reasonOf(error));
  }
}

/** Why an event is not one that this account can change or cancel, or undefined. */
export function notOwn({ event }: KnownEvent): LeftAlone | undefined {
  const isTheirs = event.isOrganizer !== true;
  const isCancelled = event.isCancelled === true;
  if (!isTheirs && !isCancelled) return undefined;
  return {
    refused: isTheirs
      ? 'This is a meeting that somebody else organized, so it cannot be changed or cancelled here. The tool for answering it is cec_answer_invite.'
      : 'This event is cancelled, so there is nothing to change or cancel.',
    reason: [...(isTheirs ? ['somebody else organized the event'] : []), ...(isCancelled ? ['the event is cancelled'] : [])].join('; '),
  };
}

/** The same for an event that this account organized, or why it is not one that it can change. */
export async function readOwn(...args: Parameters<typeof readEvent>): Promise<KnownEvent | LeftAlone> {
  const found = await readEvent(...args);
  return 'refused' in found ? found : (notOwn(found) ?? found);
}

/** The moment of a time that Microsoft was asked to give in UTC. */
export function momentOf(time: unknown): number {
  const { local, zone } = clockOf(time);
  if (zone !== 'UTC') throw new NotBegun('Microsoft did not give the time of the event as it was asked for. Nothing was done.', 'Microsoft Graph gave a time in another zone than UTC');
  return Date.parse(`${local}Z`);
}

const MEETING = { single: 'a single meeting', date: 'one date of a repeating meeting' };
/** Whether it is one date or the whole series, for the card. */
export const meetingOf = ({ kind, event }: KnownEvent) => (kind === 'series' ? `the whole series, which repeats ${repeatsOf(event)}` : MEETING[kind]);

/** The kinds of people on an event. What Microsoft may add to them is told as well. */
const KINDS = new Map([['required', 'Attendees'], ['optional', 'Optional'], ['resource', 'Room']]);
const OTHERS = 'Others';

export const shownOf = (list: readonly Fields[]): Addressee[] => list.map((entry) => ({ address: addressIn(entry), shown: personOf(entry) ?? '(no name)' }));

/** Everybody in this list for the card, with a line for each kind that is there. */
export const peopleShown = (list: readonly Fields[]) =>
  [...KINDS.values(), OTHERS]
    .map((label) => ({ label, list: shownOf(list.filter(({ type }) => (KINDS.get(String(type)) ?? OTHERS) === label)) }))
    .filter(({ list: some }) => some.length > 0);

/**
 * Whatever the card shows of the event and what a change rests on, for the check at the press. Not who has answered: that
 * is not on the card.
 */
export const boundPartsOf = ({ event, isOnline, subject, place, attendees = [] }: KnownEvent): string[] => [
  JSON.stringify([event.type, event.seriesMasterId, event.recurrence, isOnline, subject, place, event.start, event.end, event.isAllDay, event.sensitivity, attendees.map((entry) => [entry.type, entry.emailAddress])]),
];

/** When the event is, for the card. */
export function whenOf({ event }: KnownEvent): string {
  const [from, to] = [clockOf(event.start), clockOf(event.end)];
  const zone = visible(from.zone) || 'time zone not given';
  if (event.isAllDay === true) return `${timeOf(event, from.zone)}, ${zone}`;
  // One in two zones is told with both.
  return from.zone === to.zone ? `${dayAndTime(from.local)} to ${dayAndTime(to.local)}, ${zone}` : `${dayAndTime(from.local)}, ${zone}, to ${dayAndTime(to.local)}, ${visible(to.zone)}`;
}

export const placeShown = (place: string) => (place ? quoted(place) : 'none');
/** Microsoft has two more marks than `private`. The card names them, as either answer takes them away. */
const MARKS = new Map([['normal', 'no'], ['private', 'yes'], ['personal', 'marked as personal'], ['confidential', 'marked as confidential']]);
export const messageShown = (message = '') => (message ? quoted(message) : 'none');

/** One thing that changes, as the card shows it. */
export interface Change {
  label: 'Subject' | 'Time' | 'Time zone' | 'Place' | 'Private';
  before: string;
  after: string;
}

/** What of it changes, as Microsoft takes it and as the card shows it. For a new time the event must have been read in UTC. */
export function workOut({ event, kind, subject, place }: KnownEvent, wanted: Wanted): { fields: Fields; changes: Change[] } | Refusal {
  const fields: Fields = {};
  const changes: Change[] = [];
  if (wanted.subject !== undefined && wanted.subject !== subject) {
    fields.subject = wanted.subject;
    changes.push({ label: 'Subject', before: quoted(subject), after: quoted(wanted.subject) });
  }
  const { start, end, time_zone: timeZone } = wanted;
  const clock = clockIn(timeZone);
  if (start !== undefined && end !== undefined && timeZone !== undefined && clock) {
    if (event.isAllDay === true) return { refused: 'This event takes whole days, and its time cannot be changed here. The person can do that in Outlook.' };
    const [from, to] = [clock(momentOf(event.start)), clock(momentOf(event.end))];
    if (from !== start || to !== end) {
      if (kind === 'series') {
        // Its days follow from how it repeats, which this does not change.
        if (from.slice(0, 10) !== start.slice(0, 10)) {
          return { refused: 'For a whole series only the time of day can be changed: "start" must be on the first day of the series, in the time zone that is given.' };
        }
      } else if ((instantOf(start, clock) ?? 0) < Date.now()) {
        return { refused: IN_THE_PAST };
      }
      fields.start = { dateTime: `${start}:00`, timeZone };
      fields.end = { dateTime: `${end}:00`, timeZone };
      const span = (first: string, last: string) => `${dayAndTime(first)} to ${dayAndTime(last)}, ${timeZone}`;
      changes.push({ label: 'Time', before: span(from, to), after: span(start, end) });
      if (kind === 'series') {
        // Its later dates may follow the new zone when the clocks change.
        const { range } = (event.recurrence ?? {}) as { range?: { recurrenceTimeZone?: unknown } };
        const old = range?.recurrenceTimeZone;
        if (old !== timeZone) changes.push({ label: 'Time zone', before: typeof old === 'string' && old ? quoted(old) : 'not given', after: timeZone });
      }
    }
  }
  if (wanted.place !== undefined && wanted.place !== place) {
    fields.location = { displayName: wanted.place };
    changes.push({ label: 'Place', before: placeShown(place), after: placeShown(wanted.place) });
  }
  if (wanted.private !== undefined && event.sensitivity !== markFor(wanted.private)) {
    fields.sensitivity = markFor(wanted.private);
    changes.push({ label: 'Private', before: MARKS.get(String(event.sensitivity)) ?? 'not given', after: wanted.private ? 'yes' : 'no' });
  }
  return { fields, changes };
}

export const NOTHING_CHANGES: Refusal = { refused: 'It is like that already, so there is nothing to change.' };

/** Changes these fields of the event and nothing else. `unsure` is what to say where it may have been done. */
export async function changeOwn(graph: GraphClient, pass: string, { id, version }: KnownEvent, fields: Fields, unsure: string): Promise<Response> {
  try {
    return await graph.request(pass, 'PATCH', eventPath(id), fields, undefined, undefined, version);
  } catch (error) {
    if (error instanceof GraphError && error.status === 412) {
      throw new NotBegun('The event was changed in the meantime. Nothing was done.', reasonOf(error));
    }
    throw new ToolFailure(unsure, reasonOf(error));
  }
}

/** With these Microsoft has done nothing for certain. */
export const REFUSED = [400, 403, 404];

/** Cancels or answers with this one request. `refused` and `unsure` are what to say where it was not done, and may have been. */
export async function postOnce(graph: GraphClient, pass: string, path: string, content: Fields, { refused, unsure }: { refused: string; unsure: string }): Promise<void> {
  try {
    await graph.request(pass, 'POST', path, content);
  } catch (error) {
    if (error instanceof GraphError && REFUSED.includes(error.status ?? 0)) throw new NotBegun(`${refused} Nothing was done.`, reasonOf(error));
    throw new ToolFailure(unsure, reasonOf(error));
  }
}
