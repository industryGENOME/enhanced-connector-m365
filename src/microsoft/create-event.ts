import { randomUUID } from 'node:crypto';
import type { LinkedAccount } from '../accounts/store.js';
import { ToolFailure, type WriteTool } from '../tools.js';
import { checkOfMark, markFor, PRIVATE_INPUT, problemWithAccount, problemWithPrivate } from './calendar.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import {
  approvedInBox,
  MAX_PEOPLE,
  MAX_ROOMS,
  MAX_TEXT,
  problemWithAddresses,
  problemWithBody,
  problemWithInvited,
  problemWithSubject,
  SENT_ON_CARD,
  SENT_ON_PAGE,
  takesOnly,
} from './input.js';
import { problemWithRepeats, recurrenceOf, REPEATS_INPUT, wordsOf, type Repeats } from './repeats.js';

/** GP-11 for a work account, GP-33 for the personal one. */
const PERMISSIONS = ['Calendars.ReadWrite'];

/**
 * An IANA name as a place, such as America/New_York, or UTC. Offsets and short names such as EST are refused as
 * well, because the short ones often mean another time in summer.
 */
const ZONE = /^(?:UTC|[A-Z][A-Za-z_]+(?:\/[A-Z][A-Za-z0-9_+-]*)+)$/;

interface Event {
  subject: string;
  start: string;
  end: string;
  time_zone: string;
  attendees: string[];
  body: string;
}

/** What an invite can have besides, where the calendar is switched on. */
interface Extras {
  teams_link?: boolean;
  optional?: string[];
  rooms?: string[];
  repeats?: Repeats;
  private?: boolean;
}

/** The three that say when an event is, for each tool that takes them. */
export const TIME_INPUT = {
  start: { type: 'string', description: 'Local time as YYYY-MM-DDTHH:MM, with no offset. Not in the past.' },
  end: { type: 'string', description: 'Local time as YYYY-MM-DDTHH:MM, with no offset. After the start.' },
  time_zone: {
    type: 'string',
    description: 'IANA name of the time zone of both times, such as America/New_York. Ask the person if it is not clear.',
  },
};

/** Tells the local time, as `YYYY-MM-DDTHH:MM`, in this time zone. Undefined when there is no such zone. */
export function clockIn(zone: unknown): ((instant: number) => string) | undefined {
  if (typeof zone !== 'string' || !ZONE.test(zone)) return undefined;
  try {
    const format = new Intl.DateTimeFormat('en-US', {
      timeZone: zone,
      hourCycle: 'h23',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit',
    });
    return (instant) => {
      const { year = '', month, day, hour, minute } = Object.fromEntries(
        format.formatToParts(instant).map(({ type, value }) => [type, value]),
      );
      // Padded, because a mistyped year such as 0026 comes out as 26.
      return `${year.padStart(4, '0')}-${month}-${day}T${hour}:${minute}`;
    };
  } catch {
    return undefined;
  }
}

/** A real date and time written exactly as `YYYY-MM-DDTHH:MM`. */
export function isLocalTime(value: unknown): value is string {
  if (typeof value !== 'string' || !/^\d{4}-\d\d-\d\dT\d\d:\d\d$/.test(value)) return false;
  const time = new Date(`${value}Z`);
  // Written back, a date such as 30 February comes out as another one.
  return !Number.isNaN(time.getTime()) && time.toISOString().slice(0, 16) === value;
}

/**
 * The moment a local time stands for: the first one, when the clocks going back make it come twice. Undefined
 * when the clocks going forward skip it.
 */
export function instantOf(local: string, clock: (instant: number) => string): number | undefined {
  const DAY = 86_400_000;
  const asUtc = Date.parse(`${local}Z`);
  // The zone's distance from UTC on either side of that time covers a change of the clocks near it.
  const candidates = [asUtc - DAY, asUtc + DAY].map((near) => asUtc - (Date.parse(`${clock(near)}Z`) - near));
  // One is no number when the day after falls in the year 10000, which cannot be read back.
  return candidates.filter((instant) => !Number.isNaN(instant) && clock(instant) === local).sort((a, b) => a - b)[0];
}

export const IN_THE_PAST = 'The start is in the past in that time zone.';

export function problemWithTimes(start: unknown, end: unknown, zone: unknown, mayBePast = false): string | undefined {
  const clock = clockIn(zone);
  if (!clock) return '"time_zone" must be a known IANA name of a place, such as America/New_York, or UTC.';
  if (!isLocalTime(start) || !isLocalTime(end)) {
    return '"start" and "end" must be real local dates and times written as YYYY-MM-DDTHH:MM, with no offset.';
  }
  const startsAt = instantOf(start, clock);
  if (startsAt === undefined || instantOf(end, clock) === undefined) {
    return '"start" or "end" does not exist in that time zone, because the clocks go forward then.';
  }
  // As written, which is also how the calendar shows them.
  if (end <= start) return 'The end must be after the start.';
  return !mayBePast && startsAt < Date.now() ? IN_THE_PAST : undefined;
}

/** A local time for the card, with the day of the week. Read and written as UTC, so that it stays as it was given. */
export const dayAndTime = (local: string) =>
  new Date(`${local}Z`).toLocaleString('en-US', {
    timeZone: 'UTC',
    weekday: 'short',
    month: 'short',
    day: 'numeric',
    year: 'numeric',
    hour: 'numeric',
    minute: '2-digit',
  });

/** What is wrong with the arguments, or undefined. */
function problemWith(
  { subject, start, end, time_zone, attendees, body, ...others }: Record<string, unknown>,
  box: boolean,
) {
  if (Object.keys(others).length > 0) {
    return `${takesOnly(['alias', 'subject', 'start', 'end', 'time_zone', 'attendees', 'body'], box)} It has no repeating events, rooms, attachments, online meeting links or optional attendees.`;
  }
  return (
    problemWithAddresses('attendees', attendees) ??
    problemWithSubject(subject) ??
    problemWithBody(body) ??
    problemWithTimes(start, end, time_zone)
  );
}

const hasAny = ({ teams_link: teamsLink, optional = [], rooms = [], repeats, private: isPrivate }: Extras) =>
  teamsLink === true || optional.length > 0 || rooms.length > 0 || repeats !== undefined || isPrivate === true;

/** The same with what an invite can have besides. */
function problemWithAll(args: Record<string, unknown>, account: LinkedAccount) {
  const { teams_link: teamsLink, optional, rooms, repeats, private: isPrivate, ...usual } = args;
  const { start, time_zone: zone, attendees } = usual;
  const names = ['subject', 'start', 'end', 'time_zone', 'attendees', 'body'];
  if (Object.keys(usual).some((name) => !names.includes(name))) {
    return `${takesOnly(['alias', ...names, 'teams_link', 'optional', 'rooms', 'repeats', 'private'], true)} It has no attachments.`;
  }
  const problem = problemWith(usual, true);
  if (problem !== undefined) return problem;
  if (teamsLink !== undefined && typeof teamsLink !== 'boolean') return '"teams_link" must be true or false.';
  const notMark = problemWithPrivate(isPrivate);
  if (notMark !== undefined) return notMark;
  const wrong = problemWithInvited([
    { most: MAX_PEOPLE, what: 'people', lists: { attendees, optional } },
    { most: MAX_ROOMS, what: 'rooms', lists: { rooms } },
  ]);
  if (wrong !== undefined) return wrong;
  // Checked above, so there is such a zone.
  const today = clockIn(zone)?.(Date.now()).slice(0, 10) ?? '';
  const notRepeating = repeats === undefined ? undefined : problemWithRepeats(repeats, String(start), today);
  return notRepeating ?? (hasAny(args as Extras) ? problemWithAccount(account) : undefined);
}

/** Whether Microsoft's answer shows the link of a new Teams meeting. How it looks right after is not proven (SRC-60). */
function hasTeamsLink({ onlineMeeting }: Record<string, unknown>): boolean {
  const { joinUrl } = (onlineMeeting ?? {}) as { joinUrl?: unknown };
  return typeof joinUrl === 'string' && joinUrl !== '';
}

/**
 * cec_create_event. It exists only on a copy where invites are switched on: see `createApp`. `box` says
 * whether the person approves in the connector's own box. With `takesExtras` it also takes a Teams link,
 * repeats, optional people and rooms, by the card alone: only the card names them.
 */
export function createEventTool(graph: GraphClient, box: boolean, takesExtras: boolean): WriteTool {
  const approval = box
    ? approvedInBox('Without an answer nothing is done.')
    : 'The first call only returns a preview and a confirm code; call again with the code to create it.';
  const describe = (how: string, limits = 'No repeating events, rooms, attachments, online meeting links or optional attendees.') =>
    `Creates one calendar event and invites people to it. It is made in the calendar of a linked account. ${how} Microsoft sends the invitations as soon as the event is saved. ${limits}`;
  const extras =
    'A Teams link, repeats, optional people, rooms and the private mark are there only when they are given, so give them only when the person asks for them. A room is not booked until it has accepted. No attachments.';
  return {
    kind: 'write',
    guarded: true,
    name: 'cec_create_event',
    title: 'Calendar: create an event',
    description: describe(approval),
    onPage: describe(SENT_ON_PAGE),
    onCard: takesExtras ? describe(SENT_ON_CARD, extras) : describe(SENT_ON_CARD),
    ...(takesExtras
      ? {
          inputOnCard: {
            teams_link: { type: 'boolean', description: 'True for a Teams meeting with a link.' },
            optional: { type: 'array', items: { type: 'string' }, maxItems: MAX_PEOPLE, description: `People who are invited as optional, written as in "attendees". At most ${MAX_PEOPLE} people in all.` },
            rooms: { type: 'array', items: { type: 'string' }, maxItems: MAX_ROOMS, description: 'Rooms to ask for, each by its email address.' },
            repeats: REPEATS_INPUT,
            private: PRIVATE_INPUT,
          },
        }
      : {}),
    input: {
      subject: { type: 'string', description: 'One line of text.' },
      ...TIME_INPUT,
      attendees: {
        type: 'array',
        items: { type: 'string' },
        minItems: 1,
        maxItems: MAX_PEOPLE,
        description: 'The people to invite: one plain email address per entry, with no display name.',
      },
      body: { type: 'string', maxLength: MAX_TEXT, description: 'Plain text.' },
    },
    required: ['subject', 'start', 'end', 'time_zone', 'attendees', 'body'],
    problemWith: (args, account) => (takesExtras ? problemWithAll(args, account) : problemWith(args, box)),

    /** Contacts nobody: the preview is made from the arguments alone. */
    async plan(account, args, _personId, usesCard) {
      const { subject, start, end, time_zone: timeZone, attendees, body } = args as unknown as Event;
      const { teams_link: teamsLink = false, optional = [], rooms = [], repeats, private: isPrivate = false } = args as Extras;
      if (!usesCard && hasAny(args)) {
        return { refused: 'A Teams link, repeats, optional people, rooms and the private mark work only where the approval card can be shown in the chat, and this app did not say that it can show it.' };
      }
      const count = attendees.length + optional.length;
      const people = `${count} ${count === 1 ? 'person' : 'people'}`;
      const action = `1 event in the calendar of "${account.alias}" and invite ${people}. Microsoft sends the invitations as soon as the event is saved`;
      const shownAs = (label: string, list: readonly string[]) => (list.length > 0 ? [{ label, list: list.map((address) => ({ address })) }] : []);
      const asMicrosoftHas = (list: readonly string[], type: string) => list.map((address) => ({ emailAddress: { address }, type }));
      return {
        itemIds: [],
        summary: `create ${action}`,
        shown: {
          action: `Create ${action}`,
          people: [...shownAs('Attendees', attendees), ...shownAs('Optional', optional), ...shownAs('Room', rooms)],
          subject,
          // Each was checked to be nothing but a time or the name of a zone.
          facts: [
            ['Start', start],
            ['End', end],
            ['Time zone', timeZone],
          ],
          text: body,
          onCard: {
            facts: [
              ['Start', `${dayAndTime(start)}, ${timeZone}`],
              ['End', `${dayAndTime(end)}, ${timeZone}`],
              // The tool takes no place.
              ['Place', 'none'],
              teamsLink ? ['Teams link', 'yes'] : ['Online meeting', 'none'],
              ...(repeats === undefined ? [] : [['Repeats', wordsOf(repeats, start)] as const]),
              ...(isPrivate ? [['Private', 'yes'] as const] : []),
            ],
          },
          // What becomes of its card has words of its own where the calendar is on, and else those of before.
          ...(takesExtras && usesCard ? { fileChange: 'invite' as const } : {}),
        },
        cardTitle: 'Send this invite?',
        kind: 'invite',
        // Not Microsoft's text, but wrapped like it, so that a code hidden in it is cancelled.
        microsoftText: `Start: ${start}\nEnd: ${end}\nTime zone: ${timeZone}\nAttendees: ${attendees.join(', ')}\nSubject: ${subject}\nBody:\n${body}`,
        async run({ personId }) {
          const pass = await graph.passFor(personId, account, PERMISSIONS, 'Nothing was done.');
          try {
            const made = await graph.request(pass, 'POST', '/me/events', {
              subject,
              body: { contentType: 'Text', content: body },
              start: { dateTime: `${start}:00`, timeZone },
              end: { dateTime: `${end}:00`, timeZone },
              attendees: [...asMicrosoftHas(attendees, 'required'), ...asMicrosoftHas(optional, 'optional'), ...asMicrosoftHas(rooms, 'resource')],
              isOnlineMeeting: teamsLink,
              ...(teamsLink ? { onlineMeetingProvider: 'teamsForBusiness' } : {}),
              ...(repeats === undefined ? {} : { recurrence: recurrenceOf(repeats, start, timeZone) }),
              ...(isPrivate ? { sensitivity: markFor(true) } : {}),
              // New each time, so that the same event confirmed again is not taken for a repeat.
              transactionId: randomUUID(),
            });
            const event = (await made.json()) as Record<string, unknown>;
            const { id } = event;
            if (typeof id !== 'string' || !id) throw new GraphError('Microsoft Graph gave the event no ID');
            const check =
              [
                teamsLink && !hasTeamsLink(event) ? 'Microsoft does not show a Teams link yet: look at the event in the calendar to see whether it has one.' : undefined,
                isPrivate ? checkOfMark(event, true) : undefined,
              ]
                .filter((line) => line !== undefined)
                .join(' ') || undefined;
            return {
              itemIds: [id],
              text: [
                `Microsoft saved the event in the calendar of "${account.alias}" and sends the invitations to ${people}. That does not mean they were delivered.`,
                ...(rooms.length > 0 ? ['A room is not booked until it has accepted.'] : []),
                ...(check === undefined ? [] : [check]),
              ].join(' '),
              check,
            };
          } catch (error) {
            throw new ToolFailure(
              'Creating the event did not finish. The event and its invitations may or may not have gone: check the calendar before trying again.',
              reasonOf(error),
            );
          }
        },
      };
    },
  };
}
