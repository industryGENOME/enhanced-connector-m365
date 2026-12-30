import type { Shown } from '../guardrails/shown.js';
import type { WriteTool } from '../tools.js';
import { checkOfMark, PRIVATE_INPUT, problemWithAccount, zoneFor } from './calendar.js';
import { TIME_INPUT } from './create-event.js';
import type { GraphClient } from './graph.js';
import { MAX_PEOPLE, MAX_PLACE, MAX_ROOMS, problemWithEventId, problemWithInvited, takesOnly } from './input.js';
import {
  addressIn,
  boundPartsOf,
  changeOwn,
  EVENT_PERMISSIONS,
  KEEPS_LINK,
  meetingOf,
  NOTHING_CHANGES,
  peopleShown,
  placeShown,
  problemWithWanted,
  readOwn,
  ROOM_NOT_BOOKED,
  shownOf,
  whenOf,
  workOut,
  type Wanted,
} from './own-event.js';
import { inZone } from './time-zone.js';

/** The most people one call takes off a meeting. Our own choice of number. */
const MAX_REMOVED = 50;

type Attendee = Record<string, unknown>;

interface Wish extends Wanted {
  event_id: string;
  add_attendees?: string[];
  add_optional?: string[];
  add_rooms?: string[];
  remove?: string[];
}

/** Those who are added, by the argument they come in: what Microsoft calls them, and the card. */
const ADDED = [
  ['add_attendees', 'required', 'Added'],
  ['add_optional', 'optional', 'Added as optional'],
  ['add_rooms', 'resource', 'Added room'],
] as const;

const isRoom = ({ type }: Attendee) => type === 'resource';

/** Which entry of an argument names somebody who is on it already, or is not, in words for Claude. */
function problemWithPeople(there: readonly Attendee[], wish: Wish): string | undefined {
  const on = new Set(there.map(addressIn));
  const isOn = (address: string) => on.has(address.toLowerCase());
  for (const [name] of ADDED) {
    const at = (wish[name] ?? []).findIndex(isOn);
    if (at >= 0) return `Entry ${at + 1} of "${name}" is on it already.`;
  }
  const missing = (wish.remove ?? []).findIndex((address) => !isOn(address));
  if (missing >= 0) return `Entry ${missing + 1} of "remove" is not on it.`;
  const rooms = wish.add_rooms?.length ? there.filter(isRoom).length + wish.add_rooms.length : 0;
  return rooms > MAX_ROOMS ? `A meeting takes at most ${MAX_ROOMS} rooms.` : undefined;
}

/**
 * Whether Microsoft's answer has everybody who should be on it, and nobody who was taken off. That it replaces the list
 * whole is not proven (SRC-60).
 */
function hasPeople({ attendees }: Attendee, expected: readonly Attendee[], removed: readonly Attendee[]): boolean {
  if (!Array.isArray(attendees)) return false;
  const on = new Set((attendees as Attendee[]).map(addressIn));
  return expected.map(addressIn).every((address) => !address || on.has(address)) && !removed.some((entry) => on.has(addressIn(entry)));
}

/**
 * cec_change_event, by the card or the approval page alone. It exists only on a copy where the calendar and invites are
 * switched on: see `createApp`. The runner works it out again at the press and compares, so an event that differs from
 * what the card showed is left alone.
 */
export function changeEventTool(graph: GraphClient): WriteTool {
  const description =
    'Changes a meeting that this account organized: its subject, time, place, people or private mark. This call only prepares it: a card in the chat shows old and new to the person, who changes it or leaves it there. Give only what is to change. Microsoft then tells the people on it. With an event ID it is one date, with a series ID the whole series. The text of a meeting is never changed. For an entry with nobody else on it use cec_save_entry.';
  const people = (what: string, most: number) => ({ type: 'array', items: { type: 'string' }, maxItems: most, description: `${what}: one plain email address per entry, with no display name.` });
  return {
    kind: 'write',
    guarded: true,
    isCardOnly: true,
    name: 'cec_change_event',
    title: 'Calendar: change a meeting',
    description,
    onCard: description,
    input: {
      event_id: { type: 'string', description: 'The event ID of one date or the series ID, exactly as cec_list_events or cec_read_event gives it.' },
      subject: { type: 'string', description: 'The new subject, one line of text.' },
      ...TIME_INPUT,
      place: { type: 'string', maxLength: MAX_PLACE, description: 'The new place, one line of text. An empty one takes the place out.' },
      private: PRIVATE_INPUT,
      add_attendees: people('People to add', MAX_PEOPLE),
      add_optional: people('People to add as optional', MAX_PEOPLE),
      add_rooms: people('Rooms to add', MAX_ROOMS),
      remove: people('People or rooms to take off', MAX_REMOVED),
    },
    required: ['event_id'],
    problemWith(args, account) {
      const { event_id: id, subject, start, end, time_zone: zone, place, private: mark, add_attendees: attendees, add_optional: optional, add_rooms: rooms, remove, ...others } = args;
      const problem = problemWithAccount(account);
      if (problem !== undefined) return problem;
      if ('body' in others) return `This tool does not change the text of a meeting. ${KEEPS_LINK}`;
      if (Object.keys(others).length > 0) {
        return takesOnly(['alias', 'event_id', 'subject', 'start', 'end', 'time_zone', 'place', 'private', 'add_attendees', 'add_optional', 'add_rooms', 'remove'], true);
      }
      const wrong =
        problemWithEventId(id) ??
        problemWithWanted({ subject, start, end, time_zone: zone, place, private: mark }) ??
        problemWithInvited([
          { most: MAX_PEOPLE, what: 'people', lists: { add_attendees: attendees, add_optional: optional } },
          { most: MAX_ROOMS, what: 'rooms', lists: { add_rooms: rooms } },
          { most: MAX_REMOVED, what: 'people to take off', lists: { remove } },
        ]);
      if (wrong !== undefined) return wrong;
      const isNone = (value: unknown) => value === undefined || (Array.isArray(value) && value.length === 0);
      return [subject, start, place, mark, attendees, optional, rooms, remove].every(isNone) ? 'Give what is to change.' : undefined;
    },

    async plan(account, args, personId) {
      const wish = args as unknown as Wish;
      const pass = await graph.passFor(personId, account, EVENT_PERMISSIONS, 'Nothing was done.');
      // A new time is compared with the old one in the zone it is given in, which takes the old one in UTC.
      const prefer = wish.start === undefined ? (await zoneFor(graph, personId, account)).prefer : inZone('UTC');
      const own = await readOwn(graph, pass, account, wish.event_id, prefer);
      if ('refused' in own) return own;
      const { attendees: there } = own;
      if (!there) return { refused: 'Microsoft does not say who is on this meeting, so it is not changed.' };
      const worked = workOut(own, wish);
      if ('refused' in worked) return worked;
      const problem = problemWithPeople(there, wish);
      if (problem !== undefined) return { refused: problem };

      const off = new Set((wish.remove ?? []).map((address) => address.toLowerCase()));
      const stays = there.filter((entry) => !off.has(addressIn(entry)));
      const removed = there.filter((entry) => off.has(addressIn(entry)));
      const added = ADDED.flatMap(([name, type]) => (wish[name] ?? []).map((address): Attendee => ({ emailAddress: { address }, type })));
      const isOtherPeople = added.length > 0 || removed.length > 0;
      const after = [...stays, ...added];
      // Whoever stays goes along just as Microsoft gave them, so that nobody drops out.
      const fields = { ...worked.fields, ...(isOtherPeople ? { attendees: after } : {}) };
      if (Object.keys(fields).length === 0) return NOTHING_CHANGES;

      const changeOf = (label: string) => worked.changes.find((change) => change.label === label);
      const factOf = (label: string, unchanged: string): [string, string][] => {
        const change = changeOf(label);
        return change ? [[`${label} before`, change.before], [`${label} after`, change.after]] : [[label, unchanged]];
      };
      const subjectChange = changeOf('Subject');
      const names = there.length + added.length > 0;
      const shown: Shown = {
        action: `Change 1 meeting in the calendar of "${account.alias}"`,
        people: [
          ...peopleShown(stays),
          ...ADDED.map(([name, , label]) => ({ label, list: (wish[name] ?? []).map((address) => ({ address })) })),
          { label: 'Taken off', list: shownOf(removed) },
        ].filter(({ list }) => list.length > 0),
        ...(subjectChange ? {} : { subject: own.subject }),
        facts: [
          ['Meeting', meetingOf(own)],
          ...(subjectChange ? factOf('Subject', '') : []),
          ...factOf('Time', whenOf(own)),
          ...(changeOf('Time zone') ? factOf('Time zone', '') : []),
          ...factOf('Place', placeShown(own.place)),
          ...(changeOf('Private') ? factOf('Private', '') : []),
          // That Microsoft then does this is assumed.
          ...(own.kind === 'series' ? [['Dates', 'a date that was changed by itself may lose that change'] as const] : []),
          ['Who hears of it', names ? 'everybody named here: Microsoft sends them the change' : 'nobody else'],
        ],
        fileChange: 'changeEvent',
      };
      const hasRoomToAsk = after.some(isRoom) && (added.some(isRoom) || changeOf('Time') !== undefined);
      return {
        itemIds: [own.id],
        summary: `change 1 meeting in the calendar of "${account.alias}"`,
        boundIds: boundPartsOf(own),
        shown,
        cardTitle: 'Change this meeting?',
        async run({ shownOn }) {
          const answer = await changeOwn(graph, pass, own, fields, 'Changing the meeting did not finish. It may or may not be changed, and people may have been told: look at the calendar before trying again.');
          const now = ((await answer.json().catch(() => undefined)) ?? {}) as Attendee;
          const check =
            [
              isOtherPeople && !hasPeople(now, after, removed) ? `Microsoft does not show the same people as the ${shownOn} did: look at the meeting in the calendar.` : undefined,
              changeOf('Private') ? checkOfMark(now, wish.private) : undefined,
            ]
              .filter((line) => line !== undefined)
              .join(' ') || undefined;
          return {
            itemIds: [own.id],
            text: [
              `Microsoft saved the change of the meeting in the calendar of "${account.alias}"${names ? ' and tells the people on it' : ''}.`,
              ...(hasRoomToAsk ? [ROOM_NOT_BOOKED] : []),
              ...(check === undefined ? [] : [check]),
            ].join(' '),
            check,
          };
        },
      };
    },
  };
}
