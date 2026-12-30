import { randomUUID } from 'node:crypto';
import { NotBegun, ToolFailure, type WriteTool } from '../tools.js';
import { checkOfMark, markFor, PRIVATE_INPUT, problemWithAccount } from './calendar.js';
import { problemWithTimes, TIME_INPUT } from './create-event.js';
import { idOf, reasonOf, type GraphClient } from './graph.js';
import { MAX_PLACE, MAX_TEXT, problemWithBody, problemWithEventId, takesOnly } from './input.js';
import { changeOwn, EVENT_PERMISSIONS, KEEPS_LINK, NOTHING_CHANGES, problemWithWanted, readOwn, workOut, type LeftAlone, type KnownEvent, type Wanted } from './own-event.js';
import { inZone } from './time-zone.js';

interface Entry extends Wanted {
  event_id?: string;
  body?: string;
}

const asText = (content: string) => ({ contentType: 'Text', content });

/** The text of an answer, with what to look at where Microsoft's answer does not have the mark that was asked for. */
async function withCheck(text: string, answer: Response, wanted: boolean | undefined): Promise<string> {
  if (wanted === undefined) return text;
  const check = checkOfMark(((await answer.json().catch(() => undefined)) ?? {}) as Record<string, unknown>, wanted);
  return check === undefined ? text : `${text} ${check}`;
}

/**
 * cec_save_entry: direct, so it only ever touches what nobody else is on. `hasInvites` says whether the tools
 * for other people are there. It exists only on a copy where the calendar is switched on: see `createApp`.
 */
export function saveEntryTool(graph: GraphClient, hasInvites: boolean): WriteTool {
  const notAlone = hasInvites
    ? 'Somebody else is on this event, or Microsoft does not say that nobody is, so this tool does not change it. The tool for that is cec_change_event, where the person approves on a card.'
    : 'Somebody else is on this event, or Microsoft does not say that nobody is, so this tool does not change it. Changing meetings with other people is not switched on on this copy.';
  const forNobodyElse = hasInvites
    ? 'It is for entries with nobody else on them. The tool for inviting people is cec_create_event, where the person approves on a card.'
    : 'It is for entries with nobody else on them. Inviting people is not switched on on this copy.';

  /** Why this tool must leave the event alone, or undefined. */
  const refusalFor = ({ attendees, isOnline }: KnownEvent, { body }: Entry): LeftAlone | undefined => {
    const isShared = attendees?.length !== 0;
    const reasons = [
      ...(isShared ? ['somebody else is on the event, or Microsoft gave no list of people'] : []),
      ...(body !== undefined && isOnline ? ['a new text was given for an online meeting'] : []),
    ];
    return reasons.length > 0 ? { refused: isShared ? notAlone : KEEPS_LINK, reason: reasons.join('; ') } : undefined;
  };

  return {
    kind: 'write',
    guarded: false,
    name: 'cec_save_entry',
    title: 'Calendar: save an own entry',
    description:
      'Makes or changes an entry in the calendar that nobody else is on. It is done at once, in the calendar of a linked account. With "event_id" it changes that entry, and only what is given; without it a new one is made, which needs "subject", "start", "end" and "time_zone". With anybody else on the event it does nothing and names the tool to use. It makes no repeating or whole-day entries, and deletes nothing.',
    input: {
      event_id: { type: 'string', description: 'Only to change an entry: its event ID, exactly as cec_list_events gives it.' },
      subject: { type: 'string', description: 'One line of text.' },
      ...TIME_INPUT,
      place: { type: 'string', maxLength: MAX_PLACE, description: 'One line of text. An empty one takes the place out.' },
      body: { type: 'string', maxLength: MAX_TEXT, description: 'Plain text. In an entry that is there it takes the place of the whole text.' },
      private: PRIVATE_INPUT,
    },
    problemWith({ event_id: id, subject, start, end, time_zone: zone, place, body, private: mark, ...others }, account) {
      const problem = problemWithAccount(account);
      if (problem !== undefined) return problem;
      if (Object.keys(others).length > 0) {
        return `${takesOnly(['alias', 'event_id', 'subject', 'start', 'end', 'time_zone', 'place', 'body', 'private'], true)} ${forNobodyElse}`;
      }
      const wrong = problemWithWanted({ subject, start, end, time_zone: zone, place, private: mark }) ?? (body === undefined ? undefined : problemWithBody(body));
      if (wrong !== undefined) return wrong;
      if (id === undefined) return subject === undefined ? 'A new entry needs a "subject".' : problemWithTimes(start, end, zone);
      if ([subject, start, place, body, mark].every((value) => value === undefined)) return 'Give what is to change.';
      return problemWithEventId(id);
    },

    async plan(account, args, personId) {
      const { event_id: id, subject, start, end, time_zone: timeZone, place, body, private: mark } = args as Entry;
      if (id === undefined) {
        return {
          itemIds: [],
          summary: `make 1 entry in the calendar of "${account.alias}"`,
          async run() {
            const pass = await graph.passFor(personId, account, EVENT_PERMISSIONS, 'Nothing was done.');
            try {
              const made = await graph.request(pass, 'POST', '/me/events', {
                subject,
                ...(body === undefined ? {} : { body: asText(body) }),
                start: { dateTime: `${start}:00`, timeZone },
                end: { dateTime: `${end}:00`, timeZone },
                ...(place ? { location: { displayName: place } } : {}),
                ...(mark ? { sensitivity: markFor(true) } : {}),
                isOnlineMeeting: false,
                transactionId: randomUUID(),
              });
              const newId = await idOf(made.clone());
              const text = await withCheck(`The entry is in the calendar of "${account.alias}". Nobody else is on it.`, made, mark || undefined);
              return { itemIds: [newId], text, microsoftText: `Event ID: ${newId}` };
            } catch (error) {
              throw new ToolFailure('Making the entry did not finish. It may or may not be there: look at the calendar before trying again.', reasonOf(error));
            }
          },
        };
      }
      const pass = await graph.passFor(personId, account, EVENT_PERMISSIONS, 'Nothing was done.');
      const look = () => readOwn(graph, pass, account, id, inZone('UTC'));
      const own = await look();
      if ('refused' in own) return own;
      const refusal = refusalFor(own, { body });
      if (refusal) return refusal;
      const worked = workOut(own, { subject, start, end, time_zone: timeZone, place, private: mark });
      if ('refused' in worked) return worked;
      const fields = { ...worked.fields, ...(body === undefined ? {} : { body: asText(body) }) };
      if (Object.keys(fields).length === 0) return NOTHING_CHANGES;
      return {
        itemIds: [own.id],
        summary: `change 1 entry in the calendar of "${account.alias}"`,
        async run() {
          // Again, right before the change, as nobody approves this: somebody may be on it by now.
          const now = await look();
          const changed = 'refused' in now ? now : refusalFor(now, { body });
          if (changed) throw new NotBegun(`${changed.refused} Nothing was done.`, changed.reason);
          const answer = await changeOwn(graph, pass, now as KnownEvent, fields, 'Changing the entry did not finish. It may or may not be changed: look at the calendar before trying again.');
          const text = `The entry is changed. It is in the calendar of "${account.alias}", and nobody else is on it.`;
          return { itemIds: [own.id], text: await withCheck(text, answer, worked.fields.sensitivity === undefined ? undefined : mark) };
        },
      };
    },
  };
}
