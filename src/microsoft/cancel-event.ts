import type { LinkedAccount } from '../accounts/store.js';
import type { Refusal, WriteTool } from '../tools.js';
import { problemWithAccount } from './calendar.js';
import type { GraphClient } from './graph.js';
import { MESSAGE_INPUT, problemWithEventId, problemWithMessage, takesOnly } from './input.js';
import { lookAhead } from './look-ahead.js';
import {
  boundPartsOf,
  EVENT_PERMISSIONS,
  eventPath,
  isSelf,
  meetingOf,
  messageShown,
  notOwn,
  peopleShown,
  placeShown,
  postOnce,
  shownOf,
  whenOf,
  type KnownEvent,
} from './own-event.js';

/** Why this meeting is not cancelled, or undefined. */
function refusalFor(account: LinkedAccount, found: KnownEvent): Refusal | undefined {
  const refusal = notOwn(found);
  if (refusal) return refusal;
  const { attendees } = found;
  if (!attendees) return { refused: 'Microsoft does not say who is on this meeting, so it is not cancelled.' };
  if (!attendees.every((entry) => isSelf(account, entry))) return undefined;
  return { refused: 'Nobody else is on this entry, so there is nobody to tell, and no tool here deletes an entry. The person can do that in Outlook.' };
}

/**
 * cec_cancel_event, by the card or the approval page alone. It exists only on a copy where the calendar, invites and cancelling are
 * all switched on: see `createApp`. Cancelling is this one POST and nothing else: Microsoft sends cancellations for a
 * DELETE too, so none is ever sent for an event.
 */
export function cancelEventTool(graph: GraphClient): WriteTool {
  const description =
    'Cancels a meeting that this account organized, for everybody on it. This call only prepares it: a card in the chat shows the meeting and who is told to the person, who cancels it or keeps it there. With an event ID it is one date, with a series ID the whole series: ask the person which one they mean if it is not clear. One meeting for each call, and none that is over. An entry with nobody else on it is not cancelled or deleted: the person can do that in Outlook.';
  return {
    kind: 'write',
    guarded: true,
    isCardOnly: true,
    name: 'cec_cancel_event',
    title: 'Calendar: cancel a meeting',
    description,
    onCard: description,
    input: {
      event_id: { type: 'string', description: 'The event ID of one date or the series ID, exactly as cec_list_events or cec_read_event gives it.' },
      message: MESSAGE_INPUT,
    },
    required: ['event_id'],
    problemWith({ event_id: id, message, ...others }, account) {
      const problem = problemWithAccount(account);
      if (problem !== undefined) return problem;
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'event_id', 'message'], true);
      return problemWithEventId(id) ?? problemWithMessage(message);
    },

    async plan(account, args, personId) {
      const { event_id: id, message } = args as { event_id: string; message?: string };
      const pass = await graph.passFor(personId, account, EVENT_PERMISSIONS, 'Nothing was done.');
      const ahead = await lookAhead(graph, pass, personId, account, id, (found) => refusalFor(account, found));
      if ('refused' in ahead) return ahead;
      const { found, hasBegun, toCome } = ahead;
      const isSeries = found.kind === 'series';
      const what = isSeries ? 'the whole series' : 'the meeting';
      return {
        itemIds: [found.id],
        summary: `cancel ${isSeries ? '1 whole series' : '1 meeting'} in the calendar of "${account.alias}"`,
        boundIds: boundPartsOf(found),
        shown: {
          action: `Cancel ${isSeries ? '1 whole series' : '1 meeting'} in the calendar of "${account.alias}"`,
          people: [...peopleShown(found.attendees ?? []), ...(toCome?.added.length ? [{ label: 'On single dates', list: shownOf(toCome.added) }] : [])],
          subject: found.subject,
          facts: [
            ['Meeting', meetingOf(found)],
            ['Time', whenOf(found)],
            ['Place', placeShown(found.place)],
            ...(toCome === undefined ? [] : [['Still to come', toCome.dates] as const]),
            // Whether Microsoft tells those who are on a single date alone is not known.
            ['Who is told', toCome?.hasAll === false ? 'everybody named here, and maybe others who were added to a date that is past or was not looked at' : 'everybody named here'],
            ['Message', messageShown(message)],
            // What becomes of the dates before today is assumed.
            ['Note', `This can't be undone.${isSeries && hasBegun ? ' The dates that are already past may go from the calendars as well.' : ''}`],
          ],
          fileChange: isSeries ? 'cancelSeries' : 'cancelEvent',
        },
        cardTitle: isSeries ? 'Cancel the whole series?' : 'Cancel this meeting?',
        async run() {
          await postOnce(graph, pass, `${eventPath(found.id)}/cancel`, message ? { Comment: message } : {}, {
            refused: 'Microsoft did not take the cancelling.',
            unsure: 'Cancelling did not finish. It may or may not be cancelled, and people may have been told: look at the calendar before trying again.',
          });
          return {
            itemIds: [found.id],
            text: `Microsoft accepted the cancelling of ${what} in the calendar of "${account.alias}". It tells the people on it, and moves ${what} to Deleted Items.`,
          };
        },
      };
    },
  };
}
