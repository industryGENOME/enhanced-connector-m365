import type { Refusal, WriteTool } from '../tools.js';
import { answerOf, problemWithAccount } from './calendar.js';
import type { GraphClient } from './graph.js';
import { MESSAGE_INPUT, problemWithEventId, problemWithMessage, takesOnly } from './input.js';
import { lookAhead } from './look-ahead.js';
import { personOf } from './mail.js';
import {
  addressIn,
  boundPartsOf,
  EVENT_PERMISSIONS,
  eventPath,
  meetingOf,
  messageShown,
  placeShown,
  postOnce,
  whenOf,
  type KnownEvent,
} from './own-event.js';

/** Each answer, with what Microsoft calls it. The titles are read from TODOS.md, Texts. */
const ANSWERS = {
  accept: { action: 'accept', title: 'Accept this invitation?', change: 'acceptInvite' },
  tentative: { action: 'tentativelyAccept', title: 'Accept this invitation as tentative?', change: 'tentativeInvite' },
  decline: { action: 'decline', title: 'Decline this invitation?', change: 'declineInvite' },
} as const;
type Answer = keyof typeof ANSWERS;
const isAnswer = (value: unknown): value is Answer => typeof value === 'string' && Object.hasOwn(ANSWERS, value);

/** Why this is no invitation to answer, or undefined. */
function refusalFor({ event }: KnownEvent): Refusal | undefined {
  if (event.isOrganizer === true) {
    return { refused: 'This account organized this meeting, so there is no invitation to answer. The tool for changing it is cec_change_event.' };
  }
  if (event.isCancelled === true) return { refused: 'This meeting is cancelled, so there is nothing to answer.' };
  const isKnown = event.isOrganizer === false && personOf(event.organizer) !== undefined;
  return isKnown ? undefined : { refused: 'Microsoft does not say who organized this meeting, so it is not answered.' };
}

/**
 * cec_answer_invite, by the card or the approval page alone. It exists only on a copy where the calendar and invites are switched on:
 * see `createApp`. The answer always goes to the organizer.
 */
export function answerInviteTool(graph: GraphClient): WriteTool {
  const description =
    'Answers one invitation to a meeting that somebody else organized. The answer is accept, tentative or decline, and it always goes to the organizer. This call only prepares it: a card in the chat shows the meeting, the organizer and the message to the person, who sends the answer or leaves it there. With an event ID it is for one date, with a series ID for the whole series. One invitation for each call. After declining, the event may go from the calendar.';
  return {
    kind: 'write',
    guarded: true,
    isCardOnly: true,
    name: 'cec_answer_invite',
    title: 'Calendar: answer an invitation',
    description,
    onCard: description,
    input: {
      event_id: { type: 'string', description: 'The event ID of one date or the series ID, exactly as cec_list_events or cec_read_event gives it.' },
      answer: { type: 'string', enum: Object.keys(ANSWERS), description: 'What the person wants to answer. Never choose it for them.' },
      message: MESSAGE_INPUT,
    },
    required: ['event_id', 'answer'],
    problemWith({ event_id: id, answer, message, ...others }, account) {
      const problem = problemWithAccount(account);
      if (problem !== undefined) return problem;
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'event_id', 'answer', 'message'], true);
      return problemWithEventId(id) ?? (isAnswer(answer) ? undefined : '"answer" must be accept, tentative or decline.') ?? problemWithMessage(message);
    },

    async plan(account, args, personId) {
      const { event_id: id, answer, message } = args as { event_id: string; answer: Answer; message?: string };
      const { action, title, change } = ANSWERS[answer];
      const pass = await graph.passFor(personId, account, EVENT_PERMISSIONS, 'Nothing was done.');
      const ahead = await lookAhead(graph, pass, personId, account, id, refusalFor);
      if ('refused' in ahead) return ahead;
      const { found } = ahead;
      const { organizer, responseStatus } = found.event;
      return {
        itemIds: [found.id],
        summary: `answer 1 invitation in the calendar of "${account.alias}"`,
        boundIds: [...boundPartsOf(found), JSON.stringify([organizer])],
        shown: {
          action: `Answer 1 invitation in the calendar of "${account.alias}"`,
          people: [{ label: 'Organizer', list: [{ address: addressIn((organizer ?? {}) as Record<string, unknown>), shown: personOf(organizer) }] }],
          subject: found.subject,
          facts: [
            ['Meeting', meetingOf(found)],
            ['Time', whenOf(found)],
            ['Place', placeShown(found.place)],
            ['Answer so far', answerOf(responseStatus)],
            ['Who is told', 'the organizer'],
            ['Message', messageShown(message)],
            // What becomes of it is not proven (SRC-60).
            ...(answer === 'decline' ? [['Note', 'After this the event may go from the calendar.'] as const] : []),
          ],
          fileChange: change,
        },
        cardTitle: title,
        async run() {
          await postOnce(graph, pass, `${eventPath(found.id)}/${action}`, { ...(message ? { comment: message } : {}), sendResponse: true }, {
            // That Microsoft may refuse this where no answers were asked for is assumed.
            refused: 'Microsoft did not take the answer. That can be because the organizer asked for no answers.',
            unsure: 'Sending the answer did not finish. It may or may not have gone to the organizer: look at the calendar before trying again.',
          });
          return {
            itemIds: [found.id],
            text: `Microsoft accepted the answer (${answer}) and sends it to the organizer. That does not mean it was delivered.${answer === 'decline' ? ' The event may be gone from the calendar.' : ''}`,
          };
        },
      };
    },
  };
}
