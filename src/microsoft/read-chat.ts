import { ToolFailure, type ReadTool } from '../tools.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { problemWithTeamsAccount, takesOnly } from './input.js';
import { listMessages, messageIdOf } from './mail.js';
import {
  CHAT_PERMISSIONS,
  isNotice,
  MAX_COUNT,
  messageLines,
  momentOf,
  problemWithChatId,
  problemWithCount,
  problemWithDates,
  sentAt,
  thatFit,
  type Fitted,
  type TeamsMessage,
} from './teams.js';

interface Wanted {
  chat_id: string;
  sent_after?: string;
  sent_before?: string;
  count?: number;
}

/** What is wrong with the arguments, or undefined. Never repeats any of what it was given. */
function problemWith({ chat_id: id, sent_after: after, sent_before: before, count, ...others }: Record<string, unknown>): string | undefined {
  if (Object.keys(others).length > 0) return takesOnly(['alias', 'chat_id', 'sent_after', 'sent_before', 'count'], true);
  return problemWithChatId(id) ?? problemWithDates(after, before) ?? problemWithCount(count);
}

/** One message as Claude reads it. */
const describe = (fitted: Fitted, index: number, { length }: readonly unknown[]) => [`Message ${index + 1} of ${length}`, ...messageLines(fitted)].join('\n');

/** cec_read_chat. It exists only on a copy where reading Teams is switched on: see `createApp`. */
export function readChatTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_read_chat',
    title: 'Teams: read a chat',
    description:
      'Reads the messages of one Teams chat of a linked work account. It gives them newest first as plain text, with date, writer, and the names and links of files. It opens no file and no link. Changes nothing: an unread chat stays unread.',
    input: {
      chat_id: { type: 'string', description: 'The ID of the chat, exactly as cec_list_chats or cec_search_teams gives it.' },
      sent_after: {
        type: 'string',
        description: 'From this day or time on, such as 2026-12-31 or 2026-12-31T09:00:00+01:00. A day starts at midnight UTC.',
      },
      sent_before: { type: 'string', description: 'Before this day or time, written in the same way. The day itself is left out.' },
      count: { type: 'integer', minimum: 1, maximum: MAX_COUNT, description: `How many messages to give. ${MAX_COUNT} if not given.` },
    },
    required: ['chat_id'],
    problemWith: (args, account) => problemWithTeamsAccount(account) ?? problemWith(args),

    async read(account, args, personId) {
      const { chat_id: id, sent_after, sent_before, count = MAX_COUNT } = args as unknown as Wanted;
      const [after, before] = [momentOf(sent_after)?.getTime() ?? -Infinity, momentOf(sent_before)];
      const isWanted = (message: TeamsMessage) => !isNotice(message) && sentAt(message) >= after && (!before || sentAt(message) < before.getTime());
      const isPast = (message: TeamsMessage) => sentAt(message) < after;
      const pass = await graph.passFor(personId, account, CHAT_PERMISSIONS, 'Nothing was read.');
      try {
        // Of the time a message was sent Microsoft takes only "before" here, so the pages end where the other one is reached.
        const filter = before ? `$filter=${encodeURIComponent(`createdDateTime lt ${before.toISOString()}`)}&` : '';
        const path = `/chats/${encodeURIComponent(id)}/messages?${filter}$orderby=${encodeURIComponent('createdDateTime desc')}&$top=${MAX_COUNT}`;
        const { messages, isCut } = await listMessages(graph, pass, path, {
          isEnough: (soFar) => soFar.some(isPast) || soFar.filter(isWanted).length >= count,
        });
        const wanted = messages.filter(isWanted).sort((a, b) => sentAt(b) - sentAt(a));
        const given = thatFit(wanted.slice(0, count));
        // The last one given, or where nothing more was found the oldest that was looked at.
        const isCutHere = wanted.length > given.length;
        const oldest = isCutHere ? given.at(-1)?.message : isCut && !messages.some(isPast) ? messages.toSorted((a, b) => sentAt(a) - sentAt(b))[0] : undefined;
        const found =
          given.length === 0
            ? `No message found in this chat in "${account.alias}"${sent_after === undefined && !before ? '' : ' for these dates'}.`
            : `${given.length} message${given.length === 1 ? '' : 's'} of this chat in "${account.alias}", newest first. Each line of their text starts with "| ".`;
        const own = [
          found,
          ...(messages.some(isNotice) ? ['Notices, such as who was added, are left out.'] : []),
          // Written anew by the connector: nothing from Microsoft stands in its own words.
          ...(oldest ? [`There may be older ones: for those, give ${new Date(sentAt(oldest)).toISOString()} as "sent_before".`] : []),
        ];
        return {
          // Of the messages, and never of the chat.
          itemIds: given.map(({ message }) => messageIdOf(message)),
          text: own.join(' '),
          ...(given.length > 0 ? { microsoftText: given.map(describe).join('\n\n') } : {}),
        };
      } catch (error) {
        if (error instanceof GraphError && (error.status === 403 || error.status === 404)) {
          return { refused: `Microsoft gives "${account.alias}" no chat with this ID.` };
        }
        throw new ToolFailure('Microsoft did not give the messages. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
