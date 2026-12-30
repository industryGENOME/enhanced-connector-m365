import { onOneLine } from '../guardrails/untrusted.js';
import { ToolFailure, type ReadTool } from '../tools.js';
import { reasonOf, type GraphClient } from './graph.js';
import { problemWithTeamsAccount, takesOnly } from './input.js';
import { listMessages, messageIdOf, personOf } from './mail.js';
import { CHAT_PERMISSIONS, hiddenAs, isNotice, MAX_COUNT, problemWithCount, wordsOf, writerOf, type TeamsMessage } from './teams.js';

const USUAL_COUNT = 20;
const PREVIEW_LENGTH = 150;
/** All the people of one chat that Microsoft gives in this list. */
const MOST_PEOPLE = 25;

const KINDS = new Map<unknown, string>([['oneOnOne', 'One-to-one chat'], ['group', 'Group chat'], ['meeting', 'Meeting chat']]);

type Chat = Record<string, unknown>;

const lastOf = ({ lastMessagePreview }: Chat) => (lastMessagePreview ?? undefined) as TeamsMessage | undefined;
/** When its last message came, for sorting. A chat without one counts as the oldest. */
const lastAt = (chat: Chat) => Date.parse(String(lastOf(chat)?.createdDateTime)) || 0;
const membersOf = ({ members }: Chat) => (Array.isArray(members) ? (members as { displayName?: unknown; email?: unknown }[]) : undefined);
const mayHaveMore = (chat: Chat) => (membersOf(chat)?.length ?? 0) >= MOST_PEOPLE;

function firstWordsOf(message: TeamsMessage): string {
  if (message.isDeleted === true) return '(deleted)';
  if (hiddenAs(message) !== undefined) return '(blocked)';
  if (isNotice(message)) return '(a notice)';
  return [...onOneLine(wordsOf(message))].slice(0, PREVIEW_LENGTH).join('') || '(no words)';
}

function describe(chat: Chat, index: number): string {
  const people = membersOf(chat)?.map(({ displayName, email }) => personOf({ emailAddress: { name: displayName, address: email } }) ?? '(no name)');
  const last = lastOf(chat);
  return [
    `${index + 1}. ${KINDS.get(chat.chatType) ?? 'Chat'}`,
    `Topic: ${(typeof chat.topic === 'string' && onOneLine(chat.topic)) || '(no topic)'}`,
    `People: ${people ? people.join(', ') || 'none' : 'not known'}${mayHaveMore(chat) ? ', and maybe more' : ''}`,
    ...(last
      ? [`Last message: ${onOneLine(String(last.createdDateTime ?? '(no date)'))}, from ${writerOf(last)}`, `First words: ${firstWordsOf(last)}`]
      : ['Last message: (none)']),
    `Chat ID: ${onOneLine(messageIdOf(chat))}`,
  ].join('\n');
}

/** cec_list_chats. It exists only on a copy where reading Teams is switched on: see `createApp`. */
export function listChatsTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_list_chats',
    title: 'Teams: list chats',
    description:
      'Lists the Teams chats of one linked work account, by their last message. It gives the newest first: the kind of chat, topic, people, time and first words of the last message, and the chat ID for cec_read_chat. Chats with people outside the firm are among them. Changes nothing: an unread chat stays unread.',
    input: {
      count: { type: 'integer', minimum: 1, maximum: MAX_COUNT, description: `How many to list. ${USUAL_COUNT} if not given.` },
    },
    problemWith({ count, ...others }, account) {
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'count'], true);
      return problemWithTeamsAccount(account) ?? problemWithCount(count);
    },

    async read(account, args, personId) {
      const { count = USUAL_COUNT } = args as { count?: number };
      const pass = await graph.passFor(personId, account, CHAT_PERMISSIONS, 'Nothing was read.');
      try {
        const path = `/me/chats?$expand=members,lastMessagePreview&$orderby=${encodeURIComponent('lastMessagePreview/createdDateTime desc')}&$top=${count}`;
        const { messages: chats, isCut } = await listMessages(graph, pass, path, { isEnough: (soFar) => soFar.length >= count, what: 'chats' });
        const given = chats.toSorted((a, b) => lastAt(b) - lastAt(a)).slice(0, count);
        const hasMore = isCut || chats.length > count;
        const own = [
          given.length === 0
            ? `No chat found in "${account.alias}".`
            : `${given.length} chat${given.length === 1 ? '' : 's'} in "${account.alias}", by their last message, newest first.`,
          ...(given.some(mayHaveMore) ? [`Microsoft gives at most ${MOST_PEOPLE} people of a chat here, so a chat with ${MOST_PEOPLE} may have more.`] : []),
          ...(hasMore ? [`There are more, which are not listed${count < MAX_COUNT ? `: "count" can be up to ${MAX_COUNT}` : ''}.`] : []),
        ];
        return {
          // Never a chat's ID.
          itemIds: [],
          text: own.join(' '),
          ...(given.length > 0 ? { microsoftText: given.map(describe).join('\n\n') } : {}),
        };
      } catch (error) {
        throw new ToolFailure('Microsoft did not give the chats. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
