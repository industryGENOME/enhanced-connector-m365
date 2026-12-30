import type { LinkedAccount } from '../accounts/store.js';
import { quoted } from '../guardrails/shown.js';
import { ToolFailure, type PlannedAction, type Refusal, type WriteTool } from '../tools.js';
import { lookAtChat } from './chat-people.js';
import { idOf, reasonOf, type GraphClient } from './graph.js';
import { approvedInBox, MAX_TEXT, problemWithAddresses, problemWithTeamsAccount, problemWithText, SENT_ON_CARD, SENT_ON_PAGE, takesOnly } from './input.js';
import { teamsHtml } from './mail-body.js';
import { findPeople, PEOPLE_PERMISSIONS } from './people.js';
import { CHAT_PERMISSIONS, isChannelId, problemWithChatId } from './teams.js';

/**
 * GP-23 and GP-22. Asked for only once the code is accepted, in a pass apart from the one that looks
 * people up.
 */
const SENDING_PERMISSIONS = ['Chat.Create', 'Chat.ReadWrite'];
/** Besides the sender. */
const MAX_OTHERS = 9;

interface Message {
  to: string[];
  text: string;
}

/** A message into a chat that is there already. */
interface Answer {
  chat_id: string;
  text: string;
}

/** What is wrong with the arguments, or undefined. */
function problemWith(
  { to, text, chat_id: chatId, ...others }: Record<string, unknown>,
  account: LinkedAccount,
  box: boolean,
  hasCard: boolean,
): string | undefined {
  const wrongAccount = problemWithTeamsAccount(account);
  if (wrongAccount) return wrongAccount;
  if (Object.keys(others).length > 0 || (chatId !== undefined && !hasCard)) {
    return `${takesOnly(['alias', 'to', ...(hasCard ? ['chat_id'] : []), 'text'], box)} It has no subject, chat name, attachments or formatting.`;
  }
  if (chatId !== undefined) {
    if (to !== undefined) return 'Give either "to" or "chat_id", not both.';
    const wrongChat = problemWithChatId(chatId);
    if (wrongChat) return wrongChat;
    if (isChannelId(String(chatId))) return 'That is a channel, not a chat. For a channel there is cec_post_channel_message.';
    return problemWithText(text);
  }
  if (hasCard && to === undefined) return 'Give either "to" or "chat_id".';
  const problem = problemWithAddresses('to', to, MAX_OTHERS) ?? problemWithText(text);
  if (problem) return problem;
  const entries = (to as string[]).map((address) => address.toLowerCase());
  const repeated = entries.findIndex((address, index) => entries.indexOf(address) !== index);
  return repeated < 0 ? undefined : `Entry ${repeated + 1} of "to" is the same address as an earlier entry.`;
}

const owner = (id: string) => ({
  '@odata.type': '#microsoft.graph.aadUserConversationMember',
  roles: ['owner'],
  'user@odata.bind': `https://graph.microsoft.com/v1.0/users('${id}')`,
});

const accepted = (alias: string, whereTo: string) => `Microsoft accepted the message from "${alias}" to ${whereTo}. That does not mean it was read.`;

/**
 * One message into a chat that is there already. Who gets it comes from the chat alone, read whole for the card and once
 * more at the press, so that anybody who joined since then stops it.
 */
async function planAnswer(
  graph: GraphClient,
  account: LinkedAccount,
  { chat_id: chatId, text }: Answer,
  personId: string,
): Promise<PlannedAction | Refusal> {
  // One permission reads the chat and sends into it, so that nothing stands between the last look and the message.
  const pass = await graph.passFor(personId, account, CHAT_PERMISSIONS, 'Nothing was done.');
  const chat = await lookAtChat(graph, pass, account, chatId).catch((error: unknown) => {
    throw new ToolFailure('Looking at the chat at Microsoft did not finish. Nothing was done.', reasonOf(error));
  });
  if ('refused' in chat) return chat;

  const { kind, topic, people, warning, boundIds } = chat;
  const whereTo = `${people.length === 1 ? '1 person' : `${people.length} people`}, in ${kind}`;
  return {
    // Never the chat's ID. The approval holds for it all the same, because it is one of the arguments.
    itemIds: [],
    boundIds,
    summary: `send 1 Teams message from "${account.alias}" to ${whereTo}`,
    microsoftText: `Topic: ${topic ?? '(no topic)'}\nTo:\n${people.map(({ shown }, index) => `${index + 1}. ${shown}`).join('\n')}\nText:\n${text}`,
    shown: {
      action: `Send 1 Teams message from "${account.alias}" to ${whereTo}`,
      people: [{ label: 'To', list: people }],
      warning,
      facts: [
        ['Chat', kind],
        ['Topic', topic === undefined ? 'none' : quoted(topic)],
      ],
      text,
    },
    cardTitle: 'Send this Teams message?',
    kind: 'message',
    async run() {
      try {
        const path = `/chats/${encodeURIComponent(chatId)}/messages`;
        const sent = await graph.request(pass, 'POST', path, { body: { contentType: 'html', content: teamsHtml(text) } });
        return { itemIds: [await idOf(sent)], text: accepted(account.alias, whereTo) };
      } catch (error) {
        throw new ToolFailure(
          'Sending did not finish. The message may or may not have gone: check Chat in Teams before trying again.',
          reasonOf(error),
        );
      }
    },
  };
}

/**
 * cec_send_chat_message. It exists only on a copy where Teams is switched on: see `createApp`. `box` says
 * whether the person approves in the connector's own box. Only with `hasCard` does it take a chat that is there
 * already.
 */
export function sendChatMessageTool(graph: GraphClient, box: boolean, hasCard: boolean): WriteTool {
  const approval = box
    ? approvedInBox('Without an answer nothing is done.')
    : 'The first call only looks the people up and returns a preview and a confirm code; call again with the code to send.';
  const describe = (how: string) =>
    hasCard
      ? `Sends one Teams chat message. It is plain text, from a linked work account. Give "to" for people in the same firm: one person means a one-to-one chat, more a new group chat. Or give "chat_id" for a chat that is there already. ${how} Guests and people outside the firm get it only in a chat that they are in already, and the person is shown who they are. Not for personal accounts.`
      : `Sends one Teams chat message. It is plain text, from a linked work account to people in the same firm. One person means a one-to-one chat, more a new group chat. ${how} Not for personal accounts, guests or people outside the firm.`;
  return {
    kind: 'write',
    guarded: true,
    name: 'cec_send_chat_message',
    title: 'Teams: send a chat message',
    description: describe(approval),
    onCard: describe(SENT_ON_CARD),
    onPage: describe(SENT_ON_PAGE),
    input: {
      to: {
        type: 'array',
        items: { type: 'string' },
        minItems: 1,
        maxItems: MAX_OTHERS,
        description: 'The other people: one plain email address per entry, with no display name. Leave the sender out.',
      },
      ...(hasCard
        ? { chat_id: { type: 'string', description: 'In place of "to": the ID of a chat that is there already, exactly as cec_list_chats or cec_search_teams gives it.' } }
        : {}),
      text: { type: 'string', minLength: 1, maxLength: MAX_TEXT, description: 'Plain text.' },
    },
    required: hasCard ? ['text'] : ['to', 'text'],
    problemWith: (args, account) => problemWith(args, account, box, hasCard),

    async plan(account, args, personId) {
      if (args.chat_id !== undefined) return planAnswer(graph, account, args as unknown as Answer, personId);
      const { to, text } = args as unknown as Message;
      // The record's identity is `<tenant ID>.<object ID>`.
      const senderId = account.identity.slice(account.identity.indexOf('.') + 1);
      const lookupPass = await graph.passFor(personId, account, PEOPLE_PERMISSIONS, 'Nothing was done.');
      const people = await findPeople(graph, lookupPass, to, senderId).catch((error: unknown) => {
        throw new ToolFailure('Looking the people up at Microsoft did not finish. Nothing was done.', reasonOf(error));
      });
      if ('refused' in people) return people;

      const isGroup = people.length > 1;
      const whereTo = isGroup ? `${people.length} people, in a new group chat` : '1 person, in a one-to-one chat';
      return {
        itemIds: [],
        boundIds: people.map(({ id }) => id),
        summary: `send 1 Teams message from "${account.alias}" to ${whereTo}`,
        microsoftText: `To:\n${people.map(({ shown }, index) => `${index + 1}. ${shown}`).join('\n')}\nText:\n${text}`,
        shown: {
          action: `Send 1 Teams message from "${account.alias}" to ${whereTo}`,
          people: [{ label: 'To', list: people }],
          text,
          onCard: { facts: [['Chat', isGroup ? 'a new group chat' : 'one-to-one']] },
        },
        cardTitle: 'Send this Teams message?',
        kind: 'message',
        async run() {
          const pass = await graph.passFor(personId, account, SENDING_PERMISSIONS, 'Nothing was done.');
          /** Makes one thing and gives its ID. */
          const make = async (path: string, content: object, uncertain: string) => {
            try {
              return await idOf(await graph.request(pass, 'POST', path, content));
            } catch (error) {
              throw new ToolFailure(`Sending did not finish. ${uncertain}: check Chat in Teams before trying again.`, reasonOf(error));
            }
          };
          // For one person Microsoft gives back the chat that is already there, if there is one.
          const chatId = await make(
            '/chats',
            { chatType: isGroup ? 'group' : 'oneOnOne', members: [senderId, ...people.map(({ id }) => id)].map(owner) },
            'The message was not sent, but the chat may or may not have been made',
          );
          const messageId = await make(
            `/chats/${encodeURIComponent(chatId)}/messages`,
            { body: { contentType: 'html', content: teamsHtml(text) } },
            'The message may or may not have gone, and the chat may exist without it',
          );
          return {
            // Never the chat's ID, nor anyone's.
            itemIds: [messageId],
            text: accepted(account.alias, whereTo),
          };
        },
      };
    },
  };
}
