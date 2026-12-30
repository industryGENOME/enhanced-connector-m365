import type { LinkedAccount } from '../accounts/store.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { ToolFailure, type ReadTool } from '../tools.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { problemWithMessageId, takesOnly } from './input.js';
import {
  AS_TEXT,
  authorOf,
  dateOf,
  fileNameOf,
  FILES,
  listMessages,
  messageIdOf,
  messagePath,
  personOf,
  READ_PERMISSIONS,
  receivedAt,
  sizeOf,
  subjectOf,
  textOf,
  withAddresses,
  type Message,
} from './mail.js';

/** The most text one answer holds, in characters. */
const PART_LENGTH = 20_000;
const MAX_MESSAGES = 50;

const FIELDS = '$select=id,conversationId,isDraft,receivedDateTime,from,toRecipients,ccRecipients,bccRecipients,subject,body';

/** What is wrong with the arguments, or undefined. Never repeats any of what it was given. */
function problemWith({ message_id: id, conversation, part, ...others }: Record<string, unknown>): string | undefined {
  if (Object.keys(others).length > 0) return takesOnly(['alias', 'message_id', 'conversation', 'part'], true);
  const problem = problemWithMessageId(id);
  if (problem !== undefined) return problem;
  if (conversation !== undefined && typeof conversation !== 'boolean') return '"conversation" must be true or false.';
  if (part !== undefined && !(Number.isSafeInteger(part) && Number(part) >= 1)) return '"part" must be a whole number, 1 or more.';
  return undefined;
}

function filesOf({ attachments, 'attachments@odata.nextLink': more }: Message): string {
  // Never "none" for a list that did not come.
  if (!Array.isArray(attachments)) return 'not known';
  const files = (attachments as Record<string, unknown>[]).map(
    (file) => `${fileNameOf(file)} (${sizeOf(file.size)}${file.isInline === true ? ', shown in the text' : ''})`,
  );
  return [...files, ...(more === undefined ? [] : ['and more'])].join(', ') || 'none';
}

const peopleOf = (list: unknown) => (Array.isArray(list) ? list.flatMap((entry) => personOf(entry) ?? []).join(', ') : '');

/** Everything about a message but its text, one line each. */
function headOf(message: Message): string {
  const [cc, bcc] = [peopleOf(message.ccRecipients), peopleOf(message.bccRecipients)];
  return [
    `Message ID: ${onOneLine(messageIdOf(message))}`,
    `Date: ${dateOf(message)}`,
    ...(message.isDraft === true ? ['Not sent: this is a draft'] : []),
    `From: ${authorOf(message)}`,
    `To: ${peopleOf(message.toRecipients) || 'none'}`,
    ...(cc ? [`Cc: ${cc}`] : []),
    ...(bcc ? [`Bcc: ${bcc}`] : []),
    `Subject: ${subjectOf(message)}`,
    `Files: ${filesOf(message)}`,
  ].join('\n');
}

/**
 * The messages in parts of at most 20,000 characters of text each. A longer text goes on in the next part, under
 * the same head, so that every part says whose text it holds. With `mark` each line of a text starts with it.
 */
export function partsOf(messages: readonly { head: string; text: string }[], mark: string): string[] {
  const parts: string[][] = [];
  let room = 0;
  for (const { head, text } of messages) {
    // By whole characters, so that a cut never breaks one.
    const characters = [...text];
    for (let start = 0; start === 0 || start < characters.length; start += PART_LENGTH) {
      const slice = characters.slice(start, start + PART_LENGTH);
      if (parts.length === 0 || slice.length > room) {
        parts.push([]);
        room = PART_LENGTH;
      }
      room -= slice.length;
      const lines = slice.join('').replace(/^/gm, mark);
      parts.at(-1)?.push(`${head}\nText${start === 0 ? '' : ', continued'}:\n${lines}`);
    }
  }
  return parts.map((blocks) => blocks.join('\n\n'));
}

/** What was opened, oldest first, with the connector's own words about it. */
interface Opened {
  itemIds: string[];
  own: string;
  parts: string[];
}

async function openMessage(graph: GraphClient, pass: string, { alias }: LinkedAccount, id: string): Promise<Opened> {
  const path = `${messagePath(id)}?${FIELDS}&${FILES}`;
  const message = (await (await graph.request(pass, 'GET', path, undefined, AS_TEXT)).json()) as Message;
  return {
    itemIds: [messageIdOf(message)],
    own: `1 message in "${alias}".`,
    parts: partsOf([{ head: headOf(message), text: textOf(message.body) }], ''),
  };
}

async function openConversation(graph: GraphClient, pass: string, { alias }: LinkedAccount, id: string): Promise<Opened> {
  const start = await graph.request(pass, 'GET', `${messagePath(id)}?$select=id,conversationId`);
  const { conversationId } = (await start.json()) as Message;
  if (typeof conversationId !== 'string' || !conversationId) throw new GraphError('Microsoft Graph gave a message no conversation');
  const filter = encodeURIComponent(`conversationId eq '${conversationId.replaceAll("'", "''")}'`);
  // Microsoft does not sort when it filters by conversation, so all of it is looked through for the newest.
  const path = `/me/messages?$filter=${filter}&${FIELDS},uniqueBody&${FILES}&$top=${MAX_MESSAGES}`;
  const { messages, isCut } = await listMessages(graph, pass, path, { prefer: AS_TEXT });
  if (messages.length === 0) throw new GraphError('Microsoft Graph gave no message of a conversation');
  const newest = messages.sort((a, b) => receivedAt(a) - receivedAt(b)).slice(-MAX_MESSAGES);
  const given = await withAddresses(graph, pass, newest);
  const own = [
    `${given.length} message${given.length === 1 ? '' : 's'} of this conversation in "${alias}", oldest first.`,
    ...(messages.length > given.length ? [`Only the newest ${MAX_MESSAGES} are given.`] : []),
    ...(isCut ? ['The conversation is too long to look through whole. Newer ones may be missing.'] : []),
    // Otherwise one email could pass for several, from other people.
    'Each line of their text starts with "| ".',
  ];
  const blocks = given.map((message, index) => ({
    head: `Message ${index + 1} of ${given.length}\n${headOf(message)}`,
    text: textOf(message.uniqueBody ?? message.body),
  }));
  return { itemIds: given.map(messageIdOf), own: own.join(' '), parts: partsOf(blocks, '| ') };
}

/** cec_read_mail. It exists only on a copy where reading mail is switched on: see `createApp`. */
export function readMailTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_read_mail',
    title: 'Email: read',
    description:
      'Opens one email, or the whole conversation it is in. It reads from a linked account and gives plain text: sender, recipients, date, subject, text, and the names and sizes of its files. A long text comes in parts. Changes nothing: an unread email stays unread. It opens no file and no link.',
    input: {
      message_id: { type: 'string', description: 'The ID of the message, exactly as cec_search_mail gives it.' },
      conversation: {
        type: 'boolean',
        description: `True for every message of the same conversation, at most ${MAX_MESSAGES}, oldest first, each with only its own new text where Microsoft gives that.`,
      },
      part: { type: 'integer', minimum: 1, description: 'Which part of a long text. The first if not given.' },
    },
    required: ['message_id'],
    problemWith,

    async read(account, args, personId) {
      const { message_id: id, conversation = false, part = 1 } = args as { message_id: string; conversation?: boolean; part?: number };
      const pass = await graph.passFor(personId, account, READ_PERMISSIONS, 'Nothing was read.');
      try {
        const { itemIds, own, parts } = await (conversation ? openConversation : openMessage)(graph, pass, account, id);
        const microsoftText = parts[part - 1];
        if (microsoftText === undefined) {
          return { refused: parts.length === 1 ? 'There is only 1 part.' : `There are only ${parts.length} parts.` };
        }
        const next = part < parts.length ? ` Call again with part ${part + 1} for the next.` : '';
        return { itemIds, text: parts.length === 1 ? own : `${own} Part ${part} of ${parts.length}.${next}`, microsoftText };
      } catch (error) {
        if (error instanceof GraphError && error.status === 404) {
          return { refused: `There is no message with this ID in "${account.alias}".` };
        }
        throw new ToolFailure('Microsoft did not give the message. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
