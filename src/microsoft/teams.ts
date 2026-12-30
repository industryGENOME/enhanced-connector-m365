import { onOneLine } from '../guardrails/untrusted.js';
import { fileNameOf, textOf } from './mail.js';
import { attributeOf, plainOf, webAddress } from './plain-text.js';
import { timeOf } from './search-mail.js';

/**
 * GP-22. The approved list has no permission that only reads chats. That a tool which reads changes nothing rests on
 * the tool: it makes GET requests alone. `cec_send_chat_message` looks at a chat and sends into it with the same one.
 */
export const CHAT_PERMISSIONS = ['Chat.ReadWrite'];

export const MAX_COUNT = 50;
/** The most text one answer holds, in characters. */
export const MOST_TEXT = 20_000;

/** The forms of a chat's ID that Microsoft uses. No slash, and never dots alone, so that it cannot lead to another address. */
const CHAT_ID = /^\d{1,3}:[\w@.=+-]{1,300}$/;

export function problemWithChatId(id: unknown): string | undefined {
  if (typeof id === 'string' && CHAT_ID.test(id)) return undefined;
  return '"chat_id" must be a chat ID exactly as cec_list_chats or cec_search_teams gives it.';
}

/** Whether an ID is a channel's, wherever Microsoft puts it: its search gives one in the place of a chat's. */
export const isChannelId = (id: string) => /@thread\.tacv2$/i.test(id);

/** A message in Teams, or the preview of one, as Microsoft gives it. */
export type TeamsMessage = Record<string, unknown>;

export function problemWithCount(count: unknown, most = MAX_COUNT): string | undefined {
  if (count === undefined || (Number.isInteger(count) && Number(count) >= 1 && Number(count) <= most)) return undefined;
  return `"count" must be a whole number from 1 to ${most}.`;
}

/** A day or a time as cec_search_mail takes it, and also with parts of a second, as Teams gives the time of a message. */
export function momentOf(value: unknown): Date | undefined {
  if (typeof value !== 'string') return undefined;
  const isTime = timeOf(value.replace(/(T\d\d:\d\d:\d\d)\.\d{1,7}(?=Z$|[+-]\d\d:\d\d$)/, '$1')) !== undefined;
  return isTime ? new Date(value) : undefined;
}

export const sentAt = ({ createdDateTime }: TeamsMessage) => Date.parse(String(createdDateTime)) || 0;

export function problemWithDates(after: unknown, before: unknown): string | undefined {
  for (const [name, value] of [['sent_after', after], ['sent_before', before]] as const) {
    if (value !== undefined && !momentOf(value)) {
      return `"${name}" must be a day, such as 2026-12-31, or a time with its zone, such as 2026-12-31T09:00:00+01:00.`;
    }
  }
  const [from, to] = [momentOf(after), momentOf(before)];
  return from && to && from >= to ? '"sent_after" must be earlier than "sent_before".' : undefined;
}

// What follows is for Claude. It is from Microsoft, so only ever shown wrapped, and a name is on one line.

const nameIn = (entry: unknown): string => {
  const { displayName } = (entry ?? {}) as { displayName?: unknown };
  return typeof displayName === 'string' ? onOneLine(displayName).trim() : '';
};

export function writerOf({ from }: TeamsMessage): string {
  const { user, application } = (from ?? {}) as { user?: unknown; application?: unknown };
  const app = nameIn(application);
  return nameIn(user) || (app ? `${app} (an app)` : '(no name)');
}

/**
 * Something like "added to the chat", which nobody wrote. Microsoft calls it by a newer name only where an app asks for
 * those, and otherwise `unknownFutureValue`. Assumed, not seen.
 */
export const isNotice = ({ messageType, eventDetail }: TeamsMessage) =>
  ['systemEventMessage', 'chatEvent', 'typing', 'unknownFutureValue'].includes(String(messageType)) || (eventDetail ?? null) !== null;

/** Whether the firm's own rules hide it from anybody. What Microsoft says in a way that is not known counts as hidden. */
function isBlocked({ policyViolation }: TeamsMessage): boolean {
  if ((policyViolation ?? null) === null) return false;
  const { dlpAction } = policyViolation as { dlpAction?: unknown };
  return !String(dlpAction).split(/,\s*/).every((action) => action === 'none' || action === 'notifySender');
}

/** What a message holds besides its text, by the ID with which the text points to it. */
interface Attachment {
  id?: unknown;
  contentType?: unknown;
  name?: unknown;
  contentUrl?: unknown;
}
const attachmentsOf = ({ attachments }: TeamsMessage) => (Array.isArray(attachments) ? (attachments as Attachment[]) : []);

function kindOf({ contentType }: Attachment): string {
  if (contentType === 'reference') return '[file]';
  if (contentType === 'messageReference') return '[quoted message]';
  return String(contentType).startsWith('application/vnd.microsoft.card.') ? '[card]' : '[attachment]';
}

/**
 * The text of a message without any page code. With `keepsLines` it has the lines and spaces that a message sent by
 * the connector was written with.
 */
export function wordsOf(message: TeamsMessage, keepsLines = false): string {
  const { contentType, content } = (message.body ?? {}) as { contentType?: unknown; content?: unknown };
  const isPlain = String(contentType).toLowerCase() === 'text';
  const held = attachmentsOf(message);
  const plain = isPlain
    ? content
    : plainOf(content, {
        withLinks: true,
        keepsLines,
        wordFor(element) {
          if (element.tagName === 'attachment') return kindOf(held.find(({ id }) => id === attributeOf(element, 'id')) ?? {});
          return element.tagName === 'emoji' ? onOneLine(attributeOf(element, 'alt') ?? '') : undefined;
        },
      });
  const words = textOf({ contentType: 'text', content: plain });
  return keepsLines && !isPlain ? words.replaceAll('\u00a0', ' ') : words;
}

/** What there is to say of a message in place of its text, which is then never given. */
export function hiddenAs(message: TeamsMessage): string | undefined {
  if ((message.deletedDateTime ?? null) !== null || message.isDeleted === true) return 'This message was deleted.';
  return isBlocked(message) ? "This message was blocked by the firm's own rules." : undefined;
}

const fileLines = (message: TeamsMessage) =>
  attachmentsOf(message)
    .filter(({ contentType }) => contentType === 'reference')
    .map((file) => `File: ${fileNameOf({ name: file.name })}, ${webAddress(file.contentUrl) ?? '(no link)'}`);

/** A message with as much of its text as an answer has room for. */
export interface Fitted {
  message: TeamsMessage;
  text: string;
  isWhole: boolean;
}

/**
 * The first messages whose texts fit into `room` characters, the very first of them always, with as much of its text as
 * fits. `besides` is what one takes up besides its text.
 */
export function thatFit(messages: readonly TeamsMessage[], room = MOST_TEXT, besides: (message: TeamsMessage) => number = () => 0): Fitted[] {
  const fitting: Fitted[] = [];
  let left = room;
  for (const message of messages) {
    // By whole characters, so that a cut never breaks one.
    const characters = hiddenAs(message) === undefined ? [...wordsOf(message, true)] : [];
    if (characters.length + besides(message) > left && fitting.length > 0) break;
    const forText = Math.max(0, left - besides(message));
    fitting.push({ message, text: characters.slice(0, forText).join(''), isWhole: characters.length <= forText });
    left = Math.max(0, forText - characters.length);
  }
  return fitting;
}

/** The subject of a post, on one line. A message in a chat has none. */
export const subjectOf = ({ subject }: TeamsMessage) => (typeof subject === 'string' ? onOneLine(subject).trim() : '');

/** A message as Claude reads it. Each line of its text is marked, so that it cannot pass for another message. */
export function messageLines({ message, text, isWhole }: Fitted): string[] {
  const hidden = hiddenAs(message);
  const subject = subjectOf(message);
  return [
    `Date: ${onOneLine(String(message.createdDateTime ?? '(no date)'))}`,
    `From: ${writerOf(message)}`,
    ...(hidden === undefined
      ? [
          ...(subject ? [`Subject: ${subject}`] : []),
          ...fileLines(message),
          `Text${isWhole ? '' : `, only its first ${[...text].length.toLocaleString('en-US')} characters`}:${text ? '' : ' (none)'}`,
          ...(text ? [text.replace(/^/gm, '| ')] : []),
        ]
      : [hidden]),
  ];
}
