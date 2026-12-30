import type { Shown } from '../guardrails/shown.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { GraphError, pathOf, reasonOf, type GraphClient } from './graph.js';

/**
 * GP-07 for a work account; GP-29 for the personal one. The approved list has no permission that only
 * reads mail, so that nothing is changed rests on the tools: they make GET requests alone.
 */
export const READ_PERMISSIONS = ['Mail.ReadWrite'];

/** For each list, as for teams and channels, unless a tool goes through more. */
export const MAX_PAGES = 10;

/** Microsoft then turns HTML into text itself. */
export const AS_TEXT = 'outlook.body-content-type="text"';
/** Names and sizes alone: no file is fetched. */
export const FILES = '$expand=attachments($select=id,name,size,isInline)';

export type Message = Record<string, unknown>;

/** A list of messages, or of `what` else, as Microsoft gives it, page by page. `isCut` says that Microsoft has more of it. */
export async function listMessages(
  graph: GraphClient,
  pass: string,
  path: string,
  {
    isEnough = () => false,
    prefer,
    what = 'messages',
    maxPages = MAX_PAGES,
  }: { isEnough?: (soFar: readonly Message[]) => boolean; prefer?: string; what?: string; maxPages?: number } = {},
): Promise<{ messages: Message[]; isCut: boolean }> {
  const messages: Message[] = [];
  let next = path;
  for (let page = 1; ; page += 1) {
    const answer = (await (await graph.request(pass, 'GET', next, undefined, prefer)).json()) as Record<string, unknown>;
    if (!Array.isArray(answer.value)) throw new GraphError(`Microsoft Graph gave no list of ${what}`);
    messages.push(...(answer.value as Message[]));
    const more = answer['@odata.nextLink'];
    if (more === undefined) return { messages, isCut: false };
    const following = pathOf(more);
    if (following === undefined) throw new GraphError('Microsoft Graph gave a next page outside Microsoft Graph');
    if (page === maxPages || isEnough(messages)) return { messages, isCut: true };
    next = following;
  }
}

/** Encoded, because Microsoft's IDs can hold a slash. */
export const messagePath = (id: string) => `/me/messages/${encodeURIComponent(id)}`;

export function messageIdOf({ id }: Message): string {
  if (typeof id !== 'string' || !id) throw new GraphError('Microsoft Graph gave a message without an ID');
  return id;
}

/** When it was received, for sorting and comparing. A message without a date counts as the oldest. */
export const receivedAt = ({ receivedDateTime }: Message) => Date.parse(String(receivedDateTime)) || 0;

// What follows is for Claude, on one line each. It is from Microsoft, so only ever shown wrapped.

export const dateOf = ({ receivedDateTime }: Message) =>
  typeof receivedDateTime === 'string' ? onOneLine(receivedDateTime) : '(no date)';

export const subjectOf = ({ subject }: Message) => (typeof subject === 'string' && onOneLine(subject)) || '(no subject)';

/** Name and address of a sender or recipient, or undefined where Microsoft gives neither. */
export function personOf(entry: unknown): string | undefined {
  const { emailAddress } = (entry ?? {}) as { emailAddress?: { name?: unknown; address?: unknown } };
  const [name, address] = [emailAddress?.name, emailAddress?.address].map((value) =>
    typeof value === 'string' ? onOneLine(value) : '',
  );
  const known = isExchangeCode(name) ? '' : name;
  if (isExchangeCode(address || name)) return `${known ? `${known} ` : ''}(address not given)`;
  if (known && address && known !== address) return `${known} <${address}>`;
  return address || known || undefined;
}

/**
 * Exchange's own code for somebody inside, which stands in some lists in place of the email address. It is also
 * known in quotes, with "EX:" before it, and as an address made of it. That Microsoft gives these three here is
 * assumed, not seen.
 */
const isExchangeCode = (address: string | undefined) => /^['"]?(?:(?:ex:)?\/o=|imceaex-)/i.test(address ?? '');

/** The address of a sender, and whether it is such a code. */
export function addressIn({ from }: Message): { address: string; isCode: boolean } {
  const { emailAddress } = (from ?? {}) as { emailAddress?: { address?: unknown } };
  const address = typeof emailAddress?.address === 'string' ? onOneLine(emailAddress.address) : '';
  return { address, isCode: isExchangeCode(address) };
}

export const authorOf = ({ from }: Message) => personOf(from) ?? '(no sender)';

/**
 * The messages with the sender's address where Microsoft gave only an Exchange code: the message by itself has it, as
 * when it is opened. One after the other, because Microsoft takes few requests at a time for one mailbox, and
 * each code once. Where there is still no address, `personOf` says so.
 */
export async function withAddresses(graph: GraphClient, pass: string, messages: readonly Message[]): Promise<Message[]> {
  const known = new Map<string, unknown>();
  const asked = new Set<string>();
  for (const message of messages) {
    const { address, isCode } = addressIn(message);
    if (!isCode || asked.has(address)) continue;
    asked.add(address);
    try {
      const path = `${messagePath(messageIdOf(message))}?$select=id,from`;
      const again = (await (await graph.request(pass, 'GET', path)).json()) as Message;
      const found = addressIn(again);
      if (found.address && !found.isCode) known.set(address, again.from);
    } catch (error) {
      console.error(`The address of a sender was not given: ${reasonOf(error)}`);
      // One message may be gone by now. Anything else would most likely fail for the next one too.
      if (!(error instanceof GraphError && error.status === 404)) break;
    }
  }
  return messages.map((message) => ({ ...message, from: known.get(addressIn(message).address) ?? message.from }));
}

/** The text of a body, with one kind of line break. */
export function textOf(body: unknown): string {
  const { contentType, content } = (body ?? {}) as { contentType?: unknown; content?: unknown };
  if (typeof content !== 'string' || !content) return '';
  if (String(contentType).toLowerCase() !== 'text') {
    throw new GraphError('Microsoft Graph gave text in another form than plain text');
  }
  return content.replace(/\r\n?|[\v\f\u0085\u2028\u2029]/g, '\n');
}

export function sizeOf(size: unknown): string {
  if (typeof size !== 'number') return 'size not known';
  if (size < 1024) return `${size} bytes`;
  const kilobytes = Math.ceil(size / 1024);
  return kilobytes < 1024 ? `${kilobytes} KB` : `${(size / 1024 / 1024).toFixed(1)} MB`;
}

export const fileNameOf = ({ name }: Record<string, unknown>) => (typeof name === 'string' && onOneLine(name)) || '(no name)';

// What follows is for the tools that write an email.

/** Whether the files that Microsoft has are these and no others, by name and number. */
export const sameNames = (there: readonly string[], approved: readonly string[]) =>
  there.toSorted().join('\n') === approved.map(onOneLine).sort().join('\n');

/** Everyone an email goes to. */
export interface Recipients {
  to: string[];
  cc: string[];
  bcc: string[];
}

export const countOf = ({ to, cc, bcc }: Recipients) => to.length + cc.length + bcc.length;

/** As Microsoft takes them. */
export function recipientFields({ to, cc, bcc }: Recipients) {
  const fieldOf = (list: string[]) => list.map((address) => ({ emailAddress: { address } }));
  return { toRecipients: fieldOf(to), ccRecipients: fieldOf(cc), bccRecipients: fieldOf(bcc) };
}

/** As the box shows them, without a list that is empty. */
export const shownPeople = ({ to, cc, bcc }: Recipients): NonNullable<Shown['people']> =>
  [
    { label: 'To', list: to },
    { label: 'Cc', list: cc },
    { label: 'Bcc', list: bcc },
  ]
    .filter(({ list }) => list.length > 0)
    .map(({ label, list }) => ({ label, list: list.map((address) => ({ address })) }));
