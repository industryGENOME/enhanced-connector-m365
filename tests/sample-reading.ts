import { GRAPH, type HarnessOptions, type OutboundCall } from './helpers.js';
import { connectedMail } from './sample-mail.js';
import { callTool } from './sample-tools.js';

/** With a quote mark in it, which must not end the text it is put in. */
export const CONVERSATION = "sample-conversation-id'1";

/** A message as Microsoft gives it. */
export const sampleMessage = (number: number, fields: Record<string, unknown> = {}): Record<string, unknown> => ({
  '@odata.etag': `W/"sample-etag-${number}"`,
  id: `sample-mail-id-${number}=`,
  conversationId: CONVERSATION,
  isDraft: false,
  receivedDateTime: new Date(Date.UTC(2026, 10, 1, 9, number)).toISOString().replace('.000', ''),
  hasAttachments: false,
  subject: `sample subject ${number}`,
  bodyPreview: `sample preview ${number}`,
  from: { emailAddress: { name: `Sample Sender ${number}`, address: `sender${number}@sample.test` } },
  toRecipients: [{ emailAddress: { name: 'First Person', address: 'first.person@sample.test' } }],
  ccRecipients: [],
  bccRecipients: [],
  body: { contentType: 'text', content: `new words ${number}\r\nolder words` },
  uniqueBody: { contentType: 'text', content: `new words ${number}` },
  attachments: [],
  ...fields,
});

const PAGE = 'sample-page';

/** Microsoft's stub for reading: a message by its ID, and lists as given, in pages of at most `perPage`. */
function sampleMailbox(messages: readonly Record<string, unknown>[], perPage: number) {
  return ({ method, url }: OutboundCall): Response | undefined => {
    if (method !== 'GET') return undefined;
    const { pathname, searchParams } = new URL(url);
    const id = /\/me\/messages\/([^/]+)$/.exec(pathname)?.[1];
    if (id !== undefined) {
      const found = messages.find((message) => message.id === decodeURIComponent(id));
      const error = { code: 'ErrorItemNotFound', message: 'The specified object was not found in the store.' };
      return found ? Response.json(found) : Response.json({ error }, { status: 404 });
    }
    if (!/\/me\/(mailFolders\/[a-z]+\/)?messages$/.test(pathname)) return undefined;
    const from = Number(searchParams.get(PAGE) ?? 0);
    const to = from + Math.min(perPage, Number(searchParams.get('$top') ?? 10));
    const next = new URL(url);
    next.searchParams.set(PAGE, String(to));
    return Response.json({
      '@odata.context': `${GRAPH}/$metadata#users('sample')/messages`,
      value: messages.slice(from, to),
      ...(to < messages.length ? { '@odata.nextLink': next.href } : {}),
    });
  };
}

/** Claude connected with both accounts linked and reading switched on. `personal` is read-only. */
export async function connectedReading(
  messages: readonly Record<string, unknown>[],
  { perPage = 1000, graph, ...options }: HarnessOptions & { perPage?: number } = {},
) {
  const mailbox = sampleMailbox(messages, perPage);
  const mail = await connectedMail({ mailReadEnabled: true, graph: (call) => graph?.(call) ?? mailbox(call), ...options });
  const search = (args: Record<string, unknown> = {}) =>
    callTool(mail.h, mail.token, 'cec_search_mail', { alias: 'work', ...args });
  const read = (args: Record<string, unknown> = {}) =>
    callTool(mail.h, mail.token, 'cec_read_mail', { alias: 'work', message_id: 'sample-mail-id-1=', ...args });
  /** The requests made to Microsoft Graph so far, taken apart. */
  const asked = () =>
    mail.h.calls
      .filter(({ url }) => url.startsWith(GRAPH))
      .map(({ url, method, headers }) => {
        const { pathname, searchParams } = new URL(url);
        return {
          method,
          path: decodeURIComponent(pathname.slice('/v1.0'.length)),
          query: Object.fromEntries(searchParams),
          prefer: headers.get('prefer'),
        };
      });
  return { ...mail, search, read, asked };
}

/** What is inside the wrapper, which must be there once, and last. */
export function wrapped(text: string): string {
  const [own, inside, ...others] = text.split(/<untrusted_content> [^\n]*\n/);
  if (own === undefined || inside === undefined || others.length > 0) throw new Error('Not exactly one wrapper');
  const end = '\n</untrusted_content>';
  if (!inside.endsWith(end)) throw new Error('Something stands after the wrapper');
  return inside.slice(0, -end.length);
}

/** The connector's own words before the wrapper. */
export const ownPart = (text: string) => text.split('\n<untrusted_content>')[0];
