import { GRAPH, type HarnessOptions, type OutboundCall } from './helpers.js';
import { callNewer, type Reply } from './sample-box.js';
import { connectedMail } from './sample-mail.js';
import { sampleMessage } from './sample-reading.js';
import { callTool } from './sample-tools.js';

export const OWNER = 'owner@own.test';
export const ORIGINAL_ID = 'sample-mail-id-1=';
export const REPLY_ID = 'sample-reply-id-1';
/** Where the draft opens in Outlook on the web. */
export const DRAFT_PAGE = 'https://outlook.office365.com/owa/?ItemID=sample-reply-id-1&exvsurl=1&viewmodel=ReadMessageItem';
export const EARLIER = 'earlier words from the sender';

export const people = (...addresses: string[]) => addresses.map((address) => ({ emailAddress: { name: `Name of ${address}`, address } }));
export const file = (name: string, size = 2048, isInline = false) => ({
  '@odata.type': '#microsoft.graph.fileAttachment',
  id: `id-of-${name}`,
  name,
  size,
  isInline,
});

/** The message that is answered: from one person to the owner and another, with one more in copy. */
export const original = (fields: Record<string, unknown> = {}) =>
  sampleMessage(1, {
    from: people('sender@sample.test')[0],
    replyTo: [],
    toRecipients: people(OWNER, 'other@sample.test'),
    ccRecipients: people('copied@sample.test'),
    body: { contentType: 'text', content: `${EARLIER}\r\nand a second line` },
    ...fields,
  });

interface Draft extends Record<string, unknown> {
  attachments: Record<string, unknown>[];
  body: { contentType: string; content: string };
}

const inText = (html: string) =>
  html
    .replace(/<style>.*?<\/style>/gs, '')
    .replace(/<br>|<\/div>|<hr>/g, '\r\n')
    .replace(/<[^>]*>/g, '')
    .replaceAll('&lt;', '<')
    .replaceAll('&gt;', '>')
    .replaceAll('&quot;', '"')
    .replaceAll('&#39;', "'")
    .replaceAll('&amp;', '&');

interface Spoiling {
  tamper?: (draft: Draft) => void;
  fails?: string;
  webLink?: unknown;
  other?: HarnessOptions['graph'];
}

/**
 * Microsoft's stub for answering a message. `tamper` changes the draft just before it is read back, and `fails`
 * names a step that Microsoft refuses. `webLink` is where it says that the draft opens, and `other` answers first, for
 * what is not mail.
 */
function sampleMailbox(message: Record<string, unknown>, { tamper = () => undefined, fails, webLink = DRAFT_PAGE, other }: Spoiling) {
  const box: { draft?: Draft; sent: boolean } = { sent: false };
  const graph = (call: OutboundCall): Response | undefined => {
    const { method, url, body, headers } = call;
    const path = decodeURIComponent(new URL(url).pathname.slice('/v1.0'.length));
    const asText = headers.get('prefer')?.includes('body-content-type="text"');
    if (fails === `${method} ${path.slice('/me/messages/'.length)}`) return new Response(null, { status: 503 });
    const answer = other?.(call);
    if (answer) return answer;
    if (method === 'POST' && path === '/me/messages') {
      const empty = { ccRecipients: [], bccRecipients: [], attachments: [], body: { contentType: 'text', content: '' } };
      box.draft = { ...empty, ...(JSON.parse(body) as object), id: REPLY_ID, webLink };
      return Response.json(box.draft, { status: 201 });
    }
    if (method === 'GET' && path === '/me/mailboxSettings/timeZone') return Response.json({ value: 'Eastern Standard Time' });
    if (method === 'GET' && path === '/me/messages') return Response.json({ value: [message] });
    if (method === 'GET' && path === `/me/messages/${ORIGINAL_ID}`) return Response.json(message);
    const making = /^\/me\/messages\/sample-mail-id-1=\/create(Reply|ReplyAll|Forward)$/.exec(path)?.[1];
    if (method === 'POST' && making) {
      const files = message.attachments as Record<string, unknown>[];
      const { content } = message.body as { content: string };
      box.draft = {
        id: REPLY_ID,
        isDraft: true,
        webLink,
        subject: `${making === 'Forward' ? 'FW' : 'RE'}: ${String(message.subject)}`,
        // Microsoft's own choice of people, which must not be what counts.
        toRecipients: making === 'Forward' ? [] : people('chosen.by.microsoft@sample.test'),
        ccRecipients: [],
        bccRecipients: [],
        attachments: files.filter(({ isInline }) => making === 'Forward' || isInline).map((each) => ({ ...each, id: `copy-${String(each.id)}` })),
        body: {
          contentType: 'html',
          content: `<html><head><style>/* <body> */</style></head><body dir="ltr"><hr><div>From: Sample Sender</div><div>${content.replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('\r\n', '<br>')}</div></body></html>`,
        },
      };
      return Response.json(box.draft, { status: 201 });
    }
    if (method === 'GET' && !path.startsWith(`/me/messages/${REPLY_ID}`)) return new Response(null, { status: 404 });
    if (!box.draft || !path.startsWith(`/me/messages/${REPLY_ID}`)) return undefined;
    if (method === 'PATCH') {
      Object.assign(box.draft, JSON.parse(body));
      return Response.json(box.draft);
    }
    if (method === 'POST' && path.endsWith('/attachments')) {
      box.draft.attachments.push(JSON.parse(body) as Record<string, unknown>);
      return Response.json({ id: 'sample-logo-id' }, { status: 201 });
    }
    if (method === 'POST' && path.endsWith('/send')) {
      box.sent = true;
      return new Response(null, { status: 202 });
    }
    if (method !== 'GET') return undefined;
    const given = structuredClone(box.draft);
    if (asText) given.body = { contentType: 'text', content: inText(given.body.content) };
    tamper(given);
    return Response.json(given);
  };
  return { box, graph };
}

/** Claude connected with sending and reading on, and one message to answer. Changes are allowed on `work` alone. */
export async function connectedAnswering(
  message: Record<string, unknown> = original(),
  { tamper, fails, webLink, other, ...options }: HarnessOptions & Spoiling = {},
) {
  const { box, graph } = sampleMailbox(message, { tamper, fails, webLink, other });
  const mail = await connectedMail({
    mailReadEnabled: true,
    approvalBoxEnabled: true,
    workName: OWNER,
    graph,
    ...options,
  });
  const withBase = (args: Record<string, unknown>) => ({ alias: 'work', message_id: ORIGINAL_ID, text: 'our new words', ...args });
  const reply = (args: Record<string, unknown> = {}, answer?: Reply) =>
    callNewer(mail.h, mail.token, 'cec_reply_mail', withBase({ all: false, ...args }), answer);
  const forward = (args: Record<string, unknown> = {}, answer?: Reply) =>
    callNewer(mail.h, mail.token, 'cec_forward_mail', withBase({ to: ['new@sample.test'], ...args }), answer);
  /** As an older client, for the preview and the code. */
  const older = (tool: string, args: Record<string, unknown>) => callTool(mail.h, mail.token, tool, withBase(args));
  /** What was done with messages at Microsoft, in order. */
  const steps = () =>
    mail.h.calls
      .filter(({ url }) => url.startsWith(`${GRAPH}/me/messages/`))
      .map(({ method, url }) => `${method} ${decodeURIComponent(new URL(url).pathname.slice('/v1.0/me/messages/'.length))}`);
  return { ...mail, box, reply, forward, older, steps };
}

/** The people of a draft, by where they stand. */
export function peopleIn(draft: Record<string, unknown> | undefined) {
  const list = (field: string) =>
    ((draft?.[field] ?? []) as { emailAddress: { address: string } }[]).map(({ emailAddress }) => emailAddress.address);
  return { to: list('toRecipients'), cc: list('ccRecipients'), bcc: list('bccRecipients') };
}
