import type { Browser } from './browser.js';
import { ORIGIN, type Harness, type HarnessOptions } from './helpers.js';
import { callNewer, SENDING, type Asked } from './sample-box.js';
import { connectedAnswering, ORIGINAL_ID } from './sample-reply.js';

/** A copy with the card switched on, as the standard copy may have. Any app without the card gets the approval page there. */
export const CARD_ON = { approvalBoxEnabled: true, approvalCardEnabled: true } satisfies HarnessOptions;
export const MINUTE = 60_000;

interface Connected {
  h: Harness;
  token: string;
  browser: Browser;
  setReadOnly(alias: string, readOnly: 'on' | 'off'): Promise<Response>;
}
export interface Kind {
  kind: string;
  tool: string;
  args: Record<string, unknown>;
  connect(options?: HarnessOptions): Promise<Connected>;
  title: string;
  /** What one Send makes at Microsoft. */
  sent: number;
}

const TITLES: Record<string, string> = { email: 'Send this email?', invite: 'Send this invite?' };
const ANSWERING = { alias: 'work', message_id: ORIGINAL_ID, text: 'our new words' };
const answering = (options: HarnessOptions = {}) => connectedAnswering(undefined, options);

/** The six kinds that the page is for. */
export const PAGE_KINDS: Kind[] = [
  ...SENDING.map(({ kind, tool, args, connect, made }) => ({
    kind,
    tool,
    args: args as Record<string, unknown>,
    connect: connect as Kind['connect'],
    title: TITLES[kind] ?? 'Send this message?',
    sent: made,
  })),
  { kind: 'reply', tool: 'cec_reply_mail', args: { ...ANSWERING, all: true }, connect: answering, title: 'Send this email?', sent: 3 },
  { kind: 'forward', tool: 'cec_forward_mail', args: { ...ANSWERING, to: ['new@sample.test'] }, connect: answering, title: 'Send this email?', sent: 3 },
];
export const kindOf = (kind: string): Kind => {
  const found = PAGE_KINDS.find((each) => each.kind === kind);
  if (!found) throw new Error(`No sample for ${kind}`);
  return found;
};

/** The path of the link in an answer, and the request's own ID. Words that are neither where there is none. */
export const pathIn = ({ text }: Pick<Asked, 'text'>) => /this link as it is: (\S+)\. It is good/.exec(text)?.[1]?.slice(ORIGIN.length) ?? '/no-link';
export const requestIn = ({ text }: Pick<Asked, 'text'>) => /Request: ([\w-]+)\./.exec(text)?.[1] ?? 'no-request';

/** A page as the person reads it: its text without the tags. */
export const wordsOf = (html: string) =>
  html
    .replace(/<style>.*?<\/style>/gs, '')
    .replace(/<br>/g, '\n')
    .replace(/<\/?strong>/g, '')
    .replace(/<[^>]*>/g, ' ')
    .replaceAll('&lt;', '<')
    .replaceAll('&gt;', '>')
    .replaceAll('&quot;', '"')
    .replaceAll('&#39;', "'")
    .replaceAll('&amp;', '&')
    .replace(/[^\S\n]+/g, ' ');

/** Claude connected on a copy with the card, through an app that cannot show it, and the person's browser. */
export async function connectedPage(kind = 'email', options: HarnessOptions = {}) {
  const { tool, args, connect } = kindOf(kind);
  const connected = await connect({ ...CARD_ON, ...options });
  const { h, token, browser } = connected;
  const ask = (more: Record<string, unknown> = {}, capabilities: object = {}) => callNewer(h, token, tool, { ...args, ...more }, { capabilities });
  const status = (request: unknown, more: Record<string, unknown> = {}, as = token) =>
    callNewer(h, as, 'cec_approval_status', { alias: 'work', request, ...more }, { capabilities: {} });
  const open = async (path: string, by = browser) => (await by.get(path)).text();
  const press = async (path: string, answer: 'send' | 'dont-send' = 'send', by = browser) => (await by.post(path, { answer })).text();
  return { ...connected, tool, args, ask, status, open, press };
}
