import { runInNewContext } from 'node:vm';
import { CARD_MARK } from '../src/card-view.js';
import type { Harness, HarnessOptions } from './helpers.js';
import { FORM_AND_LINK, newer } from './sample-box.js';
import { connectedFiles, driveFile, LINK, MB } from './sample-files.js';
import { connectedMail, EMAIL } from './sample-mail.js';
import { ORIGINAL_ID } from './sample-reply.js';

/** What a client says that can show a card, and nothing else. */
export const CARD = { extensions: { 'io.modelcontextprotocol/ui': { mimeTypes: ['text/html;profile=mcp-app'] } } };
export const CARD_AND_BOX = { ...FORM_AND_LINK, ...CARD };
export const CARD_ADDRESS = `ui://cec/approval-card-${CARD_MARK}.html`;

export interface View {
  title: string;
  at?: number;
  detail?: string;
  notice?: { text: string; at: number };
  buttons: string[];
  content?: object;
}

export interface Answer {
  content: { type: string; text: string }[];
  structuredContent?: { card?: View };
  isError?: boolean;
  _meta?: Record<string, unknown>;
}

export const textOf = (answer: Answer) => answer.content.map(({ text }) => text).join('\n');
/** The card's one-time value, or a word that is none. */
export const keyOf = ({ _meta }: Answer) => String(_meta?.['cec/key'] ?? 'no-key');

/** One tool call of a client that can show a card and the box, with all of the answer. What is given goes as it is. */
export async function callAsIs(h: Harness, token: string, name: string, args: object, capabilities: object = CARD_AND_BOX) {
  const response = await newer(h, 'tools/call', { name, arguments: args }, token, capabilities);
  const { result, error } = (await response.json()) as { result?: Answer; error?: { message: string } };
  if (!result) throw new Error(error?.message ?? 'no answer');
  return result;
}

/** The same, where a call of the card's own tools has the current mark, unless the test gives one of its own. */
export function callCard(h: Harness, token: string, name: string, args: object, capabilities?: object) {
  const isOfCard = name === 'cec_card_show' || name === 'cec_card_press';
  return callAsIs(h, token, name, isOfCard ? { version: CARD_MARK, ...args } : args, capabilities);
}

/** What the card's own page may call, for the person of this token. */
export const cardOf = (h: Harness, token: string) => ({
  show: (key: unknown) => callCard(h, token, 'cec_card_show', { key }),
  press: (key: unknown, button: string) => callCard(h, token, 'cec_card_press', { key, button }),
});

/** Email with the card on. `work` may change things; `personal` stays read-only. */
export async function connectedCard(options: HarnessOptions = {}) {
  const mail = await connectedMail({ approvalBoxEnabled: true, approvalCardEnabled: true, ...options });
  const prepare = (args: object = {}, capabilities?: object) =>
    callCard(mail.h, mail.token, 'cec_send_mail', { ...EMAIL, ...args }, capabilities);
  return { ...mail, ...cardOf(mail.h, mail.token), prepare };
}

/** The card's page, as Claude's app is given it. */
export async function cardPage(h: Harness, token: string): Promise<string> {
  const answer = await newer(h, 'resources/read', { uri: CARD_ADDRESS }, token, CARD);
  return ((await answer.json()) as { result: { contents: { text: string }[] } }).result.contents[0]?.text ?? '';
}

/** A file in the work area that is too large to attach. */
export const LARGE = { work_area: 'large.zip' };

/** The card on, with one message to answer, files in OneDrive and sharing links. */
export async function connectedCardFiles(options: Parameters<typeof connectedFiles>[0] = {}) {
  const mail = await connectedFiles({ approvalCardEnabled: true, sharingLinksEnabled: true, ...options });
  const { h, token } = mail;
  mail.drive.items = [{ ...driveFile('large.zip'), size: 60 * MB }, driveFile('offer.pdf')];
  const html = await cardPage(h, token);
  // The page of the card gives its mark itself.
  const call: CallTool = (name, args) => callAsIs(h, token, name, args);
  const prepareWith = (tool: string, base: object) => (args: object = {}) => callCard(h, token, tool, { ...base, ...args });
  const answering = { alias: 'work', message_id: ORIGINAL_ID, text: 'our new words' };
  return {
    ...mail,
    ...cardOf(h, token),
    link: LINK,
    prepare: prepareWith('cec_send_mail', EMAIL),
    prepareReply: prepareWith('cec_reply_mail', { ...answering, all: false }),
    prepareForward: prepareWith('cec_forward_mail', { ...answering, to: ['new@sample.test'] }),
    /** Draws the card of a prepared call. */
    open: (prepared: Answer) => openCard(html, prepared, call),
  };
}

class Style extends Map<string, string> {
  colorScheme = '';
  setProperty(name: string, value: string) {
    this.set(name, value);
  }
}

/** Just enough of a browser for the card's own script. It takes text and elements, and throws on page code. */
class Element {
  className = '';
  type = '';
  disabled = false;
  children: (Element | string)[] = [];
  /** Set by the card on a picture, and on the words of a link. */
  src = '';
  title = '';
  readonly style = new Style();
  readonly attributes = new Map<string, string>();
  readonly #listeners = new Map<string, () => unknown>();
  constructor(readonly tag: string) {}
  set innerHTML(_: string) {
    throw new Error('The card must not write page code');
  }
  set textContent(text: string) {
    this.children = [text];
  }
  get textContent(): string {
    // Not as a browser has it, but as the person reads it.
    if (this.tag === 'br') return '\n';
    return this.children.map((child) => (typeof child === 'string' ? child : child.textContent)).join('');
  }
  setAttribute(name: string, value: string) {
    this.attributes.set(name, value);
  }
  append(...children: (Element | string)[]) {
    this.children.push(...children);
  }
  replaceChildren(...children: (Element | string)[]) {
    this.children = children;
  }
  addEventListener(type: string, listener: () => unknown) {
    this.#listeners.set(type, listener);
  }
  getBoundingClientRect() {
    return { width: 500, height: 300 };
  }
  focus() {
    return undefined;
  }
  click() {
    if (!this.disabled) this.#listeners.get('click')?.();
  }
  all(tag: string): Element[] {
    const elements = this.children.filter((child) => typeof child !== 'string');
    return elements.flatMap((child) => [...(child.tag === tag ? [child] : []), ...child.all(tag)]);
  }
}

interface Message {
  id?: number;
  method?: string;
  params?: { name?: string; url?: string; arguments?: Record<string, unknown>; content?: { text: string }[] };
}

export type CallTool = (name: string, args: Record<string, unknown>) => Promise<unknown>;

/** Opens the card's page as Claude's app does. `result` is the answer of the sending tool, `call` runs a tool for the card. */
export async function openCard(html: string, result: Answer, call: CallTool) {
  const main = new Element('main');
  /** What the card told Claude. */
  const told: string[] = [];
  const called: string[] = [];
  /** The addresses it asked Claude's app to open. */
  const openedLinks: string[] = [];
  let opensLinks = true;
  let running = 0;
  let listen: (event: object) => void = () => undefined;
  const parent = {
    postMessage({ id, method, params }: Message) {
      const send = (data: object) => queueMicrotask(() => listen({ source: parent, data: { jsonrpc: '2.0', ...data } }));
      if (method === 'ui/initialize') send({ id, result: { hostContext: { theme: 'light' } } });
      if (method === 'ui/notifications/initialized') send({ method: 'ui/notifications/tool-result', params: result });
      if (method === 'ui/update-model-context') {
        told.push(params?.content?.[0]?.text ?? '');
        send({ id, result: {} });
      }
      if (method === 'ui/open-link') {
        openedLinks.push(params?.url ?? '');
        send({ id, result: opensLinks ? {} : { isError: true } });
      }
      if (method === 'tools/call') {
        called.push(params?.name ?? '');
        running += 1;
        call(params?.name ?? '', params?.arguments ?? {})
          .then(
            (answer) => send({ id, result: answer }),
            (error: Error) => send({ id, error: { message: error.message } }),
          )
          .finally(() => (running -= 1));
      }
    },
  };
  runInNewContext(/<script>([\s\S]*)<\/script>/.exec(html)?.[1] ?? '', {
    document: {
      querySelector: () => main,
      createElement: (tag: string) => new Element(tag),
      documentElement: new Element('html'),
    },
    window: {
      parent,
      addEventListener(_: string, listener: typeof listen) {
        listen = listener;
      },
    },
    ResizeObserver: class {
      observe() {
        return undefined;
      }
    },
  });
  const settled = async () => {
    for (let quiet = 0; quiet < 5; quiet = running === 0 ? quiet + 1 : 0) await new Promise((resolve) => setImmediate(resolve));
  };
  await settled();
  const buttons = () => main.all('button').filter(({ disabled }) => !disabled);
  const press = async (label: string) => {
    buttons().find((button) => button.textContent === label)?.click();
    await settled();
  };
  const labels = () => buttons().map((button) => button.textContent);
  const isSignatureLink = (label: string) => ['Manage signatures', 'Add a signature'].includes(label);
  /** The link to the signature page. It changes nothing on the card, so it is not one of the others. */
  const signatureLinks = () => labels().filter(isSignatureLink);
  const live = () => labels().filter((label) => !isSignatureLink(label));
  /** Those that decide about the email, without the ones that only show more. */
  const deciding = () => live().filter((label) => ['Send', 'Save as draft', 'Discard'].includes(label));
  /** From now on Claude's app does not open an address. */
  const refuseLinks = () => {
    opensLinks = false;
  };
  return { main, text: () => main.textContent, live, signatureLinks, deciding, press, told, called, openedLinks, refuseLinks };
}
