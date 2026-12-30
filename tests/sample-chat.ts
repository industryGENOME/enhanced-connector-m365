import { GRAPH, type HarnessOptions, type OutboundCall } from './helpers.js';
import { connectedMail } from './sample-mail.js';
import { callTool, codeIn } from './sample-tools.js';

export const TEXT = 'sample chat words\nand a second line';
/** The same as it goes to Microsoft, written out by hand. */
export const TEXT_SENT = 'sample chat words<br>and a second line';
export const CHAT_ID = '19:sample-chat-id-1@thread.v2';
export const MESSAGE_ID = '1700000000001';

/** A person as Microsoft's directory gives them. */
export interface DirectoryPerson {
  id: string;
  displayName: string | null;
  mail: string | null;
  userPrincipalName: string;
}

const person = (id: number, displayName: string, mail: string, userPrincipalName = mail): DirectoryPerson => ({
  id: `66666666-6666-4666-8666-${String(id).padStart(12, '0')}`,
  displayName,
  mail,
  userPrincipalName,
});

export const FIRST = person(101, 'Sample First', 'First.Person@sample.test', 'first.person@sample.test');
/** Signs in with another name than the address people write to, so only a search on `mail` finds them. */
export const SECOND = person(102, 'Sample Second', 'second.person@sample.test', 'second.sign-in@sample.test');
/** `person1@sample.test` and so on, as `addresses` in sample-mail.ts gives them. */
const NUMBERED = Array.from({ length: 10 }, (_, i) => person(i + 1, `Sample Person ${i + 1}`, `person${i + 1}@sample.test`));

export const MESSAGE = { alias: 'work', to: ['first.person@sample.test', 'second.person@sample.test'], text: TEXT };

export const notFound = () =>
  Response.json({ error: { code: 'Request_ResourceNotFound', message: 'sample words from Microsoft' } }, { status: 404 });

const microsoftWords = 'sample words from Microsoft';
/** Microsoft is busy. A read is tried once more after it, here without waiting. */
export const TOO_BUSY = () => Response.json({ error: { message: microsoftWords } }, { status: 429, headers: { 'retry-after': '0' } });
/** Every way in which a request can fail to give what was asked. */
export const FAILURES: (() => Response)[] = [
  () => {
    throw new DOMException(microsoftWords, 'TimeoutError');
  },
  TOO_BUSY,
  ...[400, 403, 503].map((status) => () => Response.json({ error: { message: microsoftWords } }, { status })),
  () => Response.json({ displayName: microsoftWords }, { status: 201 }),
  () => new Response(microsoftWords, { status: 201 }),
];

/** Microsoft's directory and chats, for these people. */
function teamsStub(people: DirectoryPerson[]) {
  return ({ url }: OutboundCall): Response | undefined => {
    if (!url.startsWith(GRAPH)) return undefined;
    const { pathname, searchParams } = new URL(url);
    const path = decodeURIComponent(pathname.slice('/v1.0'.length));
    if (path === '/users') {
      const mail = /^mail eq '(.*)'$/.exec(searchParams.get('$filter') ?? '')?.[1]?.replaceAll("''", "'").toLowerCase();
      return Response.json({ value: people.filter((other) => other.mail?.toLowerCase() === mail) });
    }
    if (path.startsWith('/users/')) {
      const name = path.slice('/users/'.length).toLowerCase();
      const found = people.find((other) => other.userPrincipalName.toLowerCase() === name);
      return found ? Response.json(found) : notFound();
    }
    if (path === '/chats') return Response.json({ id: CHAT_ID }, { status: 201 });
    if (path === `/chats/${CHAT_ID}/messages`) return Response.json({ id: MESSAGE_ID, chatId: CHAT_ID }, { status: 201 });
    return undefined;
  };
}

/** As `connectedMail`, but with Teams switched on for the copy in place of sending. `people` may be changed. */
export async function connectedTeams({ graph, ...options }: HarnessOptions = {}) {
  const people = [FIRST, SECOND, ...NUMBERED];
  const microsoft = teamsStub(people);
  const { h, browser, token, setReadOnly, graphCalls } = await connectedMail({
    sendEnabled: false,
    teamsEnabled: true,
    graph: (call) => graph?.(call) ?? microsoft(call),
    ...options,
  });
  const send = (args: Record<string, unknown> = {}) => callTool(h, token, 'cec_send_chat_message', { ...MESSAGE, ...args });
  /** The preview, then the same call again with its code. */
  const confirm = async (args: Record<string, unknown> = {}) =>
    send({ ...args, confirm_code: codeIn((await send(args)).text) });
  /** The calls that make or send something, which are those with a body. */
  const changes = () => h.calls.filter(({ url, body }) => url.startsWith(GRAPH) && body !== '');
  /** What each renewal of the stored sign-in asked for. */
  const scopes = () =>
    h.calls.filter(({ url }) => url.endsWith('/oauth2/v2.0/token')).map(({ body }) => new URLSearchParams(body).get('scope'));
  return { h, browser, token, setReadOnly, graphCalls, people, send, confirm, changes, scopes };
}
