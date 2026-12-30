import { GRAPH, OBJECT_ID, TENANT, type HarnessOptions, type OutboundCall } from './helpers.js';
import { callNewer } from './sample-box.js';
import { callCard, cardOf, cardPage, openCard, type CallTool } from './sample-card.js';
import { CHANNEL, connectedChannels, TEAM } from './sample-channel.js';
import { MESSAGE_ID, TEXT } from './sample-chat.js';
import { CARD_ON } from './sample-page.js';
import { CHAT, channelPost, inTime, member } from './sample-teams.js';

type Entry = Record<string, unknown>;

export const OTHER_FIRM = '22222222-2222-4222-8222-222222222222';
export const ANSWER_ID = '1700000000009';
export const POST = channelPost(1, [], { body: { contentType: 'html', content: '<p>sample first line</p><p>sample second line</p>' } });

/** Somebody of the firm in a chat, each with an ID of their own. */
export const colleague = (name: string, fields: Entry = {}): Entry => ({
  ...member(name),
  userId: `sample-user-id-of-${name}`,
  tenantId: TENANT,
  ...fields,
});
export const SELF = colleague('Sample Self', { userId: OBJECT_ID });

interface Microsoft {
  chat: Entry;
  /** The members of the chat, page by page. */
  members: Entry[][];
  /** The posts of `CHANNEL` in `TEAM`. */
  posts: Entry[];
}

const notFound = () => Response.json({ error: { code: 'NotFound', message: 'sample words from Microsoft' } }, { status: 404 });

/** One chat with its members, the posts of one channel, and what Microsoft says to an answer in either. */
function answersStub(microsoft: Microsoft) {
  return ({ method, url }: OutboundCall): Response | undefined => {
    if (!url.startsWith(GRAPH)) return undefined;
    const { origin, pathname, searchParams } = new URL(url);
    const path = decodeURIComponent(pathname.slice('/v1.0'.length));
    const messages = `/teams/${TEAM.id}/channels/${CHANNEL.id}/messages/`;
    if (method === 'GET') {
      if (path === `/chats/${CHAT}`) return Response.json(microsoft.chat);
      if (path === `/chats/${CHAT}/members`) {
        const page = Number(searchParams.get('$skiptoken') ?? 0);
        const more = page + 1 < microsoft.members.length ? { '@odata.nextLink': `${origin}${pathname}?$skiptoken=${page + 1}` } : {};
        return Response.json({ value: microsoft.members[page], ...more });
      }
      if (path.startsWith(messages)) {
        const post = microsoft.posts.find(({ id }) => path === messages + String(id));
        return post ? Response.json(post) : notFound();
      }
      return path.startsWith('/chats/') ? notFound() : undefined;
    }
    if (path === `/chats/${CHAT}/messages`) return Response.json({ id: MESSAGE_ID }, { status: 201 });
    return path.startsWith(messages) && path.endsWith('/replies') ? Response.json({ id: ANSWER_ID }, { status: 201 }) : undefined;
  };
}

export const IN_CHAT = { alias: 'work', chat_id: CHAT, text: TEXT };
export const UNDER_POST = { alias: 'work', team: TEAM.displayName, channel: CHANNEL.displayName, post_id: String(POST.id), text: TEXT };

/**
 * Teams on a copy with the card, with a chat and a post that are there already. What Microsoft holds may be changed. The
 * time goes on while an answer is awaited, so it needs fake timers.
 */
export async function connectedAnswers(holds: Partial<Microsoft> = {}, { graph, ...options }: HarnessOptions = {}) {
  const microsoft: Microsoft = {
    chat: { id: CHAT, chatType: 'group', topic: 'sample topic words' },
    members: [[SELF, colleague('Sample First'), colleague('Sample Second')]],
    posts: [POST],
    ...holds,
  };
  const stub = answersStub(microsoft);
  const connected = await connectedChannels({ ...CARD_ON, graph: (call) => graph?.(call) ?? stub(call), ...options });
  const { h, token, browser } = connected;
  const card = cardOf(h, token);
  const html = await cardPage(h, token);
  const call: CallTool = (name, args) => callCard(h, token, name, args);
  const TOOLS = { chat: ['cec_send_chat_message', IN_CHAT], post: ['cec_post_channel_message', UNDER_POST] } as const;
  type Where = keyof typeof TOOLS;
  const prepare = (where: Where, args: Entry = {}) => inTime(callCard(h, token, TOOLS[where][0], { ...TOOLS[where][1], ...args }));
  return {
    ...connected,
    microsoft,
    prepare,
    show: card.show,
    press: (key: unknown, button = 'send') => inTime(card.press(key, button)),
    open: async (where: Where, args?: Entry) => {
      const drawn = await openCard(html, await prepare(where, args), call);
      return { ...drawn, press: (label: string) => inTime(drawn.press(label)) };
    },
    /** The same through an app that cannot show the card. */
    askPage: (where: Where, args: Entry = {}) => inTime(callNewer(h, token, TOOLS[where][0], { ...TOOLS[where][1], ...args }, { capabilities: {} })),
    openPage: async (path: string) => (await browser.get(path)).text(),
    pressPage: async (path: string) => (await inTime(browser.post(path, { answer: 'send' }))).text(),
    /** What was sent, with where to. */
    sent: () =>
      h.calls
        .filter(({ url, method }) => url.startsWith(GRAPH) && method !== 'GET')
        .map(({ url, body }) => ({ path: decodeURIComponent(url.slice(GRAPH.length)), body: JSON.parse(body) as unknown })),
  };
}
