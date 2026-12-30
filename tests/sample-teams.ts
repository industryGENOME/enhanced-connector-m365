import { vi } from 'vitest';
import { GRAPH, type HarnessOptions, type OutboundCall } from './helpers.js';
import { CHANNEL, channelsStub, OTHER_CHANNEL, OTHER_TEAM, PRIVATE_CHANNEL, TEAM, type TeamsAtMicrosoft } from './sample-channel.js';
import { connectedMail } from './sample-mail.js';
import { callTool } from './sample-tools.js';

/** A group chat and a one-to-one chat, by IDs in the forms Microsoft uses. */
export const CHAT = '19:sample0group0chat@thread.v2';
export const PAIR = '19:33333333-3333-4333-8333-333333333333_66666666-6666-4666-8666-000000000101@unq.gbl.spaces';

type Entry = Record<string, unknown>;

export const member = (name: string, address: string | null = `${name.toLowerCase().replace(/\W+/g, '.')}@sample.test`): Entry => ({
  '@odata.type': '#microsoft.graph.aadUserConversationMember',
  id: `sample-member-id-of-${name}`,
  roles: ['owner'],
  displayName: name,
  userId: 'sample-user-id',
  email: address,
  tenantId: 'sample-tenant-id',
});

const from = (displayName: string | null) => ({ application: null, device: null, user: { id: 'sample-user-id', displayName, userIdentityType: 'aadUser' } });

/** A chat as Microsoft lists it. The higher its number, the older its last message. */
export const sampleChat = (number: number, fields: Entry = {}): Entry => ({
  id: `19:sample${number}@thread.v2`,
  topic: `sample topic ${number}`,
  createdDateTime: '2026-01-01T09:00:00Z',
  chatType: 'group',
  webUrl: 'https://teams.sample.test/l/chat/x',
  members: [member('Sample Self'), member('Sample First')],
  lastMessagePreview: {
    id: String(1_700_000_000_000 + number),
    createdDateTime: new Date(Date.UTC(2026, 10, 1, 9, 0) - number * 60_000).toISOString(),
    isDeleted: false,
    messageType: 'message',
    eventDetail: null,
    body: { contentType: 'html', content: `<p>sample last words ${number}</p>` },
    from: from('Sample First'),
  },
  ...fields,
});

/** A message of a chat as Microsoft gives it. The higher its number, the older it is, by one minute each. */
export const chatMessage = (number: number, fields: Entry = {}): Entry => ({
  id: String(1_700_000_000_000 - number),
  messageType: 'message',
  createdDateTime: new Date(Date.UTC(2026, 10, 1, 9, 0, 0, 250) - number * 60_000).toISOString(),
  deletedDateTime: null,
  chatId: CHAT,
  policyViolation: null,
  from: from(`Sample Writer ${number}`),
  body: { contentType: 'html', content: `<p>sample words ${number}</p>` },
  attachments: [],
  eventDetail: null,
  ...fields,
});

/** What "added to the chat" looks like to an app that does not ask for the newer names. */
export const notice = (number: number, fields: Entry = {}): Entry =>
  chatMessage(number, {
    messageType: 'unknownFutureValue',
    from: null,
    body: { contentType: 'html', content: '<systemEventMessage/>' },
    eventDetail: { '@odata.type': '#microsoft.graph.membersAddedEventMessageDetail' },
    ...fields,
  });

/** A post of a channel as Microsoft gives it with its replies. The higher its number, the older it is. */
export const channelPost = (number: number, replies: Entry[] = [], fields: Entry = {}): Entry => ({
  ...chatMessage(number),
  chatId: null,
  subject: null,
  channelIdentity: { teamId: TEAM.id, channelId: CHANNEL.id },
  'replies@odata.context': `${GRAPH}/$metadata#replies`,
  'replies@odata.count': replies.length,
  replies,
  ...fields,
});

/** What Microsoft's search gives for one message: less than the message itself, and the part of its text apart from it. */
export const searchHit = (number: number, resource: Entry = {}, fields: Entry = {}): Entry => ({
  hitId: `sample-hit-${number}`,
  rank: number,
  summary: `sample <c0>found</c0> words ${number}`,
  resource: {
    '@odata.type': '#microsoft.graph.chatMessage',
    id: String(1_700_000_000_000 - number),
    createdDateTime: new Date(Date.UTC(2026, 10, 1, 9, 0) - number * 60_000).toISOString(),
    subject: '',
    webLink: `https://teams.sample.test/l/message/${number}`,
    from: { emailAddress: { name: `Sample Writer ${number}`, address: `writer${number}@sample.test` } },
    chatId: CHAT,
    ...resource,
  },
  ...fields,
});

interface Microsoft extends TeamsAtMicrosoft {
  chats: Entry[];
  messages: Entry[];
  /** Of the one channel, `CHANNEL` in `TEAM`. */
  posts: Entry[];
  /** Of any other channel, by the IDs of its team and itself with a space between. */
  postsOf: Record<string, Entry[]>;
  hits: Entry[];
  /** The most in one page, whatever was asked for. */
  perPage: number;
}

/** Microsoft's chats and the messages of one, in pages, and messages from before a time. */
function chatsStub(microsoft: Microsoft) {
  const channels = channelsStub(microsoft);
  return (call: OutboundCall): Response | undefined => {
    const { method, url, body } = call;
    if (url === `${GRAPH}/search/query`) {
      const { from, size } = (JSON.parse(body) as { requests: [{ from: number; size: number }] }).requests[0];
      const hits = microsoft.hits.slice(from, from + size);
      const container = { total: microsoft.hits.length, moreResultsAvailable: from + size < microsoft.hits.length, ...(hits.length > 0 ? { hits } : {}) };
      return Response.json({ value: [{ searchTerms: [], hitsContainers: [container] }] });
    }
    if (method !== 'GET' || !url.startsWith(GRAPH)) return undefined;
    const { pathname, searchParams } = new URL(url);
    const path = decodeURIComponent(pathname.slice('/v1.0'.length));
    let all: Entry[];
    if (path === '/me/chats') all = microsoft.chats;
    else if (path === `/chats/${CHAT}/messages`) {
      const before = /^createdDateTime lt (\S+)$/.exec(searchParams.get('$filter') ?? '')?.[1];
      all = microsoft.messages.filter(({ createdDateTime }) => !before || Date.parse(String(createdDateTime)) < Date.parse(before));
    } else if (path === `/teams/${TEAM.id}/channels/${CHANNEL.id}/messages`) all = microsoft.posts;
    else if (microsoft.postsOf[path.replace(/^\/teams\/(.+)\/channels\/(.+)\/messages$/, '$1 $2')]) all = microsoft.postsOf[path.replace(/^\/teams\/(.+)\/channels\/(.+)\/messages$/, '$1 $2')] ?? [];
    else if (path.startsWith('/chats/') || path.endsWith('/messages')) {
      return Response.json({ error: { code: 'NotFound', message: 'sample words from Microsoft' } }, { status: 404 });
    } else return channels(call);
    const start = Number(searchParams.get('$skiptoken') ?? 0);
    const end = start + Math.min(microsoft.perPage, Number(searchParams.get('$top') ?? 20));
    const next = new URL(url);
    next.searchParams.set('$skiptoken', String(end));
    return Response.json({ value: all.slice(start, end), ...(end < all.length ? { '@odata.nextLink': next.href } : {}) });
  };
}

/** So that the next request for the same chat or channel does not wait by the real clock. Needs `vi.useRealTimers` afterwards. */
export const aSecondLater = () => vi.useFakeTimers({ toFake: ['Date'], now: Date.now() + 1000 });

/** Lets the fake time go on, a little at a time, until the work is done. */
export async function inTime<T>(work: Promise<T>): Promise<T> {
  let isDone = false;
  void work.catch(() => undefined).finally(() => (isDone = true));
  while (!isDone) await vi.advanceTimersByTimeAsync(50);
  return work;
}

/** Claude connected with both accounts linked and reading Teams switched on. What Microsoft holds may be changed. */
export async function connectedChats(holds: Partial<Microsoft> = {}, { graph, ...options }: HarnessOptions = {}) {
  const microsoft: Microsoft = {
    chats: [sampleChat(1), sampleChat(2)],
    messages: [chatMessage(1), chatMessage(2)],
    posts: [channelPost(1, [chatMessage(3)]), channelPost(2)],
    postsOf: {},
    hits: [searchHit(1), searchHit(2)],
    teams: [[TEAM, OTHER_TEAM]],
    channels: { [TEAM.id]: [[CHANNEL, PRIVATE_CHANNEL]], [OTHER_TEAM.id]: [[OTHER_CHANNEL]] },
    perPage: 50,
    ...holds,
  };
  const stub = chatsStub(microsoft);
  const mail = await connectedMail({ sendEnabled: false, teamsReadEnabled: true, graph: (call) => graph?.(call) ?? stub(call), ...options });
  const list = (args: Entry = {}) => callTool(mail.h, mail.token, 'cec_list_chats', { alias: 'work', ...args });
  const read = (args: Entry = {}) => callTool(mail.h, mail.token, 'cec_read_chat', { alias: 'work', chat_id: CHAT, ...args });
  const channels = (args: Entry = {}) => callTool(mail.h, mail.token, 'cec_list_channels', { alias: 'work', ...args });
  const readChannel = (args: Entry = {}) =>
    callTool(mail.h, mail.token, 'cec_read_channel', { alias: 'work', team: TEAM.displayName, channel: CHANNEL.displayName, ...args });
  const search = (args: Entry = {}) => callTool(mail.h, mail.token, 'cec_search_teams', { alias: 'work', words: 'found', ...args });
  /** The questions that went to Microsoft's search service. */
  const queries = () => mail.h.calls.filter(({ url }) => url === `${GRAPH}/search/query`).map(({ body }) => JSON.parse(body) as unknown);
  /** The requests made to Microsoft Graph so far. */
  const asked = () =>
    mail.h.calls
      .filter(({ url }) => url.startsWith(GRAPH))
      .map(({ url, method }) => {
        const { pathname, searchParams } = new URL(url);
        return { method, path: decodeURIComponent(pathname.slice('/v1.0'.length)), query: Object.fromEntries(searchParams) };
      });
  /** What each pass was asked for. */
  const scopes = () =>
    mail.h.calls.filter(({ url }) => url.endsWith('/oauth2/v2.0/token')).map(({ body }) => new URLSearchParams(body).get('scope'));
  return { ...mail, microsoft, list, read, channels, readChannel, search, queries, asked, scopes };
}
