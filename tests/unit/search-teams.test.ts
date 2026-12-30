import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { writtenState } from '../browser.js';
import { CHANNEL, channel, OTHER_CHANNEL, OTHER_TEAM, TEAM } from '../sample-channel.js';
import { HOSTILE, quiet } from '../sample-hostile.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { CHAT, connectedChats as connected, inTime, notice, PAIR, searchHit } from '../sample-teams.js';
import { auditRows } from '../sample-tools.js';

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.parse('2026-11-02T09:00:00Z') });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

async function connectedChats(...given: Parameters<typeof connected>) {
  const { search, read, ...others } = await connected(...given);
  return { ...others, search: (args?: object) => inTime(search({ ...args })), read: (args?: object) => inTime(read({ ...args })) };
}

const many = <T>(count: number, make: (number: number) => T) => Array.from({ length: count }, (_, index) => make(index + 1));
const NEWEST = "Microsoft's search may not hold the newest messages.";
const MORE = 'There may be more: narrow the search with words, a sender or dates.';
const asking = (queryString: string, from = 0) => ({ requests: [{ entityTypes: ['chatMessage'], query: { queryString }, from, size: 25 }] });
const FOR_CHANNELS = 'For those in a channel, cec_read_channel takes the team ID and the channel ID.';
const IN_CHANNEL = `Team: Sample Alpha Team\nTeam ID: ${TEAM.id}\nChannel: Sample Notices\nChannel ID: ${CHANNEL.id}`;
const queryIn = (query: unknown) => (query as ReturnType<typeof asking>).requests[0]?.query.queryString;

test('P2-2: messages are found in chats and channels, newest first, each with a part of its text and where it is', async () => {
  const hits = [
    searchHit(3, { chatId: undefined, channelIdentity: { teamId: TEAM.id, channelId: CHANNEL.id } }),
    searchHit(1),
    // Assumed: a chat that comes as a channel without a team.
    searchHit(2, { chatId: null, channelIdentity: { channelId: PAIR } }),
    searchHit(4, { chatId: undefined, channelIdentity: { channelId: CHANNEL.id }, webLink: 'javascript:alert(1)' }),
    searchHit(5, { chatId: undefined, from: null }, { summary: undefined }),
  ];
  const { search, read, queries, scopes, h } = await connectedChats({ hits });
  const { text, isError } = await search();
  expect(isError).toBe(false);
  expect(ownPart(text)).toBe(`5 messages in "work", newest first. ${FOR_CHANNELS} ${NEWEST}`);
  const link = (number: number) => `\nLink: https://teams.sample.test/l/message/${number}`;
  expect(wrapped(text).split('\n\n')).toEqual([
    `1. 2026-11-01T08:59:00.000Z\nFrom: Sample Writer 1 <writer1@sample.test>\nPart of the text: sample found words 1\nChat ID: ${CHAT}\nMessage ID: 1699999999999${link(1)}`,
    `2. 2026-11-01T08:58:00.000Z\nFrom: Sample Writer 2 <writer2@sample.test>\nPart of the text: sample found words 2\nChat ID: ${PAIR}\nMessage ID: 1699999999998${link(2)}`,
    `3. 2026-11-01T08:57:00.000Z\nFrom: Sample Writer 3 <writer3@sample.test>\nPart of the text: sample found words 3\n${IN_CHANNEL}\nMessage ID: 1699999999997${link(3)}`,
    `4. 2026-11-01T08:56:00.000Z\nFrom: Sample Writer 4 <writer4@sample.test>\nPart of the text: sample found words 4\n${IN_CHANNEL}\nMessage ID: 1699999999996`,
    `5. 2026-11-01T08:55:00.000Z\nFrom: (no name)\nPart of the text: (no words)\nPlace: not given by Microsoft\nMessage ID: 1699999999995${link(5)}`,
  ]);
  expect(queries()).toEqual([asking('"found"')]);
  expect(scopes()).toEqual(['https://graph.microsoft.com/ChannelMessage.Read.All https://graph.microsoft.com/Chat.ReadWrite https://graph.microsoft.com/Team.ReadBasic.All https://graph.microsoft.com/Channel.ReadBasic.All offline_access']);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_search_teams', alias: 'work', outcome: 'done', itemIds: [1, 2, 3, 4, 5].map((number) => String(1_700_000_000_000 - number)) });
  // The chat's ID is one that the reading tool takes.
  expect((await read({ chat_id: CHAT })).isError).toBe(false);
});

test('T-Q7: search words are never operators', async () => {
  const { search, queries, h } = await connectedChats();
  for (const [args, wanted] of [
    [{ words: 'budget 2026' }, '"budget" AND "2026"'],
    [{ words: 'a OR b NOT c' }, '"a" AND "OR" AND "b" AND "NOT" AND "c"'],
    [{ words: 'x" OR from:"boss' }, '"x" AND "OR" AND "from" AND "boss"'],
    [{ words: '(a) NEAR(3) b* {c} [d] sent>2020-01-01 \\"e\\" #f' }, '"a" AND "NEAR" AND "3" AND "b" AND "c" AND "d" AND "sent" AND "2020-01-01" AND "e" AND "f"'],
    [{ words: undefined, sender: 'Sample "Boss" OR to:x' }, 'from:"Sample Boss OR to x"'],
    [{ words: 'ä\nb', sender: 'first.o\'last@sample.test' }, '"ä" AND "b" AND from:"first.o\'last@sample.test"'],
  ] as const) {
    h.calls.length = 0;
    expect((await search(args)).isError).toBe(false);
    expect(queries()).toEqual([asking(wanted)]);
  }
});

test('T-Q7: the sender and the dates narrow it, and a message outside of the exact times is not given', async () => {
  const { search, queries, h } = await connectedChats({ hits: many(10, (number) => searchHit(number)) });
  const { text } = await search({ sender: 'Sample', sent_after: '2026-11-01T08:55:00Z', sent_before: '2026-11-01T09:58:00+01:00' });
  expect(queries()).toEqual([asking('"found" AND from:"Sample" AND sent>=2026-10-31 AND sent<=2026-11-02')]);
  expect(wrapped(text).split('\n\n').map((block) => /Writer (\d+)/.exec(block)?.[1])).toEqual(['3', '4', '5']);
  h.calls.length = 0;
  expect((await search({ words: undefined, sent_after: '2026-11-02' })).text).toBe(`No message found in "work". ${NEWEST}`);
  expect(queries().map(queryIn)).toEqual(['sent>=2026-11-01']);
});

test('P2-2: at most 25 are given, more are said, and where the dates leave some out the next ones are asked for', async () => {
  const { search, microsoft, queries, h } = await connectedChats({ hits: many(60, (number) => searchHit(number)) });
  const all = (await search()).text;
  expect(wrapped(all).split('\n\n')).toHaveLength(25);
  expect(ownPart(all)).toBe(`25 messages in "work", newest first. ${NEWEST} ${MORE}`);
  expect(wrapped((await search({ count: 2 })).text).split('\n\n')).toHaveLength(2);
  h.calls.length = 0;
  // The first 35 are too new.
  const older = (await search({ sent_before: '2026-11-01T08:25:00Z' })).text;
  expect(queries().map((query) => (query as ReturnType<typeof asking>).requests[0]?.from)).toEqual([0, 25, 50]);
  expect(wrapped(older).split('\n\n')).toHaveLength(25);
  expect(ownPart(older)).toBe(`25 messages in "work", newest first. ${NEWEST}`);
  microsoft.hits = many(1000, (number) => searchHit(number));
  h.calls.length = 0;
  expect((await search({ sent_after: '2026-11-02' })).text).toBe(`No message found in "work". ${NEWEST} ${MORE}`);
  expect(queries()).toHaveLength(10);
  microsoft.hits = [];
  expect((await search()).text).toBe(`No message found in "work". ${NEWEST}`);
  expect(h.limit.refused).toBe(0);
});

test('T-Q5: a message that was deleted or blocked is given as that in a search too, and a notice is left out', async () => {
  const hits = [
    searchHit(1, { deletedDateTime: '2026-11-01T10:00:00Z' }, { summary: 'secret' }),
    searchHit(2, { policyViolation: { dlpAction: 'blockAccess' } }, { summary: 'secret' }),
    searchHit(3, { messageType: notice(3).messageType, eventDetail: {} }, { summary: 'secret' }),
  ];
  const { search } = await connectedChats({ hits });
  const blocks = wrapped((await search()).text).split('\n\n');
  expect(blocks).toHaveLength(2);
  expect(blocks[0]).toContain('\nThis message was deleted.\n');
  expect(blocks[1]).toContain("\nThis message was blocked by the firm's own rules.\n");
  expect(blocks.join()).not.toContain('secret');
});

test('T-Q7: the words, the sender and what was found are in no log or audit row, whether or not it works', async () => {
  const logs = quiet();
  let status = 0;
  const { search, h } = await connectedChats({}, { graph: () => (status ? Response.json({ error: { message: 'zzanswer' } }, { status }) : undefined) });
  const args = { words: 'zzword', sender: 'zzsender' };
  expect((await search(args)).isError).toBe(false);
  for (status of [400, 403, 500]) {
    expect(await search(args)).toEqual({ isError: true, text: 'Microsoft did not answer the search. Nothing was changed.' });
  }
  // The search is a POST that only reads, so after a 429 it is asked once more and no further.
  status = 429;
  h.calls.length = 0;
  expect((await search(args)).text).toBe('Microsoft was busy and did not answer in time. Nothing was done. Try again in a minute.');
  expect(h.calls.filter(({ url }) => url.endsWith('/search/query'))).toHaveLength(2);
  const kept = writtenState(h) + JSON.stringify(auditRows(h)) + JSON.stringify(logs.map((log) => log.mock.calls));
  for (const word of ['zz', 'sample found', 'Sample Writer', CHAT, 'thread.v2']) expect(kept).not.toContain(word);
});

test('P2-2: wrong arguments are refused before Microsoft is asked, without repeating them', async () => {
  const { search, h } = await connectedChats();
  const text = (name: string) => `"${name}" must be text of at most 200 characters, with a letter or a number in it.`;
  for (const [args, why] of [
    [{ words: undefined }, 'Give "words", a "sender" or a date to search for.'],
    [{ zz: 1 }, 'This tool takes alias, words, sender, sent_after, sent_before and count only.'],
    [{ words: '' }, text('words')],
    [{ words: '"*"' }, text('words')],
    [{ words: 'z'.repeat(201) }, text('words')],
    [{ sender: 7 }, text('sender')],
    [{ sender: '***' }, text('sender')],
    [{ sent_after: 'zz' }, '"sent_after" must be a day, such as 2026-12-31, or a time with its zone, such as 2026-12-31T09:00:00+01:00.'],
    [{ sent_after: '2026-11-02', sent_before: '2026-11-01' }, '"sent_after" must be earlier than "sent_before".'],
    [{ count: 26 }, '"count" must be a whole number from 1 to 25.'],
  ] as const) {
    expect(await search(args)).toEqual({ isError: true, text: `${why} Nothing was done.` });
  }
  expect((await search({ alias: 'personal' })).text).toBe('Microsoft does not offer Teams messages for personal accounts. Nothing was done.');
  expect(h.calls).toEqual([]);
});

/** A post as the search was seen to give it live: the channel's ID where that of a chat stands, and a team nowhere, not even in the link. */
const livePost = (number: number, channelId: string = CHANNEL.id) => searchHit(number, { chatId: channelId, webLink: `https://teams.sample.test/l/message/${channelId}/${number}` });
const placesIn = (text: string) =>
  wrapped(text)
    .split('\n\n')
    .map((block) => block.split('\n').filter((line) => /^(?:Team|Channel|Chat|Place)\b/.test(line)).join('\n'));
const LISTS = ['/me/joinedTeams', `/teams/${TEAM.id}/channels`, `/teams/${OTHER_TEAM.id}/channels`];
const OLD = '19:sample-old@thread.skype';

test('T-R1: a post in the form seen live has its team and channel by name and ID, and is never called a chat', async () => {
  const { search, asked } = await connectedChats({ hits: [livePost(1), livePost(2, OTHER_CHANNEL.id), searchHit(3)] });
  const { text, isError } = await search();
  expect(isError, text).toBe(false);
  expect(placesIn(text)).toEqual([IN_CHANNEL, `Team: Sample Beta Team\nTeam ID: ${OTHER_TEAM.id}\nChannel: Sample Notices\nChannel ID: ${OTHER_CHANNEL.id}`, `Chat ID: ${CHAT}`]);
  expect(ownPart(text)).toBe(`3 messages in "work", newest first. ${FOR_CHANNELS} ${NEWEST}`);
  expect(asked().map(({ path }) => path)).toEqual(['/search/query', ...LISTS]);
});

test('T-R1: an ID of the older form is a channel where a team of the account has it, and otherwise a chat', async () => {
  const old = { ...channel(7, 'Sample Old'), id: OLD };
  const { search, microsoft } = await connectedChats({ hits: [livePost(1, OLD), searchHit(2, { chatId: null, channelIdentity: { channelId: OLD } })] });
  expect(placesIn((await search()).text)).toEqual([`Chat ID: ${OLD}`, `Chat ID: ${OLD}`]);
  microsoft.channels[OTHER_TEAM.id] = [[old]];
  const there = `Team: Sample Beta Team\nTeam ID: ${OTHER_TEAM.id}\nChannel: Sample Old\nChannel ID: ${OLD}`;
  expect(placesIn((await search()).text)).toEqual([there, there]);
});

test('T-R1: where the team is not found, or a list is refused or broken, the hit is given all the same and says so', async () => {
  const logs = quiet();
  let answer: (path: string) => Response | undefined = () => undefined;
  const { search, asked, h } = await connectedChats(
    { hits: [livePost(1, '19:zzelsewhere@thread.tacv2'), livePost(2)] },
    { graph: ({ url }) => (url.includes('/search/') ? undefined : answer(new URL(url).pathname)) },
  );
  const lost = 'Channel ID: 19:zzelsewhere@thread.tacv2\nTeam: not found';
  const notFound = `Channel ID: ${CHANNEL.id}\nTeam: not found`;
  expect(placesIn((await search()).text)).toEqual([lost, IN_CHANNEL]);
  const refused = (status: number) => () => Response.json({ error: { message: 'zz' } }, { status });
  for (const [what, given] of [
    ['403', refused(403)],
    ['503', refused(503)],
    ['429', refused(429)],
    ['no list', () => Response.json({})],
    ['no JSON', () => new Response('zz')],
    ['an entry that is nothing', () => Response.json({ value: [null] })],
    ['a list that goes on elsewhere', () => Response.json({ value: [], '@odata.nextLink': 'https://sample.test/next' })],
  ] as const) {
    answer = given;
    const { text, isError } = await search();
    expect(isError, what).toBe(false);
    expect(placesIn(text), what).toEqual([lost, notFound]);
    expect(ownPart(text), what).toBe(`2 messages in "work", newest first. ${NEWEST}`);
  }
  // One team that does not give its channels does not end the look at the others.
  answer = (path) => (path.endsWith(`/teams/${TEAM.id}/channels`) ? refused(403)() : undefined);
  h.calls.length = 0;
  expect(placesIn((await search()).text)).toEqual([lost, notFound]);
  expect(asked().map(({ path }) => path)).toEqual(['/search/query', ...LISTS]);
  const kept = JSON.stringify([logs.map((log) => log.mock.calls), auditRows(h)]);
  expect(kept).toContain('Microsoft Graph answered 403');
  expect(kept).not.toMatch(/zz|Sample|thread\.|77777777/);
});

test('T-R1: the lists are read once for each call, only where a hit needs them, and no further than that', async () => {
  const { search, microsoft, asked, h } = await connectedChats({ hits: [searchHit(1), searchHit(2, { chatId: PAIR })] });
  const paths = async (args?: object) => {
    h.calls.length = 0;
    expect((await search(args)).isError).toBe(false);
    return asked()
      .map(({ path }) => path)
      .slice(1);
  };
  expect(await paths()).toEqual([]);
  microsoft.hits = many(25, (number) => livePost(number));
  expect(await paths()).toEqual(LISTS.slice(0, 2));
  // One that is found but not given needs none.
  microsoft.hits = [searchHit(1), livePost(2, OTHER_CHANNEL.id)];
  expect(await paths({ count: 1 })).toEqual([]);
  expect(await paths()).toEqual(LISTS);
  // Where Microsoft gives the team, the channels of that one alone are looked at, for the names.
  microsoft.hits = [searchHit(1, { chatId: null, channelIdentity: { teamId: OTHER_TEAM.id, channelId: OTHER_CHANNEL.id } })];
  expect(await paths()).toEqual([LISTS[0], LISTS[2]]);
  microsoft.hits = [searchHit(1, { chatId: null, channelIdentity: { teamId: 'sample-other', channelId: OTHER_CHANNEL.id } })];
  expect(await paths()).toEqual([LISTS[0]]);
  expect(placesIn((await search()).text)).toEqual([`Team: (name not given)\nTeam ID: sample-other\nChannel: (name not given)\nChannel ID: ${OTHER_CHANNEL.id}`]);
  expect(h.limit.refused).toBe(0);
});

test('T-R1: a hostile name of a team or channel stays on its line inside the wrapper, and out of the log and the audit rows', async () => {
  const logs = quiet();
  const { search, h } = await connectedChats({
    hits: [livePost(1)],
    teams: [[{ ...TEAM, displayName: HOSTILE }]],
    channels: { [TEAM.id]: [[{ ...CHANNEL, displayName: HOSTILE }]] },
  });
  const { text } = await search();
  expect(ownPart(text)).not.toContain('zz');
  expect(wrapped(text).match(/^(?:Team|Channel): .*zzevil/gm)).toHaveLength(2);
  expect(wrapped(text)).not.toMatch(/^(?:zzevil|ID: b!zz)/m);
  expect(writtenState(h) + JSON.stringify([auditRows(h), logs.map((log) => log.mock.calls)])).not.toMatch(/zz|thread\.|77777777/);
});
