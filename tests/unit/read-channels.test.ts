import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { writtenState } from '../browser.js';
import { GRAPH, TENANT } from '../helpers.js';
import { OTHER_FIRM } from '../sample-answer.js';
import { CHANNEL, channel, incoming, OTHER_TEAM, PRIVATE_CHANNEL, team, TEAM } from '../sample-channel.js';
import { HOSTILE, quiet } from '../sample-hostile.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { channelPost, chatMessage, connectedChats as connected, inTime, member, notice, sampleChat, searchHit } from '../sample-teams.js';
import { auditRows } from '../sample-tools.js';

// Between two requests for the same channel a second passes. No test waits for it by the real clock.
beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.parse('2026-11-02T09:00:00Z') });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

/** The same, where the time goes on while Claude waits for an answer. */
async function connectedChats(...given: Parameters<typeof connected>) {
  const { list, read, channels, readChannel, search, ...others } = await connected(...given);
  const timed = (ask: typeof list) => (args?: object) => inTime(ask({ ...args }));
  return { ...others, list: timed(list), read: timed(read), channels: timed(channels), readChannel: timed(readChannel), search: timed(search) };
}

const many = <T>(count: number, make: (number: number) => T) => Array.from({ length: count }, (_, index) => make(index + 1));
const html = (content: string) => ({ body: { contentType: 'html', content } });
const passFor = (...names: string[]) => [...names.map((name) => `https://graph.microsoft.com/${name}`), 'offline_access'].join(' ');
/** The place, then each post and each reply, one text each. */
const blocksOf = (text: string) => wrapped(text).split(/\n\n(?=(?:Post|Reply) \d+ of )/);
const repliesIn = (text: string) => wrapped(text).split('\n').filter((line) => line.startsWith('Replies: '));
const SHORT = 'Not all replies are here, or it is not known whether they are: each post says so.';

test('P2-1: the teams are listed, archived ones too, each with its ID', async () => {
  const microsoft = { teams: [[TEAM], [{ ...OTHER_TEAM, isArchived: true }, { id: 'sample-third', displayName: 'Third\nTeam', isArchived: null }]] };
  const { channels, asked, scopes, h } = await connectedChats(microsoft);
  const { text, isError } = await channels();
  expect(isError).toBe(false);
  expect(ownPart(text)).toBe('3 teams that "work" is in.');
  expect(wrapped(text).split('\n\n')).toEqual([
    `1. Sample Alpha Team\nArchived: no\nTeam ID: ${TEAM.id}`,
    `2. Sample Beta Team\nArchived: yes\nTeam ID: ${OTHER_TEAM.id}`,
    '3. Third Team\nArchived: not known\nTeam ID: sample-third',
  ]);
  expect(asked().map(({ method, path }) => `${method} ${path}`)).toEqual(['GET /me/joinedTeams', 'GET /me/joinedTeams', 'GET /me/teamwork/associatedTeams', 'GET /me/teamwork/associatedTeams']);
  expect(scopes()).toEqual([passFor('Team.ReadBasic.All', 'Channel.ReadBasic.All')]);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_list_channels', alias: 'work', outcome: 'done', itemIds: [] });
});

test('P2-1: the channels of a team are listed by its whole name or ID, and a shared or an archived one says so', async () => {
  const kinds = [
    { ...CHANNEL, isArchived: false },
    PRIVATE_CHANNEL,
    { ...channel(4, 'Sample Shared', 'shared'), isArchived: true },
    channel(5, 'Sample Odd', 'unknownFutureValue'),
  ];
  const { channels, h } = await connectedChats({ teams: [[{ ...TEAM, isArchived: true }]], channels: { [TEAM.id]: [kinds] } });
  const { text } = await channels({ team: 'sample alpha TEAM' });
  expect(ownPart(text)).toBe('4 channels that "work" can see in this team.');
  expect(wrapped(text).split('\n\n')).toEqual([
    `Team: Sample Alpha Team\nArchived: yes\nTeam ID: ${TEAM.id}`,
    `1. Sample Notices\nKind: standard\nArchived: no\nChannel ID: ${CHANNEL.id}`,
    `2. Sample Private Room\nKind: private\nArchived: not known\nChannel ID: ${PRIVATE_CHANNEL.id}`,
    '3. Sample Shared\nKind: shared\nArchived: yes\nChannel ID: 19:sample-channel-4@thread.tacv2',
    '4. Sample Odd\nKind: not known\nArchived: not known\nChannel ID: 19:sample-channel-5@thread.tacv2',
  ]);
  // Only when asked for does Microsoft call a shared channel by its name.
  for (const { headers } of h.calls.slice(-2)) expect(headers.get('prefer')).toContain('include-unknown-enum-members');
  expect((await channels({ team: TEAM.id })).text).toBe(text);
});

test('P2-1: a team or channel that is not named whole, or that two have, is refused with the names to choose from', async () => {
  const twin = channel(9, 'Sample Notices');
  const { channels, readChannel, microsoft, asked } = await connectedChats();
  for (const ask of [channels, readChannel]) {
    const { text, isError } = await ask({ team: 'Sample Alpha' });
    expect(isError).toBe(true);
    expect(ownPart(text)).toContain('"team" is not the whole name or the ID of a team this account is in.');
    expect(wrapped(text)).toBe('Sample Alpha Team\nSample Beta Team');
  }
  microsoft.channels = { [TEAM.id]: [[CHANNEL, twin]] };
  const { text } = await readChannel();
  expect(ownPart(text)).toContain('"channel" matches 2 channels this account can see in that team: give the ID of one.');
  expect(wrapped(text)).toBe(`Sample Notices (${CHANNEL.id})\nSample Notices (${twin.id})`);
  expect(asked().filter(({ path }) => path.endsWith('/messages'))).toEqual([]);
  expect((await readChannel({ channel: CHANNEL.id })).isError).toBe(false);
});

test('P2-1: no team and no channel is said, and a list too long for one answer is cut and says so', async () => {
  const { channels, microsoft } = await connectedChats({ teams: [[]] });
  expect((await channels()).text).toBe('No team found that "work" is in.');
  microsoft.teams = [many(400, (number) => ({ id: `sample-team-${number}`, displayName: `Sample ${'x'.repeat(60)} ${number}`, isArchived: false }))];
  const { text } = await channels();
  const given = wrapped(text).split('\n\n').length;
  expect(given).toBeLessThan(400);
  expect(wrapped(text).length).toBeLessThan(21_000);
  expect(ownPart(text)).toBe(`400 teams that "work" is in. Only the first ${given} fit into one answer. The others can be used by their whole names.`);
});

test('P2-1: a channel is read newest first, each post with its replies, and only looked at', async () => {
  const posts = [channelPost(5, [], { subject: 'sample\nsubject' }), channelPost(1, [chatMessage(4), chatMessage(3)])];
  const { readChannel, asked, scopes, h } = await connectedChats({ posts });
  const { text, isError } = await readChannel();
  expect(isError).toBe(false);
  expect(ownPart(text)).toBe('2 posts of this channel in "work", newest first, each with its replies, newest first. Each line of their text starts with "| ".');
  expect(blocksOf(text)).toEqual([
    'Team: Sample Alpha Team\nChannel: Sample Notices',
    'Post 1 of 2\nDate: 2026-11-01T08:59:00.250Z\nFrom: Sample Writer 1\nText:\n| sample words 1\nPost ID: 1699999999999\nReplies: 2',
    'Reply 1 of 2 to post 1\nDate: 2026-11-01T08:57:00.250Z\nFrom: Sample Writer 3\nText:\n| sample words 3',
    'Reply 2 of 2 to post 1\nDate: 2026-11-01T08:56:00.250Z\nFrom: Sample Writer 4\nText:\n| sample words 4',
    'Post 2 of 2\nDate: 2026-11-01T08:55:00.250Z\nFrom: Sample Writer 5\nSubject: sample subject\nText:\n| sample words 5\nPost ID: 1699999999995\nReplies: none',
  ]);
  expect(asked().at(-1)).toEqual({ method: 'GET', path: `/teams/${TEAM.id}/channels/${CHANNEL.id}/messages`, query: { $expand: 'replies', $top: '20' } });
  expect(asked().map(({ method }) => method)).toEqual(['GET', 'GET', 'GET']);
  expect(scopes()).toEqual([passFor('Team.ReadBasic.All', 'Channel.ReadBasic.All', 'ChannelMessage.Read.All')]);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_read_channel', outcome: 'done', itemIds: ['1699999999999', '1699999999997', '1699999999996', '1699999999995'] });
});

test('P2-1: a shared channel, an archived one and one of an archived team can be read', async () => {
  for (const [team, place] of [[TEAM, { ...CHANNEL, membershipType: 'shared' }], [TEAM, { ...CHANNEL, isArchived: true }], [{ ...TEAM, isArchived: true }, CHANNEL]] as const) {
    const { readChannel } = await connectedChats({ teams: [[team]], channels: { [TEAM.id]: [[place]] } });
    expect((await readChannel()).isError).toBe(false);
  }
});

test('T-Q5: chat and channel messages come wrapped, as plain text, with deleted, blocked and system messages, files and pictures as what they are', async () => {
  const attachments = [{ id: 'f1', contentType: 'reference', name: 'plan.pdf', contentUrl: 'https://files.sample.test/plan.pdf' }];
  const secret = { subject: 'secret subject', ...html('<p>secret</p>'), attachments };
  const kinds = [
    chatMessage(1, { ...html('<p>Hello <b>all</b></p><img src="https://x.sample.test/a.png"><attachment id="f1"></attachment>'), attachments }),
    chatMessage(2, { ...secret, deletedDateTime: '2026-11-01T10:00:00Z' }),
    chatMessage(3, { ...secret, policyViolation: { dlpAction: 'blockAccess' } }),
    notice(4),
  ];
  const asPost = (message: Record<string, unknown>) => ({ ...message, replies: [], 'replies@odata.count': 0 });
  const { read, readChannel } = await connectedChats({ messages: kinds, posts: [channelPost(1, kinds), ...kinds.slice(1).map(asPost)] });
  const file = 'File: plan.pdf, https://files.sample.test/plan.pdf\nText:\n| Hello all\n| [picture][file]';
  const deleted = 'From: Sample Writer 2\nThis message was deleted.';
  const blocked = "From: Sample Writer 3\nThis message was blocked by the firm's own rules.";
  const [chat, inChannel] = [(await read()).text, (await readChannel()).text];
  const inChat = wrapped(chat).split(/\n\n(?=Message )/);
  expect(inChat).toHaveLength(3);
  const [, , ...others] = blocksOf(inChannel);
  expect(others).toHaveLength(5);
  // The same three as messages, as replies and, for the last two, as posts of their own.
  for (const [blocks, wanted] of [[inChat, [file, deleted, blocked]], [others, [file, deleted, blocked, deleted, blocked]]] as const) {
    wanted.forEach((part, index) => expect(blocks[index]).toContain(part));
  }
  for (const text of [chat, inChannel]) {
    expect(text).not.toContain('secret');
    expect(ownPart(text)).toContain('Notices, such as who was added, are left out.');
  }
});

test('T-Q5: nothing hostile in a name, a subject or a text gets out of the wrapper, or into a log or an audit row', async () => {
  const logs = quiet();
  const attachments = [{ id: 'f', contentType: 'reference', name: HOSTILE, contentUrl: 'https://x.sample.test/zz' }];
  const evil = { from: { user: { displayName: HOSTILE } }, subject: HOSTILE, body: { contentType: 'text', content: HOSTILE }, attachments };
  const { list, read, channels, readChannel, search, h } = await connectedChats({
    chats: [sampleChat(1, { topic: HOSTILE, members: [member(HOSTILE, 'zz@sample.test')] })],
    messages: [chatMessage(1, evil)],
    posts: [channelPost(1, [chatMessage(2, evil)], evil)],
    hits: [searchHit(1, { ...evil, from: { emailAddress: { name: HOSTILE, address: 'zz@sample.test' } } }, { summary: HOSTILE })],
    teams: [[{ ...TEAM, displayName: HOSTILE }]],
    channels: { [TEAM.id]: [[{ ...CHANNEL, displayName: HOSTILE }]] },
  });
  const ids = { team: TEAM.id, channel: CHANNEL.id };
  for (const ask of [list, read, channels, () => channels({ team: TEAM.id }), () => readChannel(ids), search, () => readChannel({ team: 'x' })]) {
    const { text } = await ask();
    // `wrapped` throws where the wrapper ends early.
    expect(wrapped(text)).toContain('zzevil');
    expect(ownPart(text)).not.toContain('zz');
    expect(wrapped(text)).not.toMatch(/^(?:zzevil|ID: b!zz)/m);
  }
  const kept = writtenState(h) + JSON.stringify(auditRows(h)) + JSON.stringify(logs.map((log) => log.mock.calls));
  for (const word of ['zz', CHANNEL.id, encodeURIComponent(CHANNEL.id), 'thread.']) expect(kept).not.toContain(word);
});

test('T-Q6: more than 50 messages of a chat and more than 25 people are said', async () => {
  const people = { members: many(25, (number) => member(`Sample ${number}`)) };
  const { list, read, h } = await connectedChats({ chats: [sampleChat(1, people)], messages: many(51, (number) => chatMessage(number)) });
  expect(ownPart((await list()).text)).toContain('a chat with 25 may have more.');
  const { text } = await read();
  expect(ownPart(text)).toMatch(/^50 messages .* There may be older ones: for those, give 2026-11-01T08:10:00\.250Z as "sent_before"\.$/);
  expect(h.limit.refused).toBe(0);
});

test('T-Q6, T-R5: replies count as all where Microsoft names no next page and no higher number, and otherwise the post and the first lines say so', async () => {
  const replies = [chatMessage(8), chatMessage(9)];
  const next = { 'replies@odata.nextLink': 'https://graph.microsoft.com/v1.0/teams/x/channels/y/messages/z/replies?$skiptoken=1' };
  const noNumber = { 'replies@odata.count': undefined };
  const whole = [
    [channelPost(1, replies), 'Replies: 2'],
    [channelPost(2, replies, noNumber), 'Replies: 2'],
    [channelPost(3, [], noNumber), 'Replies: none'],
    [channelPost(4, [], { 'replies@odata.count': null, 'replies@odata.nextLink': null }), 'Replies: none'],
    [channelPost(5, []), 'Replies: none'],
  ] as const;
  const notGiven = 'Replies: not given by Microsoft, so it is not known whether there are any';
  const short = [
    [channelPost(6, replies, { 'replies@odata.count': 7 }), 'Replies: 2, and there are more'],
    [channelPost(7, replies, next), 'Replies: 2, and there are more'],
    [channelPost(8, replies, { ...next, ...noNumber }), 'Replies: 2, and there are more'],
    [channelPost(9, [], { 'replies@odata.count': 1 }), 'Replies: none given, and there are more'],
    [channelPost(10, [], { replies: undefined, ...noNumber }), notGiven],
    [channelPost(11, [], { replies: null, 'replies@odata.count': 0 }), notGiven],
  ] as const;
  const { readChannel, microsoft } = await connectedChats({ posts: whole.map(([post]) => post) });
  const all = (await readChannel()).text;
  expect(repliesIn(all)).toEqual(whole.map(([, line]) => line));
  expect(ownPart(all)).not.toContain(SHORT);
  for (const [post, line] of short) {
    microsoft.posts = [post];
    const { text } = await readChannel();
    expect(repliesIn(text)).toEqual([line]);
    expect(ownPart(text), line).toContain(SHORT);
  }
});

test('T-Q6: at most 20 posts are given, notices aside, and older ones are said', async () => {
  const posts = [...many(5, (number) => ({ ...notice(number), replies: [] })), ...many(30, (number) => channelPost(number + 5))];
  const { readChannel, microsoft, h } = await connectedChats({ posts, perPage: 10 });
  const all = (await readChannel()).text;
  expect(blocksOf(all)).toHaveLength(21);
  expect(ownPart(all)).toMatch(/^20 posts .* Notices, such as who was added, are left out\. There are older posts, which are not given\.$/);
  const few = (await readChannel({ count: 3 })).text;
  expect(blocksOf(few)).toHaveLength(4);
  expect(ownPart(few)).toMatch(/There are older posts, which are not given: "count" can be up to 20\.$/);
  microsoft.posts = many(20, (number) => channelPost(number));
  expect(ownPart((await readChannel()).text)).not.toContain('older');
  microsoft.posts = [];
  expect(ownPart((await readChannel()).text)).toBe('No post found in this channel in "work".');
  expect(h.limit.refused).toBe(0);
});

test('T-Q6: an answer holds 20,000 characters: the posts come first, their replies share the rest, and what is left out is said', async () => {
  const long = (number: number, length: number, of = 'x') => chatMessage(number, html(`<p>${of.repeat(length)}</p>`));
  const { readChannel, microsoft } = await connectedChats({
    posts: many(20, (number) => channelPost(number, many(300, (reply) => long(100 + reply, 300)))),
  });
  const busy = (await readChannel()).text;
  expect(wrapped(busy).length).toBeLessThan(23_000);
  const lines = repliesIn(busy);
  expect(lines).toHaveLength(20);
  for (const line of lines) expect(line).toMatch(/^Replies: [1-9]\d* of the 300 that Microsoft gave$/);
  expect(ownPart(busy)).toContain(SHORT);
  // A thousand replies without a text are not endless either.
  microsoft.posts = [channelPost(1, many(1000, (number) => chatMessage(number, { deletedDateTime: '2026-11-01T10:00:00Z' })))];
  expect(wrapped((await readChannel()).text).length).toBeLessThan(23_000);
  // Posts alone can be too much, and one alone too long.
  microsoft.posts = many(3, (number) => channelPost(number, [], html(`<p>${'y'.repeat(9000)}</p>`)));
  const two = (await readChannel()).text;
  expect(blocksOf(two)).toHaveLength(3);
  expect(ownPart(two)).toMatch(/Not all posts that were asked for fit into one answer\. There are older posts, which are not given\.$/);
  // A higher count would bring no more of them.
  expect(ownPart((await readChannel({ count: 10 })).text)).toMatch(/fit into one answer\. There are older posts, which are not given\.$/);
  microsoft.posts = [channelPost(1, [long(2, 5)], html(`<p>${'z'.repeat(25_000)}</p>`))];
  const one = (await readChannel()).text;
  expect(wrapped(one)).toMatch(/Text, only its first 19,\d{3} characters:\n\| z{19000}/);
  expect(repliesIn(one)).toEqual(['Replies: 0 of the 1 that Microsoft gave']);
});

test('P2-1: wrong arguments are refused before Microsoft is asked, without repeating them', async () => {
  const { channels, readChannel, h } = await connectedChats();
  const name = (what: string) => `"${what}" must be the whole name or the ID, on one line.`;
  for (const [ask, args, why] of [
    [channels, { zz: 1 }, 'This tool takes alias and team only.'],
    [channels, { team: '' }, name('team')],
    [channels, { team: 'zz\nzz' }, name('team')],
    [readChannel, { zz: 1 }, 'This tool takes alias, team, channel and count only.'],
    [readChannel, { team: 7 }, name('team')],
    [readChannel, { channel: undefined }, name('channel')],
    ...[0, 21, 1.5, '3'].map((count) => [readChannel, { count }, '"count" must be a whole number from 1 to 20.'] as const),
  ] as const) {
    expect(await ask(args)).toEqual({ isError: true, text: `${why} Nothing was done.` });
  }
  for (const ask of [channels, readChannel]) {
    expect((await ask({ alias: 'personal' })).text).toBe('Microsoft does not offer Teams messages for personal accounts. Nothing was done.');
  }
  expect(h.calls).toEqual([]);
});

test('P2-1: a channel that Microsoft does not give is refused, any other failure is explained, and both tools work on a read-only account', async () => {
  const logs = quiet();
  let status = 0;
  const graph = () => (status ? Response.json({ error: { message: 'zz words' } }, { status }) : undefined);
  const { channels, readChannel, setReadOnly } = await connectedChats({}, { graph });
  await setReadOnly('work', 'on');
  expect((await channels()).isError).toBe(false);
  expect((await readChannel()).isError).toBe(false);
  const refused = { isError: true, text: 'Microsoft does not let "work" read this channel, or it is not there. Nothing was done.' };
  expect(await readChannel({ channel: PRIVATE_CHANNEL.id })).toEqual(refused);
  for (status of [403, 404]) expect(await readChannel()).toEqual(refused);
  for (status of [400, 500]) {
    expect(await channels()).toEqual({ isError: true, text: 'Microsoft did not give the teams or channels. Nothing was changed.' });
    expect(await readChannel()).toEqual({ isError: true, text: 'Microsoft did not give the posts. Nothing was changed.' });
  }
  expect(JSON.stringify(logs.map((log) => log.mock.calls))).not.toContain('zz');
});

const HOME = team(8, 'Sample Home Team');
const FAR = team(9, 'Sample Far Team');
const SHARED = incoming(21, 'Sample Shared', HOME.id);
const NOT_LISTED = 'Channels shared by others could not be listed.';
const associated = [[{ id: HOME.id, displayName: HOME.displayName, tenantId: TENANT.toUpperCase() }], [{ id: FAR.id, displayName: FAR.displayName, tenantId: OTHER_FIRM }]];
const refusing = (part: string, answer: () => Response) => ({ graph: ({ url }: { url: string }) => (url.includes(part) ? answer() : undefined) });
const BROKEN = [
  ['403', () => Response.json({ error: { message: 'zz' } }, { status: 403 })],
  ['404', () => Response.json({}, { status: 404 })],
  ['503', () => Response.json({}, { status: 503 })],
  ['429', () => Response.json({}, { status: 429 })],
  ['no list', () => Response.json({})],
  ['no JSON', () => new Response('zz')],
  ['an entry without an ID', () => Response.json({ value: [{ displayName: 'zz' }] })],
  ['an entry that is nothing', () => Response.json({ value: [null] })],
  ['a list that goes on elsewhere', () => Response.json({ value: [], '@odata.nextLink': 'https://sample.test/zz' })],
] as const;

test('T-R3: teams in which the account is only in a shared channel are listed after its own, with another firm named as that', async () => {
  const { channels, microsoft, asked, h } = await connectedChats({ associated });
  const { text, isError } = await channels();
  expect(isError, text).toBe(false);
  expect(ownPart(text)).toBe('2 teams that "work" is in. 2 teams in which "work" is only in shared channels.');
  expect(wrapped(text).split('\n\n').slice(2)).toEqual([
    `3. Sample Home Team\nOnly shared channels\nArchived: not known\nTeam ID: ${HOME.id}`,
    `4. Sample Far Team\nOnly shared channels\nIn another firm\nArchived: not known\nTeam ID: ${FAR.id}`,
  ]);
  expect(asked().every(({ method }) => method === 'GET')).toBe(true);
  // Without a word from Microsoft the firm is not taken for the account's own.
  microsoft.associated = [[{ id: HOME.id, displayName: 'x' }]];
  expect(wrapped((await channels()).text)).toContain('Only shared channels\nFirm: not known\n');
  expect(h.limit.refused).toBe(0);
});

test('T-R3: channels that other teams share with a team are listed with the ID of the team they belong to, and only from an address of the known form', async () => {
  const at = (address: unknown) => incoming(22, 'Sample Odd', HOME.id, { '@odata.id': address });
  const { channels, readChannel, microsoft, asked } = await connectedChats({ incoming: { [TEAM.id]: [[SHARED], [CHANNEL]] } });
  const { text } = await channels({ team: TEAM.displayName });
  expect(ownPart(text)).toBe('2 channels that "work" can see in this team. 1 channel that other teams share with this one.');
  expect(wrapped(text).split('\n\n').at(-1)).toBe(`3. Sample Shared\nKind: shared\nShared by another team, whose ID is ${HOME.id}\nArchived: not known\nChannel ID: ${SHARED.id}`);

  const { id } = at('');
  const good = `${GRAPH}/tenants/${TENANT}/teams/${HOME.id}/channels/${id}`;
  // Written in the way of an address it is the same ID.
  microsoft.incoming = { [TEAM.id]: [[at(good.replace(id, encodeURIComponent(id)))]] };
  expect(wrapped((await channels({ team: TEAM.id })).text)).toContain(`whose ID is ${HOME.id}\n`);
  for (const address of [
    undefined,
    7,
    good.replace('https://graph.microsoft.com', 'https://sample.test'),
    good.replace('https://', 'http://'),
    good.replace('https://', 'https://zz@'),
    good.replace('/v1.0/', '/beta/'),
    good.replace(`/tenants/${TENANT}`, ''),
    good.replace(HOME.id, `${HOME.id}/../${TEAM.id}`),
    good.replace(HOME.id, 'zz'),
    good.replace(HOME.id, `(${HOME.id})`),
    good.replace(id, CHANNEL.id),
    good.replace(id, `${id}%`),
    `${good}/messages`,
    `${good}?zz=1`,
    `${good}#zz`,
    ` ${good}`,
    `${good}\n`,
  ]) {
    microsoft.incoming = { [TEAM.id]: [[at(address)]] };
    const listed = (await channels({ team: TEAM.id })).text;
    expect(wrapped(listed), String(address)).toContain('\nShared by another team, whose ID Microsoft does not give in a known form\n');
    expect(listed).not.toContain('zz');
    const before = asked().length;
    const refused = await readChannel({ channel: 'Sample Odd' });
    expect(refused, String(address)).toEqual({ isError: true, text: 'Another team shares that channel, and Microsoft does not say in a known form which one, so it cannot be read here. Nothing was done.' });
    expect(asked().slice(before).some(({ path }) => path.endsWith('/messages'))).toBe(false);
  }
  expect(asked().every(({ path }) => /^\/(?:me|teams)\//.test(path))).toBe(true);
});

test('T-R3: a shared channel is read with the ID of the team it belongs to, by the name of the team it is shared with or by both IDs, and never with the firm in the address', async () => {
  const postsOf = { [`${HOME.id} ${SHARED.id}`]: [channelPost(1)] };
  const { readChannel, asked, h } = await connectedChats({ associated, postsOf, incoming: { [TEAM.id]: [[SHARED]] } });
  const path = `/teams/${HOME.id}/channels/${SHARED.id}/messages`;
  for (const args of [{ channel: 'sample shared' }, { channel: SHARED.id }, { team: HOME.id, channel: SHARED.id }, { team: 'Sample Home Team', channel: SHARED.id }]) {
    h.calls.length = 0;
    const { text, isError } = await readChannel(args);
    expect(isError, text).toBe(false);
    expect(ownPart(text)).toMatch(/^1 post of this channel/);
    expect(asked().at(-1)?.path).toBe(path);
    expect(JSON.stringify(asked())).not.toContain('tenants');
  }
  expect(blocksOf((await readChannel({ channel: SHARED.id })).text)[0]).toBe(`Team: Sample Alpha Team\nChannel: Sample Shared\nShared by another team, whose ID is ${HOME.id}`);
  expect(blocksOf((await readChannel({ team: HOME.id, channel: SHARED.id })).text)[0]).toBe('Team: Sample Home Team\nChannel: (name not given)');
  expect(h.limit.refused).toBe(0);
  // A channel of the account's own needs none of these lists, and is read as before.
  h.calls.length = 0;
  await readChannel();
  expect(asked().map((each) => each.path)).toEqual(['/me/joinedTeams', `/teams/${TEAM.id}/channels`, `/teams/${TEAM.id}/channels/${CHANNEL.id}/messages`]);
});

test('T-R3: where the team of a shared channel is in no list, both IDs are enough, and a name is not', async () => {
  const postsOf = { [`${HOME.id} ${SHARED.id}`]: [channelPost(1)] };
  const { readChannel, asked, h } = await connectedChats({ postsOf });
  expect((await readChannel({ team: HOME.id, channel: SHARED.id })).isError).toBe(false);
  expect(await readChannel({ team: FAR.id, channel: SHARED.id })).toEqual({ isError: true, text: 'Microsoft does not let "work" read this channel, or it is not there. Nothing was done.' });
  h.calls.length = 0;
  for (const args of [{ team: HOME.id, channel: 'Sample Shared' }, { team: 'zz', channel: SHARED.id }, { team: HOME.id, channel: `${SHARED.id}/../zz` }, { team: '..', channel: SHARED.id }]) {
    const { text, isError } = await readChannel(args);
    expect(isError).toBe(true);
    expect(ownPart(text)).toContain('"team" is not the whole name or the ID of a team this account is in.');
  }
  expect(asked().filter(({ path }) => !path.startsWith('/me/'))).toEqual([]);
});

test('T-R3: a team that the account is not in lists its channels where Microsoft gives them, and otherwise that is said', async () => {
  quiet();
  const postsOf = { [`${HOME.id} ${SHARED.id}`]: [channelPost(1)] };
  const { channels, readChannel, microsoft } = await connectedChats({ associated, postsOf });
  const closed = await channels({ team: 'Sample Far Team' });
  expect(closed.isError).toBe(false);
  expect(ownPart(closed.text)).toBe(NOT_LISTED);
  expect(wrapped(closed.text)).toBe(`Team: Sample Far Team\nOnly shared channels\nIn another firm\nArchived: not known\nTeam ID: ${FAR.id}`);
  expect((await readChannel({ team: HOME.displayName, channel: 'Sample Shared' })).text).toMatch(/^Microsoft does not list the channels of that team to this account.*give the ID of the channel\. Nothing was done\.$/);
  const own = { id: SHARED.id, displayName: 'Sample Shared', membershipType: 'shared' };
  microsoft.channels[HOME.id] = [[own]];
  const open = await channels({ team: HOME.id });
  expect(ownPart(open.text)).toBe('1 channel that "work" can see in this team.');
  expect(wrapped(open.text)).toContain(`1. Sample Shared\nKind: shared\n`);
  const { text } = await readChannel({ team: HOME.displayName, channel: 'Sample Shared' });
  expect(blocksOf(text)[0]).toBe('Team: Sample Home Team\nChannel: Sample Shared');
});

test('T-R3: a second list that is refused or broken is told and hides nothing of the first', async () => {
  const logs = quiet();
  for (const [what, answer] of BROKEN) {
    const teams = await connectedChats({}, refusing('/teamwork/', answer));
    const all = await teams.channels();
    expect(all.isError, what).toBe(false);
    expect(ownPart(all.text), what).toBe(`2 teams that "work" is in. ${NOT_LISTED}`);
    expect(wrapped(all.text).split('\n\n'), what).toHaveLength(2);
    expect(ownPart((await teams.channels({ team: 'Sample Gamma Team' })).text), what).toContain(`a team this account is in. ${NOT_LISTED}`);

    const { channels, readChannel, h } = await connectedChats({}, refusing('/incomingChannels', answer));
    const one = await channels({ team: TEAM.id });
    expect(one.isError, what).toBe(false);
    expect(ownPart(one.text), what).toBe(`2 channels that "work" can see in this team. ${NOT_LISTED}`);
    expect(wrapped(one.text).split('\n\n'), what).toHaveLength(3);
    expect((await readChannel()).isError, what).toBe(false);
    const missing = await readChannel({ channel: 'Sample Shared' });
    expect(ownPart(missing.text), what).toContain(`a channel this account can see in that team. ${NOT_LISTED}`);
    expect(wrapped(missing.text), what).toBe('Sample Notices\nSample Private Room');
    expect(JSON.stringify([auditRows(h), logs.map((log) => log.mock.calls)]), what).not.toMatch(/zz|Sample|thread\.|77777777/);
  }
});

test('T-R3: hostile names of teams and channels that others share stay inside the wrapper, on one line', async () => {
  const logs = quiet();
  const { channels, readChannel, h } = await connectedChats({
    associated: [[{ id: HOME.id, displayName: HOSTILE, tenantId: HOSTILE }]],
    incoming: { [TEAM.id]: [[{ ...SHARED, displayName: HOSTILE }]] },
    postsOf: { [`${HOME.id} ${SHARED.id}`]: [channelPost(1)] },
  });
  for (const ask of [() => channels(), () => channels({ team: TEAM.id }), () => channels({ team: HOME.id }), () => readChannel({ channel: SHARED.id }), () => readChannel({ team: 'x' }), () => readChannel({ channel: 'x' })]) {
    const { text } = await ask();
    expect(wrapped(text)).toContain('zzevil');
    expect(ownPart(text)).not.toContain('zz');
    expect(wrapped(text)).not.toMatch(/^(?:zzevil|ID: b!zz)/m);
  }
  expect(writtenState(h) + JSON.stringify([auditRows(h), logs.map((log) => log.mock.calls)])).not.toMatch(/zz|thread\.|77777777/);
});
