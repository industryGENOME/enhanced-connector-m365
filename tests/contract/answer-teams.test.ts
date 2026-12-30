import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { writtenState } from '../browser.js';
import { GRAPH, OBJECT_ID, TENANT, type OutboundCall } from '../helpers.js';
import { colleague, connectedAnswers, IN_CHAT, OTHER_FIRM, ANSWER_ID, POST, SELF, UNDER_POST } from '../sample-answer.js';
import { newer } from '../sample-box.js';
import { CARD, keyOf, textOf } from '../sample-card.js';
import { channel, CHANNEL, TEAM } from '../sample-channel.js';
import { connectedTeams, MESSAGE, MESSAGE_ID, TEXT, TEXT_SENT } from '../sample-chat.js';
import { expectText, HOSTILE, quiet, withoutRandom } from '../sample-hostile.js';
import { pathIn, wordsOf } from '../sample-page.js';
import { CHAT, channelPost, inTime, notice, PAIR } from '../sample-teams.js';
import { auditRows, callTool } from '../sample-tools.js';

// Between two requests for the same chat or channel a second passes. No test waits for it by the real clock.
beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.parse('2026-11-02T09:00:00Z') });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const MINUTE = 60_000;
const passFor = (...names: string[]) => [...names.map((name) => `https://graph.microsoft.com/${name}`), 'offline_access'].join(' ');
const BODY = { body: { contentType: 'html', content: TEXT_SENT } };
const INTO_CHAT = { path: `/chats/${CHAT}/messages`, body: BODY };
const REPLY = { path: `/teams/${TEAM.id}/channels/${CHANNEL.id}/messages/${String(POST.id)}/replies`, body: BODY };
const [FIRST, SECOND] = [colleague('Sample First'), colleague('Sample Second')];
const CHANGED = /no longer exactly what the card showed\. Nothing was sent/;

const GUEST = colleague('Sample Guest', { roles: ['guest'], email: 'guest@other.test' });
const FAR = colleague('Sample Far', { tenantId: OTHER_FIRM, email: 'far@Far.test' });
const UNKNOWN = colleague('Sample Unknown', { tenantId: null, email: null });

test('T-Q8: an answer goes to exactly the chat on the card, once, and asks for no more than the one permission', async () => {
  const { h, open, sent, scopes } = await connectedAnswers();
  h.calls.length = 0;
  const card = await open('chat');
  expect(card.text()).toMatch(/^Send this Teams message\?/);
  expect(card.text()).toMatch(/From\s*sample work sign-in name \(work\)/);
  expect(card.text()).toMatch(/To \(2\)\s*Sample First <sample\.first@sample\.test>, Sample Second <sample\.second@sample\.test>/);
  expect(card.text()).toMatch(/Chat\s*a group chat that is there already/);
  expect(card.text()).toMatch(/Topic\s*"sample topic words"/);
  expect(card.text()).toContain(TEXT);
  // Everybody is of the firm, also where the sign-in name has no domain to compare.
  expect(card.text()).not.toMatch(/outside|Sample Self/);
  expect(card.live()).toEqual(['Send', 'Discard']);
  expect(sent()).toEqual([]);
  await card.press('Send');
  expect(card.text()).toMatch(/^Sent, /);
  expect(sent()).toEqual([INTO_CHAT]);
  expect(new Set(scopes())).toEqual(new Set([passFor('Chat.ReadWrite')]));
  expect(h.limit.refused).toBe(0);
  expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'done', approval: 'card', itemIds: [MESSAGE_ID] });
});

test('T-Q8: a one-to-one and a meeting chat say what they are, and a chat without a topic says so', async () => {
  const { microsoft, open } = await connectedAnswers({ members: [[SELF, FIRST]] });
  for (const [chatType, words] of [
    ['oneOnOne', /Chat\s*a one-to-one chat/],
    ['meeting', /Chat\s*a meeting chat/],
  ] as const) {
    microsoft.chat = { id: CHAT, chatType, topic: null };
    const text = (await open('chat')).text();
    expect(text).toMatch(words);
    expect(text).toMatch(/Topic\s*none/);
  }
});

test('T-Q8: outsiders, guests and members whose firm is not known are named in a warning, on the card and on the page', async () => {
  const { microsoft, open, askPage, openPage, pressPage, sent } = await connectedAnswers();
  microsoft.members = [[SELF, FIRST, FAR], [GUEST, UNKNOWN]];
  const warning = '3 people outside your firm will get this: "Sample Far" (far.test), "Sample Guest" (other.test), "Sample Unknown" (firm not known)';
  const card = await open('chat');
  expect(card.text()).toContain(warning);
  expect(card.main.all('p').filter(({ className }) => className === 'warn').map(({ textContent }) => textContent)).toEqual([`${warning}.`]);
  // Those on the second page of the list are there too, and each of the three is marked by name.
  expect(card.text()).toMatch(/To \(4\)/);
  expect(card.main.all('span').filter(({ className }) => className === 'tag')).toHaveLength(3);
  expect(card.text()).not.toMatch(/Sample First <[^>]*>\s*outside/);

  const path = pathIn(await askPage('chat'));
  const page = await openPage(path);
  expect(wordsOf(page)).toContain(warning);
  expect(page).toMatch(/<p class="problem"[^>]*>3 people outside your firm/);
  for (const words of ['Send this message?', 'Topic: "sample topic words"', 'To (4)', '"Sample First <sample.first@sample.test>"', TEXT]) {
    expect(wordsOf(page)).toContain(words);
  }
  expect(sent()).toEqual([]);
  expect(await pressPage(path)).toContain('Microsoft accepted it');
  expect(sent()).toEqual([INTO_CHAT]);

  microsoft.members = [[SELF, FAR]];
  expect((await open('chat')).text()).toContain('1 person outside your firm will get this: "Sample Far" (far.test)');
});

test('T-Q8: whoever is not surely of the firm counts as outside, and nobody’s firm is guessed', async () => {
  const { microsoft, open } = await connectedAnswers();
  for (const [what, fields, said] of [
    ['no firm, with an address', { tenantId: undefined }, 'sample.test, firm not known'],
    ['a firm that is no text', { tenantId: 7 }, 'sample.test, firm not known'],
    ['a guest among other roles', { roles: ['owner', 'Guest'] }, 'sample.test'],
    ['no roles, so a guest would not show', { roles: null }, 'sample.test'],
    ['a guest by the form of the address', { email: 'odd_other.test#EXT#@sample.test' }, 'firm not known'],
    ['another firm, no address', { tenantId: OTHER_FIRM, email: '' }, 'firm not known'],
    ['another firm, no real address', { tenantId: OTHER_FIRM, email: 'x@y" (sample.test), "z' }, 'firm not known'],
  ] as const) {
    microsoft.members = [[SELF, FIRST, colleague('Sample Odd', fields)]];
    expect((await open('chat')).text(), what).toContain(`1 person outside your firm will get this: "Sample Odd" (${said}).`);
  }
  // Written in capitals it is the same firm.
  microsoft.members = [[{ ...SELF, userId: OBJECT_ID.toUpperCase() }, colleague('Sample Odd', { tenantId: TENANT.toUpperCase() })]];
  expect((await open('chat')).text()).not.toContain('outside');
});

test('T-Q8: without a whole list of the people nothing can be sent, and the answer says why', async () => {
  const logs = quiet();
  const refusal = (why: string) => new RegExp(`${why} Nothing was done\\.$`);
  const isMembers = ({ url }: OutboundCall) => url.includes('/members');
  let answer: () => Response = () => Response.json({ value: [] });
  const { prepare, press, microsoft, sent, h } = await connectedAnswers({}, { graph: (call) => (isMembers(call) ? answer() : undefined) });
  const NOT_GIVEN = refusal('Microsoft does not give the people of this chat, so it is not known who would get this\\.');
  const status = (code: number) => () => Response.json({ error: { message: 'sample words from Microsoft' } }, { status: code });
  for (const [what, given, why] of [
    ['403', status(403), NOT_GIVEN],
    ['404', status(404), NOT_GIVEN],
    ['nobody', () => Response.json({ value: [] }), NOT_GIVEN],
    ['the account alone', () => Response.json({ value: [SELF] }), NOT_GIVEN],
    ['another address for the next page', () => Response.json({ value: [SELF, FIRST], '@odata.nextLink': 'https://sample.test/next' }), NOT_GIVEN],
    ['a list without an end', () => Response.json({ value: [SELF, FIRST], '@odata.nextLink': `${GRAPH}/chats/${CHAT}/members?$skiptoken=1` }), NOT_GIVEN],
    ['503', status(503), /Looking at the chat at Microsoft did not finish\. Nothing was done\.$/],
    ['no list', () => Response.json({}), /Looking at the chat at Microsoft did not finish\. Nothing was done\.$/],
    ['an entry that is nobody', () => Response.json({ value: [SELF, null] }), /Looking at the chat at Microsoft did not finish\. Nothing was done\.$/],
  ] as const) {
    answer = given;
    const refused = await prepare('chat');
    expect(refused.isError, what).toBe(true);
    expect(textOf(refused), what).toMatch(why);
    expect(keyOf(refused), what).toBe('no-key');
  }
  // The same at the press.
  answer = () => Response.json({ value: microsoft.members[0] });
  const key = keyOf(await prepare('chat'));
  answer = status(403);
  const pressed = await press(key);
  expect(pressed.isError).toBe(true);
  expect(textOf(pressed)).toContain('it is not known who would get this');
  expect(sent()).toEqual([]);
  // The log says why, and names nobody.
  const log = JSON.stringify(logs.map((each) => each.mock.calls));
  expect(log).toContain('The people of a chat were not given: Microsoft Graph answered 403');
  expect(log + JSON.stringify(auditRows(h))).not.toMatch(/sample0group|Sample First|sample words|sample\.test/);
});

test('T-Q8: anybody who joins, leaves or is another person between card and press stops it, and so does another topic', async () => {
  quiet();
  const { microsoft, prepare, press, askPage, pressPage, sent } = await connectedAnswers();
  const [people, chat] = [microsoft.members, microsoft.chat];
  for (const [what, change] of [
    ['somebody joins', { members: [[SELF, FIRST, SECOND, colleague('Sample Third')]] }],
    ['a guest joins, on another page', { members: [[SELF, FIRST, SECOND], [GUEST]] }],
    ['somebody leaves', { members: [[SELF, FIRST]] }],
    ['another person of the same name and address', { members: [[SELF, FIRST, { ...SECOND, userId: 'sample-other-user' }]] }],
    ['somebody is now of another firm', { members: [[SELF, FIRST, { ...SECOND, tenantId: OTHER_FIRM }]] }],
    ['another topic', { chat: { ...chat, topic: 'other topic' } }],
  ] as const) {
    Object.assign(microsoft, { members: people, chat });
    const key = keyOf(await prepare('chat'));
    const path = pathIn(await askPage('chat'));
    Object.assign(microsoft, change);
    const pressed = await press(key);
    expect(pressed.isError, what).toBe(true);
    expect(textOf(pressed), what).toMatch(CHANGED);
    // Used up: it cannot be sent afterwards either.
    Object.assign(microsoft, { members: people, chat });
    expect((await press(key)).isError, what).toBe(true);
    Object.assign(microsoft, change);
    expect(await pressPage(path), what).toContain('Not sent');
    expect(sent(), what).toEqual([]);
  }
  // The same people in another order are the same people.
  Object.assign(microsoft, { members: people, chat });
  const key = keyOf(await prepare('chat'));
  microsoft.members = [[SECOND], [FIRST, SELF]];
  expect((await press(key)).isError).toBeUndefined();
  expect(sent()).toEqual([INTO_CHAT]);
});

test('T-Q8: an answer goes under exactly the post on the card, once', async () => {
  const { h, open, sent, scopes, askPage, openPage, pressPage } = await connectedAnswers();
  h.calls.length = 0;
  const card = await open('post');
  expect(card.text()).toMatch(/^Post this answer in Teams\?/);
  for (const line of [/Team\s*"Sample Alpha Team"/, /Channel\s*"Sample Notices"/, /Answer to\s*"sample first line"/, /People\s*everyone who can read this channel/]) {
    expect(card.text()).toMatch(line);
  }
  expect(card.text()).not.toContain('sample second line');
  expect(card.live()).toEqual(['Send', 'Discard']);
  expect(sent()).toEqual([]);
  await card.press('Send');
  expect(sent()).toEqual([REPLY]);
  const looking = passFor('Team.ReadBasic.All', 'Channel.ReadBasic.All', 'ChannelMessage.Read.All');
  expect(scopes()).toEqual([looking, looking, passFor('ChannelMessage.Send')]);
  expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'done', approval: 'card', itemIds: [TEAM.id, CHANNEL.id, ANSWER_ID] });

  h.calls.length = 0;
  const path = pathIn(await askPage('post'));
  const page = wordsOf(await openPage(path));
  for (const words of ['Answer to: "sample first line"', 'Team: "Sample Alpha Team"', 'Channel: "Sample Notices"', TEXT]) expect(page).toContain(words);
  await pressPage(path);
  expect(sent()).toEqual([REPLY]);
  expect(h.limit.refused).toBe(0);
});

test('T-Q8: a post that was changed or deleted between card and press stops it', async () => {
  quiet();
  const { microsoft, prepare, press, sent } = await connectedAnswers();
  for (const [changed, why] of [
    [[{ ...POST, body: { contentType: 'text', content: 'other words' } }], CHANGED],
    [[{ ...POST, deletedDateTime: '2026-11-01T10:00:00Z' }], /That post was deleted or blocked\./],
    [[], /no post with this ID in that channel/],
  ] as const) {
    microsoft.posts = [POST];
    const key = keyOf(await prepare('post'));
    microsoft.posts = [...changed];
    const pressed = await press(key);
    expect(pressed.isError).toBe(true);
    expect(textOf(pressed)).toMatch(why);
  }
  expect(sent()).toEqual([]);
});

test('T-Q8: under a reply, a notice, a blocked post or in a shared channel nothing can be posted', async () => {
  quiet();
  const { microsoft, prepare, sent } = await connectedAnswers();
  for (const [post, why] of [
    [{ ...POST, replyToId: '1700000000000' }, /That is not a post but an answer to one, or a notice\./],
    [notice(1), /That is not a post but an answer to one, or a notice\./],
    [{ ...POST, policyViolation: { dlpAction: 'blockAccess' } }, /That post was deleted or blocked\./],
  ] as const) {
    microsoft.posts = [post];
    const refused = await prepare('post');
    expect(refused.isError).toBe(true);
    expect(textOf(refused)).toMatch(why);
  }
  microsoft.posts = [POST];
  // Microsoft's own word for it where an app does not ask for the newer names.
  const { prepare: inShared, microsoft: shared } = await connectedAnswers({}, {
    graph: ({ url }) => (url.endsWith(`/teams/${TEAM.id}/channels`) ? Response.json({ value: [channel(1, 'Sample Notices', 'unknownFutureValue')] }) : undefined),
  });
  shared.posts = [POST];
  expect(textOf(await inShared('post'))).toContain('A shared channel can hold people outside the firm.');
  expect(sent()).toEqual([]);
});

test('T-Q8: the card shows the subject of a post, a long first line shortened, and that there is no text', async () => {
  const { microsoft, open } = await connectedAnswers();
  const html = (content: string, fields = {}) => channelPost(1, [], { body: { contentType: 'html', content }, ...fields });
  microsoft.posts = [html('<p></p><p>  second is first </p>', { subject: 'sample subject' })];
  const text = (await open('post')).text();
  expect(text).toMatch(/Subject of the post\s*"sample subject"/);
  expect(text).toMatch(/Answer to\s*"second is first"/);
  microsoft.posts = [html(`<p>${'w'.repeat(300)}</p>`)];
  expect((await open('post')).text()).toContain(`"${'w'.repeat(200)}", shortened here`);
  microsoft.posts = [html('')];
  expect((await open('post')).text()).toMatch(/Answer to\s*a post without text/);
});

test('T-Q8: a card or a page that is left alone, or is refused, sends and saves nothing', async () => {
  for (const where of ['chat', 'post'] as const) {
    // Each with a sign-in of its own, because one lasts an hour.
    const { h, open, prepare, press, show, askPage, openPage, pressPage, sent } = await connectedAnswers();
    const card = await open(where);
    await card.press('Discard');
    expect(card.text()).toMatch(/^Discarded, /);
    const key = keyOf(await prepare(where));
    const path = pathIn(await askPage(where));
    await vi.advanceTimersByTimeAsync(11 * MINUTE);
    expect(wordsOf(await openPage(path))).toContain('Not sent, and nothing was saved');
    await pressPage(path);
    await vi.advanceTimersByTimeAsync(20 * MINUTE);
    expect((await show(key)).structuredContent?.card).toMatchObject({ title: 'Expired', buttons: [] });
    expect((await press(key)).isError).toBe(true);
    expect(sent()).toEqual([]);
    expect(auditRows(h).filter(({ outcome }) => outcome === 'done').every(({ tool }) => tool === 'cec_card_show')).toBe(true);
  }
});

test('T-Q8: an answer that fails is not tried again, and the card says where to look', async () => {
  quiet();
  const { h, prepare, press } = await connectedAnswers({}, {
    graph: ({ method }) => (method === 'POST' ? new Response(null, { status: 429, headers: { 'retry-after': '1' } }) : undefined),
  });
  for (const [where, words] of [['chat', /may or may not have gone: check Chat in Teams/], ['post', /may or may not have gone: look in the channel in Teams/]] as const) {
    h.calls.length = 0;
    const pressed = await press(keyOf(await prepare(where)));
    expect(textOf(pressed)).toMatch(words);
    expect(pressed.structuredContent?.card).toMatchObject({ title: 'Not finished', buttons: [] });
    expect(h.calls.filter(({ method, url }) => method === 'POST' && url.startsWith(GRAPH))).toHaveLength(1);
  }
});

test('T-Q8: what the tools do not take is refused before any call to Microsoft', async () => {
  const { h, prepare } = await connectedAnswers();
  h.calls.length = 0;
  for (const [where, args, why] of [
    ['chat', { to: ['first.person@sample.test'] }, /^Give either "to" or "chat_id", not both\./],
    ['chat', { chat_id: undefined }, /^Give either "to" or "chat_id"\./],
    ['chat', { chat_id: `${CHAT}/zz` }, /^"chat_id" must be a chat ID exactly as/],
    ['chat', { chat_id: '../me/messages' }, /^"chat_id" must be/],
    ['chat', { chat_id: 7 }, /^"chat_id" must be/],
    ['chat', { text: '' }, /1 to 20,000 characters/],
    ['chat', { topic: 'zz' }, /^This tool takes alias, to, chat_id and text only\./],
    ['post', { post_id: 'zz' }, /^"post_id" must be a post ID exactly as cec_read_channel gives it\./],
    ['post', { post_id: '1/../2' }, /^"post_id" must be/],
    ['post', { post_id: 1 }, /^"post_id" must be/],
    ['post', { zz: 1 }, /^This tool takes alias, team, channel, post_id and text only\./],
  ] as const) {
    const refused = await prepare(where, args);
    expect(refused.isError, JSON.stringify(args)).toBe(true);
    expect(textOf(refused), JSON.stringify(args)).toMatch(why);
    expect(textOf(refused)).toMatch(/Nothing was done\.$/);
    expect(textOf(refused)).not.toContain('zz');
  }
  expect(h.calls).toEqual([]);
});

test('T-Q8: a chat that is not given is refused', async () => {
  const { prepare } = await connectedAnswers();
  const refused = await prepare('chat', { chat_id: PAIR });
  expect(textOf(refused)).toBe('Microsoft gives "work" no chat with this ID. Nothing was done.');
});

test('T-Q8: a new chat still takes colleagues alone, on a copy with the card too', async () => {
  const { prepare } = await connectedAnswers();
  expect(textOf(await prepare('chat', { chat_id: undefined, to: MESSAGE.to }))).toContain('A card is waiting');
  expect(textOf(await prepare('chat', { chat_id: undefined, to: ['far@other.test'] }))).toContain("was not found in the firm's directory");
});

test('T-Q8: only a copy with the card has the two arguments', async () => {
  const listOf = async (h: Awaited<ReturnType<typeof connectedTeams>>['h'], token: string, capabilities: object) => {
    const { result } = (await (await newer(h, 'tools/list', {}, token, capabilities)).json()) as {
      result: { tools: { name: string; description: string; inputSchema: { properties: object; required: string[] } }[] };
    };
    return new Map(result.tools.map((tool) => [tool.name, tool]));
  };
  const withCard = await connectedAnswers();
  for (const capabilities of [CARD, {}]) {
    const tools = await listOf(withCard.h, withCard.token, capabilities);
    const [chat, post] = [tools.get('cec_send_chat_message'), tools.get('cec_post_channel_message')];
    expect(chat?.inputSchema.properties).toHaveProperty('chat_id');
    expect(chat?.inputSchema.required.toSorted()).toEqual(['alias', 'text']);
    expect(chat?.description).toContain('people outside the firm');
    expect(post?.inputSchema.properties).toHaveProperty('post_id');
    expect(post?.inputSchema.required.toSorted()).toEqual(['alias', 'channel', 'team', 'text']);
  }
  for (const approvalBoxEnabled of [false, true]) {
    const without = await connectedTeams({ approvalBoxEnabled });
    const tools = await listOf(without.h, without.token, CARD);
    expect(tools.get('cec_send_chat_message')?.inputSchema.properties).not.toHaveProperty('chat_id');
    expect(tools.get('cec_post_channel_message')?.inputSchema.properties).not.toHaveProperty('post_id');
    without.h.calls.length = 0;
    expect((await without.send({ to: undefined, chat_id: CHAT })).text).toMatch(/^This tool takes alias, to(, | and )text/);
    expect(without.h.calls).toEqual([]);
  }
});

test('T-Q8, T-B8: hostile names, topics, addresses and posts are text on the card and page, and are in no log or audit row', async () => {
  const logs = quiet();
  const { h, microsoft, open, askPage, openPage, sent } = await connectedAnswers();
  microsoft.chat = { ...microsoft.chat, topic: HOSTILE };
  microsoft.members = [[SELF, { ...FAR, displayName: HOSTILE, email: `zz@${HOSTILE}` }]];
  microsoft.posts = [{ ...POST, subject: HOSTILE, body: { contentType: 'text', content: HOSTILE.replaceAll('\n', ' ') } }];
  for (const where of ['chat', 'post'] as const) {
    expectText(await open(where), where);
    const asked = await askPage(where);
    expect(withoutRandom(asked.text)).not.toContain('zz');
    // Also with a link that has it, and still not when a name gets out (T-B8).
    const unlucky = asked.text.replace(/(approvals\/|Request: )[\w-]{4}/g, '$1-zz-');
    expect(unlucky).toContain('approvals/-zz-');
    expect(withoutRandom(unlucky)).not.toContain('zz');
    expect(withoutRandom(`${unlucky} ${HOSTILE}`)).toContain('zz');
    const page = await openPage(pathIn(asked));
    expect(page).toContain('zzevil');
    expect(page).not.toMatch(/<img|<script|\u202E/);
  }
  expect(sent()).toEqual([]);
  const kept = JSON.stringify(logs.map((log) => log.mock.calls)) + JSON.stringify(auditRows(h)) + writtenState(h);
  expect(withoutRandom(kept)).not.toContain('zz');
  for (const secret of ['zzevil', 'zzscript', CHAT, ...IN_CHAT.text.split('\n'),UNDER_POST.post_id, 'Sample Far', 'far.test']) expect(kept).not.toContain(secret);
});

test('T-Q8: a chat of 250 people is read whole, page by page, and every one of them is on the card', async () => {
  const people = Array.from({ length: 250 }, (_, index) => colleague(`Sample Person ${index + 1}`));
  const pages = Array.from({ length: 5 }, (_, page) => people.slice(page * 50, (page + 1) * 50));
  pages[4]?.push(SELF, GUEST);
  const { h, open } = await connectedAnswers({ members: pages });
  const card = await open('chat');
  expect(card.text()).toMatch(/To \(251\)/);
  for (const { displayName } of people) expect(card.text()).toContain(`${String(displayName)} <`);
  expect(card.text()).toContain('1 person outside your firm will get this: "Sample Guest" (other.test)');
  expect(h.limit.refused).toBe(0);
});

const IS_CHANNEL = /^That is a channel, not a chat\. For a channel there is cec_post_channel_message\. Nothing was done\.$/;
const NOT_A_CHAT = /Microsoft does not say that this is a chat, so nothing can be sent there\./;

test('T-R2: the ID of a channel is refused before any request, for the card, the page and an older app', async () => {
  const { h, token, prepare, askPage } = await connectedAnswers();
  h.calls.length = 0;
  h.vaultCalls.length = 0;
  for (const chat_id of [CHANNEL.id, '19:sample@THREAD.TACV2']) {
    const answers = [
      textOf(await prepare('chat', { chat_id })),
      (await askPage('chat', { chat_id })).text,
      (await inTime(callTool(h, token, 'cec_send_chat_message', { ...IN_CHAT, chat_id }))).text,
    ];
    for (const text of answers) expect(text).toMatch(IS_CHANNEL);
  }
  expect(h.calls).toEqual([]);
  expect(h.vaultCalls).toEqual([]);
});

test('T-R2: into a chat of a kind that is missing or not known nothing can be sent, on the card, on the page and at the press', async () => {
  quiet();
  for (const chatType of [undefined, null, '', 'unknownFutureValue', 'channel', 'Group', 7, ['group']]) {
    const what = JSON.stringify(chatType) ?? 'missing';
    const { h, microsoft, prepare, press, askPage, pressPage, sent } = await connectedAnswers();
    const key = keyOf(await prepare('chat'));
    const path = pathIn(await askPage('chat'));
    microsoft.chat = { ...microsoft.chat, chatType };
    const refused = await prepare('chat');
    expect([refused.isError, keyOf(refused)], what).toEqual([true, 'no-key']);
    expect(textOf(refused), what).toMatch(NOT_A_CHAT);
    expect(textOf(refused), what).toMatch(/Nothing was done\.$/);
    // Other words, because the same ones only get the page that waits already.
    expect((await askPage('chat', { text: 'other words' })).text, what).toMatch(NOT_A_CHAT);
    // Drawn while it was a group, and pressed when it is none any more.
    const pressed = await press(key);
    expect(pressed.isError, what).toBe(true);
    expect(textOf(pressed), what).toMatch(NOT_A_CHAT);
    expect(await pressPage(path), what).toContain('Not sent');
    expect(sent(), what).toEqual([]);
    expect(JSON.stringify(auditRows(h))).not.toContain('thread.');
  }
});

test('T-R2: into a one-to-one, a group and a meeting chat an answer still goes', async () => {
  const { microsoft, prepare, press, sent } = await connectedAnswers();
  for (const chatType of ['oneOnOne', 'group', 'meeting']) {
    microsoft.chat = { ...microsoft.chat, chatType };
    expect((await press(keyOf(await prepare('chat')))).isError, chatType).toBeUndefined();
  }
  expect(sent()).toEqual([INTO_CHAT, INTO_CHAT, INTO_CHAT]);
});
