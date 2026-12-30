import { afterEach, expect, test, vi } from 'vitest';
import type { HarnessOptions } from '../helpers.js';
import { changesAt, SENDING } from '../sample-box.js';
import { callCard, cardOf, cardPage, keyOf, openCard, textOf, type CallTool } from '../sample-card.js';
import { CHANNEL, TEAM } from '../sample-channel.js';
import { CHAT_ID, TEXT } from '../sample-chat.js';
import { BODY } from '../sample-mail.js';
import { aSecondLater } from '../sample-teams.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

/** What each card must show, what one Send makes at Microsoft, and where to look when that is not certain. */
const EXPECTED = {
  invite: {
    title: 'Send this invite?',
    lines: [
      /Attendees \(2\)\s*first\.person@sample\.test.*second\.person@sample\.test/s,
      /Subject\s*sample subject words/,
      /Start\s*Wed, Mar 11, 2037, 3:00\sPM, America\/New_York/,
      /End\s*Wed, Mar 11, 2037, 3:45\sPM, America\/New_York/,
      /Place\s*none/,
      /Online meeting\s*none/,
    ],
    text: BODY,
    other: { body: 'other words' },
    made: ['/me/events'],
    where: /check the calendar/,
  },
  'chat message': {
    title: 'Send this Teams message?',
    lines: [
      /Chat\s*a new group chat/,
      /To \(2\)\s*Sample First <First\.Person@sample\.test>.*Sample Second <second\.person@sample\.test>/s,
    ],
    text: TEXT,
    other: { text: 'other words' },
    made: ['/chats', `/chats/${CHAT_ID}/messages`],
    where: /check Chat in Teams/,
  },
  'channel post': {
    title: 'Post this in Teams?',
    lines: [/Team\s*"Sample Alpha Team"/, /Channel\s*"Sample Notices"/, /People\s*everyone who can read this channel/],
    text: TEXT,
    other: { text: 'other words' },
    made: [`/teams/${TEAM.id}/channels/${CHANNEL.id}/messages`],
    where: /look in the channel in Teams/,
  },
};
type Kind = keyof typeof EXPECTED;
const KINDS = Object.keys(EXPECTED) as Kind[];

async function connectedOn(kind: Kind, options: HarnessOptions = {}) {
  const sending = SENDING.find((each) => each.kind === kind);
  if (!sending) throw new Error(`No sample for ${kind}`);
  const { h, token } = await sending.connect({ approvalBoxEnabled: true, approvalCardEnabled: true, ...options });
  const html = await cardPage(h, token);
  const call: CallTool = (name, args) => callCard(h, token, name, args);
  const prepare = (args: object = {}) => callCard(h, token, sending.tool, { ...sending.args, ...args });
  return { h, ...cardOf(h, token), prepare, open: async (args?: object) => openCard(html, await prepare(args), call) };
}

for (const kind of KINDS) {
  const { title, lines, text, other, made, where } = EXPECTED[kind];

  test(`T-J16: ${kind}: the card shows all of it, and Send does it once`, async () => {
    const { h, prepare, show, press, open } = await connectedOn(kind);
    const card = await open();
    expect(card.text().startsWith(title)).toBe(true);
    expect(card.text()).toMatch(/From\s*sample work sign-in name \(work\)/);
    for (const line of lines) expect(card.text()).toMatch(line);
    expect(card.text()).toContain(text);
    // None of these can be saved as a draft, and none takes files.
    expect(card.live()).toEqual(['Send', 'Discard']);
    expect(card.text()).not.toContain('Files');
    expect(changesAt(h)).toEqual([]);
    await card.press('Send');
    expect(card.text()).toMatch(/^Sent, /);
    expect(card.live()).toEqual([]);
    expect(card.told).toEqual([expect.stringMatching(/^The person pressed Send on the card\. Microsoft /)]);
    expect(changesAt(h)).toEqual(made);

    aSecondLater();
    h.calls.length = 0;
    const key = keyOf(await prepare());
    // It has no draft, and that press does not use the card up.
    expect(await press(key, 'draft')).toMatchObject({ isError: true });
    const presses = await Promise.all([press(key, 'send'), press(key, 'send')]);
    expect(presses.filter(({ isError }) => !isError)).toHaveLength(1);
    expect((await press(key, 'send')).isError).toBe(true);
    expect((await show(key)).structuredContent?.card).toMatchObject({ title: 'Sent', buttons: [] });
    expect(changesAt(h)).toEqual(made);
    expect(auditRows(h).filter(({ approval, outcome }) => approval === 'card' && outcome === 'done')).toHaveLength(2);
  });

  test(`T-J16: ${kind}: Discard, or a card left alone, leaves nothing`, async () => {
    const { h, prepare, open } = await connectedOn(kind);
    const card = await open();
    await card.press('Discard');
    expect(card.text()).toMatch(/^Discarded, /);
    const left = await prepare(other);
    expect(textOf(left)).toContain('A card is waiting');
    expect(changesAt(h)).toEqual([]);
  });

  test(`T-J16: ${kind}: after a send that may have gone there is no button, and the card says where to look`, async () => {
    vi.spyOn(console, 'error').mockImplementation(() => undefined);
    const { prepare, show, press } = await connectedOn(kind, {
      graph: ({ method }) => (method === 'POST' ? new Response(null, { status: 503 }) : undefined),
    });
    const key = keyOf(await prepare());
    const unsure = (detail: RegExp) => ({ title: 'Not finished', buttons: [], detail: expect.stringMatching(detail) });
    expect((await press(key, 'send')).structuredContent?.card).toMatchObject(unsure(where));
    // Opened again it no longer knows what it was, so it names every place.
    expect((await show(key)).structuredContent?.card).toMatchObject(unsure(/Sent Items and Drafts.*calendar.*Teams/));
  });
}

test('T-J16: a chat with one person says that it is one-to-one, and an outside person is marked', async () => {
  const chat = await connectedOn('chat message');
  expect((await chat.open({ to: ['first.person@sample.test'] })).text()).toMatch(/Chat\s*one-to-one/);
  const invite = await connectedOn('invite', { workName: 'owner@sample.test' });
  const text = (await invite.open({ attendees: ['first.person@sample.test', 'far@other.test'] })).text();
  expect(text).toMatch(/far@other\.test\s*outside/);
  expect(text).not.toMatch(/first\.person@sample\.test\s*outside/);
});
