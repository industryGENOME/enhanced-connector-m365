import { readFileSync } from 'node:fs';
import { expect } from 'vitest';
import { CONNECTOR_VERSION } from '../src/config.js';
import { connectClaude, openBrowser, type Browser } from './browser.js';
import type { Harness } from './helpers.js';
import { callAsIs, callCard, CARD_ADDRESS, cardPage, connectedCardFiles, keyOf, LARGE, openCard, textOf, type Answer } from './sample-card.js';
import { connectedCalendar, EVENT } from './sample-event.js';
import { AROUND, CHART, connectedPictures } from './sample-pictures.js';
import { NEEDS_PRESS } from './sample-press.js';
import { auditRows } from './sample-tools.js';

/** The commits whose card was live. Each page is in `fixtures/cards` as it was, made by a command and never by hand. */
export const RELEASED = ['d2eb438', '7b28891', '91c6287', '849ff71', '0bdfe3a', '53e8f5d'];
export const releasedCard = (commit: string) => readFileSync(new URL(`fixtures/cards/${commit}.html`, import.meta.url), 'utf8');

// The words of the ruling in full, and not those of the source.
export const TITLE = 'This card is an earlier version';
const REST =
  "Claude's app drew an earlier version of this card, which may not show everything. Ask Claude to do it again: you then get a page to approve it on.";
export const NOT_SENT = `Nothing was sent and nothing was saved. ${REST}`;
export const NOT_DONE = `Nothing was done. ${REST}`;
export const TOLD_FIRST =
  "Claude's app has an earlier version of the approval card, so the person approves this on the connector's page. Waiting for the person's approval on the connector's page. ";

export interface Prepared {
  h: Harness;
  token: string;
  browser: Browser;
  /** Claude's call, which gives a card or a link to the page. */
  prepare(): Promise<Answer>;
}
interface Kind {
  what: string;
  detail: string;
  ready(): Promise<Prepared>;
}

const MESSAGES = ['email', 'reply', 'forward', 'invite', 'chat', 'channel'];
export const DRAFT_ONLY = 'a draft, where the link of a file was refused';
/** Everything that a card is for. */
export const KINDS: Kind[] = [
  ...NEEDS_PRESS.map(({ what, tool, ready }, index) => ({
    what,
    // The six kinds of messages come first, and after them the changes.
    detail: index < MESSAGES.length ? NOT_SENT : NOT_DONE,
    async ready() {
      const { h, token, browser, call } = await ready();
      return { h, token, browser, prepare: () => callCard(h, token, tool, { alias: 'work', ...call }) };
    },
  })),
  {
    what: 'an invite with a Teams link',
    detail: NOT_DONE,
    async ready() {
      const { h, token, browser } = await connectedCalendar({ approvalBoxEnabled: true, approvalCardEnabled: true, calendarEnabled: true });
      return { h, token, browser, prepare: () => callCard(h, token, 'cec_create_event', { ...EVENT, teams_link: true }) };
    },
  },
  {
    what: 'a formatted email with a picture',
    detail: NOT_SENT,
    async ready() {
      const mail = await connectedPictures();
      const picture = await mail.hand(CHART);
      return { ...mail, prepare: () => mail.send({ body: `**bold**\n${AROUND}`, pictures: [{ picture }] }) };
    },
  },
  {
    what: DRAFT_ONLY,
    detail: NOT_SENT,
    async ready() {
      const mail = await connectedCardFiles();
      mail.drive.atCreateLink = () => Response.json({ error: { code: 'accessDenied' } }, { status: 403 });
      const prepare = async () => mail.press(keyOf(await mail.prepare({ attachments: [LARGE], share_large_files: true })), 'send');
      return { ...mail, prepare };
    },
  },
];

/** A page of the card, drawn with this answer. What it sends reaches the connector as it is. */
export const draw = (html: string, { h, token }: Pick<Prepared, 'h' | 'token'>, prepared: Answer) =>
  openCard(html, prepared, (name, args) => callAsIs(h, token, name, args));

/** The mark as the current page itself gives it. */
export async function currentMark({ h, token }: Pick<Prepared, 'h' | 'token'>): Promise<string> {
  let mark: unknown;
  await openCard(await cardPage(h, token), { content: [], _meta: { 'cec/key': 'none' } }, async (_, args) => {
    mark = args.version;
    return {};
  });
  return String(mark);
}

/** Somebody else who uses the same copy, with a sign-in of their own. */
export async function anotherPerson(h: Harness): Promise<string> {
  h.idToken.oid = '66666666-6666-4666-8666-666666666666';
  const browser = openBrowser(h);
  const token = await connectClaude(h, browser, 'work');
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'off' });
  delete h.idToken.oid;
  return token;
}

/**
 * The same tools as before the card had a mark: with the first address of the card, and its own two tools without the new
 * argument. Anything else that is new stays in, so that a snapshot from before shows it.
 */
export const withoutVersion = <T extends { name: string }>(tools: readonly T[]): T[] =>
  tools.map((tool) => {
    const before = structuredClone(tool) as T & { _meta?: { ui?: { resourceUri?: string } }; inputSchema: { properties: Record<string, unknown> } };
    if (before._meta?.ui?.resourceUri === CARD_ADDRESS) before._meta.ui.resourceUri = 'ui://cec/approval-card.html';
    if (/^cec_card_(?:show|press)$/.test(tool.name)) delete before.inputSchema.properties.version;
    return before;
  });

/** What is new in each calendar tool that takes the private mark, and the words from before. */
const MARKED: Record<string, readonly [string, string]> = {
  cec_save_entry: ['', ''],
  cec_change_event: ['its subject, time, place, people or private mark.', 'its subject, time, place or people.'],
  cec_create_event: ['optional people, rooms and the private mark are there', 'optional people and rooms are there'],
};

const EXTRAS = ['teams_link', 'optional', 'rooms', 'repeats', 'private'];

/** What an invite takes besides, as an app without the card was told of it before the page could show it: not at all. */
function withoutExtrasOnPage<T extends { name: string }>(tool: T): T {
  const before = structuredClone(tool) as T & { description: string; inputSchema: { properties: Record<string, unknown> }; _meta?: object };
  if (tool.name !== 'cec_create_event' || before._meta || !('teams_link' in before.inputSchema.properties)) return tool;
  before.inputSchema.properties = Object.fromEntries(Object.entries(before.inputSchema.properties).filter(([name]) => !EXTRAS.includes(name)));
  before.description = before.description.replace(/A Teams link, repeats, .*$/, 'No repeating events, rooms, attachments, online meeting links or optional attendees.');
  return before;
}

/** The same tools as before an event could be marked as private. Anything else that is new stays in. */
export const withoutPrivate = <T extends { name: string }>(tools: readonly T[]): T[] =>
  tools.map(withoutExtrasOnPage).map((tool) => {
    const [now, then] = MARKED[tool.name] ?? [];
    if (now === undefined || then === undefined) return tool;
    const before = structuredClone(tool) as T & { description: string; inputSchema: { properties: Record<string, unknown> } };
    delete before.inputSchema.properties.private;
    before.description = before.description.replace(now, then);
    return before;
  });

/** An answer as the version before the first release gave it, whose number stands in the snapshots. */
export const withFirstNumber = (json: string) => json.replaceAll(`"version":"${CONNECTOR_VERSION}"`, '"version":"0.1.0"').replaceAll(`"version": "${CONNECTOR_VERSION}"`, '"version": "0.1.0"');

/** The rows of the card's own two tools that were refused. */
export const refusedRows = (h: Harness) => auditRows(h).filter(({ tool, outcome }) => String(tool).startsWith('cec_card_') && outcome === 'refused-code');

/** That this answer has the words for an earlier card and nothing else. */
export function expectEarlier(answer: Answer, detail: string, what: string) {
  expect(answer.structuredContent?.card, what).toEqual({ title: TITLE, detail, buttons: [] });
  expect(Object.keys(answer.structuredContent ?? {}), what).toEqual(['card']);
  expect(textOf(answer), what).toBe(`${TITLE}. ${detail}`);
  expect(answer._meta?.['cec/key'], what).toBeUndefined();
}
