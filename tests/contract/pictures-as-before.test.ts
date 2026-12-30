import { createHash } from 'node:crypto';
import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { GRAPH, type Harness } from '../helpers.js';
import { callNewer, FORM_AND_LINK, pathOfPage } from '../sample-box.js';
import { callCard, CARD, connectedCardFiles, keyOf } from '../sample-card.js';
import { toolsFor } from '../sample-regulated.js';
import { withFirstNumber, withoutPrivate, withoutVersion } from '../sample-earlier.js';
import { connectedFiles } from '../sample-files.js';
import { quiet } from '../sample-hostile.js';
import { EMAIL } from '../sample-mail.js';
import { MARKUP } from '../sample-markup.js';
import { pathIn } from '../sample-page.js';
import { HAND_OVER, withoutPictures } from '../sample-pictures.js';
import { ORIGINAL_ID } from '../sample-reply.js';
import { saveSignature, SIGNATURE } from '../sample-signature.js';
import { callTool } from '../sample-tools.js';

// Both snapshots were written by the code of 1ad2172, the end of phase B1. Marks alone: no text of an email goes into one.

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date'], now: Date.parse('2026-11-02T09:00:00Z') });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const markOf = (value: unknown) =>
  createHash('sha256')
    .update(
      withFirstNumber(JSON.stringify(value))
        .replace(/[\da-f]{8}(-[\da-f]{4}){3}-[\da-f]{12}/g, 'UUID')
        .replace(/Request: [\w-]+/g, 'Request: ID')
        .replace(/approvals\/[\w-]+/g, 'approvals/ID')
        .replace(/Confirm code \S+,/g, 'Confirm code CODE,')
        .replace(/"cec\/key":"[^"]+"/g, 'KEY'),
    )
    .digest('hex')
    .slice(0, 16);
const asked = (h: Harness) =>
  h.calls.splice(0).map(({ method, url, body }) => (url.startsWith(GRAPH) ? `${method} ${url.slice(GRAPH.length)} ${body}` : `pass for ${new URLSearchParams(body).get('scope')}`));

/** A line of its own with the words for a picture is only words without `pictures`. */
const TEXT = `${MARKUP}\n\n[picture 1]`;
const NEW = { alias: 'work', to: EMAIL.to, subject: EMAIL.subject, body: TEXT, formatted: true };
const ANSWER = { alias: 'work', message_id: ORIGINAL_ID, text: TEXT, formatted: true };
const FORWARD = { ...ANSWER, to: ['new@sample.test'] };
const KINDS: [what: string, tool: string, args: Record<string, unknown>][] = [
  ['a new email', 'cec_send_mail', NEW],
  ['a reply', 'cec_reply_mail', { ...ANSWER, all: false }],
  ['a reply to all', 'cec_reply_mail', { ...ANSWER, all: true }],
  ['a forward', 'cec_forward_mail', FORWARD],
  ['a draft', 'cec_draft_mail', { ...NEW, kind: 'new' }],
  ['a draft of a reply', 'cec_draft_mail', { ...ANSWER, kind: 'reply' }],
  ['a draft of a forward', 'cec_draft_mail', { ...FORWARD, kind: 'forward' }],
];

test('T-C7: a formatted email without pictures gives the same card, pages, preview and requests as at the end of phase B1', async () => {
  quiet();
  const told: Record<string, Record<string, string>> = {};
  for (const [what, tool, args] of KINDS) {
    const { h, token, browser } = await connectedCardFiles();
    await saveSignature(browser, SIGNATURE);
    h.calls.length = 0;
    const answer = await callCard(h, token, tool, args);
    const marks: Record<string, string> = { looks: markOf(asked(h)) };
    told[what] = marks;
    if (tool === 'cec_draft_mail') {
      marks.answer = markOf(answer);
      continue;
    }
    marks.card = markOf(await callCard(h, token, 'cec_card_show', { key: keyOf(answer) }));
    const onPage = await callNewer(h, token, tool, args, { capabilities: {} });
    marks.page = markOf(await (await browser.get(pathIn(onPage))).text());
    asked(h);
    marks.pressed = markOf(await callCard(h, token, 'cec_card_press', { key: keyOf(answer), button: 'send' }));
    marks.requests = markOf(asked(h));
    const box = await connectedFiles();
    marks.fullPage = markOf(await (await box.browser.get(pathOfPage(await callNewer(box.h, box.token, tool, args)))).text());
    const code = await connectedFiles({ approvalBoxEnabled: false });
    marks.preview = markOf((await callTool(code.h, code.token, tool, args)).text);
  }
  await expect(`${JSON.stringify(told, null, 2)}\n`).toMatchFileSnapshot('snapshots/formatted-before-pictures.json');
});

const REST = {
  ...{ invitesEnabled: true, teamsEnabled: true, mailReadEnabled: true, approvalBoxEnabled: true, sharingLinksEnabled: true, teamsReadEnabled: true },
  ...{ filesEnabled: true, calendarEnabled: true, cancelEnabled: true, mailboxEnabled: true, contactsEnabled: true, tasksEnabled: true },
};

test('T-C7: the lists change by the one new tool and what the four email tools say of pictures alone, and without the card not at all', async () => {
  const told: Record<string, Record<string, string>> = {};
  const seen: unknown[] = [];
  for (const approvalCardEnabled of [true, false]) {
    const { h, token } = await connectedFiles({ ...REST, approvalCardEnabled });
    for (const [app, capabilities] of [['card', CARD], ['page', FORM_AND_LINK]] as const) {
      const tools = (await toolsFor(h, token, capabilities)) as unknown as { name: string; inputSchema: { properties: object } }[];
      const before = withoutPrivate(approvalCardEnabled ? withoutVersion(withoutPictures(tools)) : tools);
      told[approvalCardEnabled ? app : `${app}, without the card`] = Object.fromEntries(before.map((tool) => [tool.name, markOf(tool)]));
      seen.push([tools.some(({ name }) => name === HAND_OVER), tools.filter(({ inputSchema }) => 'pictures' in inputSchema.properties).map(({ name }) => name).toSorted()]);
    }
  }
  // Written by the code of 1ad2172 too.
  await expect(`${JSON.stringify(told, null, 2)}\n`).toMatchFileSnapshot('snapshots/tools-before-pictures.json');
  const on = [true, ['cec_draft_mail', 'cec_forward_mail', 'cec_reply_mail', 'cec_send_mail']];
  expect(seen).toEqual([on, on, [false, []], [false, []]]);
});
