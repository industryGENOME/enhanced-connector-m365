import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { afterEach, expect, test, vi } from 'vitest';
import { filesOnlyConfig, GRAPH, type Harness } from '../helpers.js';
import { callNewer, FORM_AND_LINK, SENDING } from '../sample-box.js';
import { callCard, CARD, keyOf } from '../sample-card.js';
import { toolsFor } from '../sample-regulated.js';
import { withFirstNumber, withoutPrivate, withoutVersion } from '../sample-earlier.js';
import { quiet } from '../sample-hostile.js';
import { connectedMail } from '../sample-mail.js';
import { withoutPictures } from '../sample-pictures.js';

// Both files were made from what the code of 082747b gave, the end of fix round 2. Changed since: the body of a Teams message, and the words of the four email tools.
afterEach(() => {
  vi.restoreAllMocks();
  vi.useRealTimers();
});

const BASE = { sendEnabled: true, invitesEnabled: true, teamsEnabled: true, mailReadEnabled: true, approvalBoxEnabled: true, sharingLinksEnabled: true, teamsReadEnabled: true };
const ALL = { ...BASE, filesEnabled: true, calendarEnabled: true, cancelEnabled: true, mailboxEnabled: true, contactsEnabled: true, tasksEnabled: true, approvalCardEnabled: true };
const COPIES = { all: ALL, none: { sendEnabled: false }, 'no-files': { ...ALL, filesEnabled: false }, 'no-mail': { ...ALL, mailReadEnabled: false }, box: BASE };
/** Those that needed the card, and get the approval page now. */
const NINE = ['cec_answer_invite', 'cec_cancel_event', 'cec_change_contact', 'cec_change_event', 'cec_end_link', 'cec_file_many_mails', 'cec_out_of_office', 'cec_save_shared_tasks', 'cec_share_files'];

const markOf = (tool: unknown) => createHash('sha256').update(JSON.stringify(tool)).digest('hex').slice(0, 16);
/** Each tool with a short mark of all that is listed of it. */
const marksOf = (tools: readonly { name: string }[]) => Object.fromEntries(tools.map((tool) => [tool.name, markOf(tool)]));

test('T-X14: the standard copy lists the same tools with the same words as at the end of fix round 2, except for the approval page', async () => {
  const before = JSON.parse(readFileSync('tests/contract/snapshots/standard-tools.json', 'utf8')) as Record<string, Record<string, Record<string, string>>>;
  for (const [copy, options] of Object.entries(COPIES)) {
    const { h, token } = await connectedMail({ config: filesOnlyConfig(), ...options });
    for (const [app, capabilities] of [['card', CARD], ['older', undefined], ['box', FORM_AND_LINK]] as const) {
      const tools = withoutPrivate(withoutVersion(withoutPictures(await toolsFor(h, token, capabilities))));
      const then = before[copy]?.[app] ?? {};
      if (app === 'card' || !('approvalCardEnabled' in options)) {
        expect(marksOf(tools), `${copy} ${app}`).toEqual(then);
        continue;
      }
      // An app without the card has the nine as well, and what else differs names the page now.
      const names = tools.map(({ name }) => name);
      expect(names.filter((name) => !NINE.includes(name)), `${copy} ${app}`).toEqual(Object.keys(then));
      for (const tool of tools) if (then[tool.name] !== undefined && then[tool.name] !== markOf(tool)) expect(JSON.stringify(tool), tool.name).toMatch(/\bpage\b/);
    }
  }
});

const mask = (value: unknown) =>
  `${withFirstNumber(JSON.stringify(value, null, 2))
    .replace(/[\da-f]{8}(-[\da-f]{4}){3}-[\da-f]{12}/g, 'UUID')
    .replace(/Request: [\w-]+/g, 'Request: ID')
    .replace(/approvals\/[\w-]+/g, 'approvals/ID')
    .replace(/"cec\/key": "[^"]+"/g, '"cec/key": "KEY"')}\n`;
const asked = (h: Harness) =>
  h.calls.splice(0).map(({ method, url, body }) => (url.startsWith(GRAPH) ? `${method} ${url.slice(GRAPH.length)} ${body}` : `pass for ${new URLSearchParams(body).get('scope')}`));

test('T-X14: the pages, cards, answers and requests of the standard copy are the same as at the end of fix round 2', async () => {
  quiet();
  vi.useFakeTimers({ toFake: ['Date'], now: Date.parse('2026-11-02T09:00:00Z') });
  const told: unknown[] = [];
  for (const { kind, tool, args, connect } of SENDING) {
    const { h, token } = await connect({ ...ALL });
    h.calls.length = 0;
    const page = await callNewer(h, token, tool, args, { capabilities: {} });
    const looks = asked(h);
    const card = await callCard(h, token, tool, args);
    const shown = await callCard(h, token, 'cec_card_show', { key: keyOf(card) });
    asked(h);
    const pressed = await callCard(h, token, 'cec_card_press', { key: keyOf(card), button: 'send' });
    told.push({ kind, page, looks, card, shown, pressed, requests: asked(h) });
  }
  expect(mask(told)).toBe(readFileSync('tests/contract/snapshots/standard-cards.json', 'utf8'));
});
