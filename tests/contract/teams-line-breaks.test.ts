import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { composed } from '../../src/microsoft/mail-body.js';
import { GRAPH } from '../helpers.js';
import { colleague, connectedAnswers, OTHER_FIRM, POST, SELF } from '../sample-answer.js';
import { callNewer, FORM_AND_LINK } from '../sample-box.js';
import { keyOf, textOf } from '../sample-card.js';
import { CHANNEL, connectedChannels, POST as CHANNEL_POST, TEAM } from '../sample-channel.js';
import { CHAT_ID, connectedTeams, MESSAGE } from '../sample-chat.js';
import { quiet } from '../sample-hostile.js';
import { connectedMail, EMAIL } from '../sample-mail.js';
import { pathIn } from '../sample-page.js';
import { CHAT, inTime } from '../sample-teams.js';
import { callTool, codeIn } from '../sample-tools.js';

// Between two requests for the same chat or channel a second passes. No test waits for it by the real clock.
beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.parse('2026-11-02T09:00:00Z') });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const WRITTEN =
  'First paragraph,  two spaces.\r\n\r\nSecond paragraph & more:\r\n1. one\r\n2. two\r\n   - indented\r\n\tafter a tab\r\nSee https://site.sample.test/a?b=1&c=2.';
/** Written out by hand, never worked out with the code under test. */
const SENT =
  'First paragraph, \u00a0two spaces.<br><br>Second paragraph &amp; more:<br>1. one<br>2. two<br>\u00a0\u00a0\u00a0- indented<br>\u00a0\u00a0\u00a0\u00a0after a tab<br>See <a href="https://site.sample.test/a?b=1&amp;c=2">https://site.sample.test/a?b=1&amp;c=2</a>.';
/** The same as the person sees it. */
const SEEN = WRITTEN.replaceAll('\r\n', '\n');

const CHANNEL_MESSAGES = `/teams/${TEAM.id}/channels/${CHANNEL.id}/messages`;
const WAYS = [
  { what: 'a message to people', where: 'chat', args: { chat_id: undefined, to: MESSAGE.to }, path: `/chats/${CHAT_ID}/messages` },
  { what: 'a message into a chat', where: 'chat', args: {}, path: `/chats/${CHAT}/messages` },
  { what: 'a post in a channel', where: 'post', args: { post_id: undefined }, path: CHANNEL_MESSAGES },
  { what: 'an answer under a post', where: 'post', args: {}, path: `${CHANNEL_MESSAGES}/${String(POST.id)}/replies` },
] as const;

test.each(WAYS)('T-L1: $what goes with its lines, indents and link, in exactly this form', async ({ where, args, path }) => {
  const { open, sent } = await connectedAnswers();
  const card = await open(where, { ...args, text: WRITTEN });
  await card.press('Send');
  expect(card.text()).toMatch(/^Sent, /);
  expect(sent().at(-1)).toEqual({ path, body: { body: { contentType: 'html', content: SENT } } });
});

const TOO_LONG = '"text" is too long for Teams once it is prepared for sending. Make it shorter or send it in two parts. Nothing was done.';
/** Each of at most 20,000 characters: one whose HTML has at most 80,000 bytes, and one just over. */
const LIMITS = [
  { what: 'many quotes', fits: '"'.repeat(13_333), over: '"'.repeat(13_334) },
  { what: 'many line breaks', fits: '\n'.repeat(20_000), over: `${'\n'.repeat(19_999)}"` },
  { what: 'many characters of four bytes', fits: `${'😀'.repeat(19_999)}<`, over: `${'😀'.repeat(19_999)}&` },
];
/** The two tools on a copy without the card, where the box or the code is used. */
const TOOLS = [
  ['cec_send_chat_message', connectedTeams, MESSAGE],
  ['cec_post_channel_message', connectedChannels, CHANNEL_POST],
] as const;

test.each(LIMITS)('T-L3: $what: just over the limit nothing is asked, shown or sent, and just below it goes', async ({ fits, over }) => {
  const answers = await connectedAnswers();
  for (const { what, where, args, path } of WAYS) {
    answers.h.calls.length = 0;
    const card = await answers.prepare(where, { ...args, text: over });
    expect(card.isError, what).toBe(true);
    expect(textOf(card), what).toContain(TOO_LONG);
    expect([keyOf(card), card.structuredContent], what).toEqual(['no-key', undefined]);
    const page = await answers.askPage(where, { ...args, text: over });
    expect(page.text, what).toContain(TOO_LONG);
    expect([page.isError, page.request, pathIn(page)], what).toEqual([true, undefined, '/no-link']);
    expect(answers.h.calls, what).toEqual([]);

    await answers.press(keyOf(await answers.prepare(where, { ...args, text: fits })));
    expect(answers.sent().at(-1)?.path, what).toBe(path);
  }

  for (const [tool, connect, args] of TOOLS) {
    const box = await connect({ approvalBoxEnabled: true });
    box.h.calls.length = 0;
    const asked = await callNewer(box.h, box.token, tool, { ...args, text: over }, { capabilities: FORM_AND_LINK });
    expect(asked.text, tool).toContain(TOO_LONG);
    expect([asked.isError, asked.request, asked.state], tool).toEqual([true, undefined, undefined]);
    expect(box.h.calls, tool).toEqual([]);

    const code = await connect();
    code.h.calls.length = 0;
    const preview = await callTool(code.h, code.token, tool, { ...args, text: over });
    expect(preview.isError, tool).toBe(true);
    expect(preview.text, tool).toContain(TOO_LONG);
    expect(preview.text, tool).not.toMatch(/confirm code/i);
    expect(code.h.calls, tool).toEqual([]);
  }
});

/** What only the body that is sent may hold. */
const FORMATTED = /<br|<a |&amp;|&nbsp;|\u00a0/;

test('T-L4: the card, the page, the box and the preview show the text as it was written, never the HTML', async () => {
  const { open, askPage, openPage } = await connectedAnswers();
  for (const { what, where, args } of WAYS) {
    const card = await open(where, { ...args, text: WRITTEN });
    expect(card.text(), what).toContain(SEEN);
    expect(card.text(), what).not.toMatch(FORMATTED);
    expect(card.main.all('a'), what).toEqual([]);
    const page = await openPage(pathIn(await askPage(where, { ...args, text: WRITTEN })));
    // The page is HTML itself, so each & of the text stands in it escaped once and never twice.
    expect(page.replaceAll('\r\n', '\n'), what).toContain(SEEN.replaceAll('&', '&amp;'));
    expect(page, what).not.toMatch(/&lt;br|&lt;a |&amp;amp;|\u00a0/);
  }
  for (const [tool, connect, args] of TOOLS) {
    const box = await connect({ approvalBoxEnabled: true });
    const { request } = await callNewer(box.h, box.token, tool, { ...args, text: WRITTEN });
    expect(request?.message, tool).toContain(`Text: ${WRITTEN.replace(/[\r\n\t]+/g, ' ')}`);
    expect(request?.message, tool).not.toMatch(FORMATTED);
    const code = await connect();
    const preview = await callTool(code.h, code.token, tool, { ...args, text: WRITTEN });
    expect(preview.text, tool).toContain(`Text:\n${WRITTEN}`);
    expect(preview.text, tool).not.toMatch(FORMATTED);
  }
});

test('T-L4: the warning about outsiders and the last look before sending work as before', async () => {
  quiet();
  const { microsoft, open, sent } = await connectedAnswers();
  const far = colleague('Sample Far', { tenantId: OTHER_FIRM, email: 'far@far.test' });
  microsoft.members = [[SELF, far]];
  const card = await open('chat', { text: WRITTEN });
  expect(card.text()).toContain('1 person outside your firm will get this: "Sample Far" (far.test).');
  microsoft.members = [[SELF, far, colleague('Sample New')]];
  await card.press('Send');
  expect(card.text()).toMatch(/no longer exactly what the card showed\. Nothing was sent/);
  expect(sent()).toEqual([]);
});

test('T-L4: an email with the same text is the same as before, to the byte', async () => {
  // As HTML, which is how it goes with a signature.
  expect(composed(WRITTEN, undefined).html).toBe(
    '<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt"><div>First paragraph,  two spaces.<br><br>Second paragraph &amp; more:<br>1. one<br>2. two<br>   - indented<br>\tafter a tab<br>See <a href="https://site.sample.test/a?b=1&amp;c=2">https://site.sample.test/a?b=1&amp;c=2</a>.</div></div>',
  );
  // And as plain text, which is how it goes from this copy.
  const { h, token } = await connectedMail();
  const send = (args: object = {}) => inTime(callTool(h, token, 'cec_send_mail', { ...EMAIL, body: WRITTEN, ...args }));
  expect((await send({ confirm_code: codeIn((await send()).text) })).isError).toBe(false);
  const made = h.calls.filter(({ url, body }) => url.startsWith(GRAPH) && body.includes('contentType'));
  expect(made).toHaveLength(1);
  expect((JSON.parse(made[0]?.body ?? '{}') as { body: unknown }).body).toEqual({ contentType: 'Text', content: WRITTEN });
});
