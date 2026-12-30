import { createHash } from 'node:crypto';
import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { GRAPH, type Harness } from '../helpers.js';
import { callNewer, FORM_AND_LINK, LONG_BODY, pathOfPage } from '../sample-box.js';
import { callCard, CARD, connectedCardFiles, keyOf, textOf } from '../sample-card.js';
import { toolsFor } from '../sample-regulated.js';
import { withFirstNumber, withoutPrivate, withoutVersion } from '../sample-earlier.js';
import { connectedFiles, pageOfFile, webUrlOf } from '../sample-files.js';
import { quiet } from '../sample-hostile.js';
import { EMAIL } from '../sample-mail.js';
import { MARKUP, markupHtml, OPENS } from '../sample-markup.js';
import { pathIn } from '../sample-page.js';
import { withoutPictures } from '../sample-pictures.js';
import { ORIGINAL_ID } from '../sample-reply.js';
import { saveSignature, SIGNATURE } from '../sample-signature.js';
import { callTool, codeIn } from '../sample-tools.js';
import { LIBRARY, LINKED, withLinked } from '../sample-ways.js';

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date'], now: Date.parse('2026-11-02T09:00:00Z') });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const NEW = { alias: 'work', to: EMAIL.to, subject: EMAIL.subject, body: MARKUP };
const ANSWER = { alias: 'work', message_id: ORIGINAL_ID, text: MARKUP };
const FORWARD = { ...ANSWER, to: ['new@sample.test'] };
/** The three sending tools, a reply in both its kinds. */
const SENDS = [
  { what: 'a new email', tool: 'cec_send_mail', args: NEW },
  { what: 'a reply', tool: 'cec_reply_mail', args: { ...ANSWER, all: false } },
  { what: 'a reply to all', tool: 'cec_reply_mail', args: { ...ANSWER, all: true } },
  { what: 'a forward', tool: 'cec_forward_mail', args: FORWARD },
];
const DRAFTS = [
  { what: 'a draft of a new email', tool: 'cec_draft_mail', args: { ...NEW, kind: 'new' } },
  { what: 'a draft of a reply', tool: 'cec_draft_mail', args: { ...ANSWER, kind: 'reply' } },
  { what: 'a draft of a reply to all', tool: 'cec_draft_mail', args: { ...ANSWER, kind: 'reply_all' } },
  { what: 'a draft of a forward', tool: 'cec_draft_mail', args: { ...FORWARD, kind: 'forward' } },
];

const SIGNED = '<br><div>Sample Owner<br><strong>Sample Firm</strong> &amp; more<br>See <a href="https://site.sample.test/?a=1&amp;b=2">our site</a></div>';
const PAGE = pageOfFile('linked.xlsx');
const LINK_BELOW = `<div><br>A file to open online, for people who have access:<br>linked.xlsx (22 bytes): <a href="${PAGE}">${PAGE}</a></div>`;

test.each([...SENDS, ...DRAFTS])('T-B1: $what with every kind of markup leaves the connector in exactly this form', async ({ tool, args }) => {
  quiet();
  for (const isSigned of [false, true]) {
    for (const hasFile of [false, true]) {
      const mail = await withLinked(LIBRARY);
      if (isSigned) await saveSignature(mail.browser, SIGNATURE);
      const more = { formatted: true, signature: isSigned ? 'Default' : undefined, attachments: hasFile ? [{ ...LINKED, as: 'link' }] : undefined };
      const answer = await callCard(mail.h, mail.token, tool, { ...args, ...more });
      expect(answer.isError, textOf(answer)).toBeUndefined();
      if (tool !== 'cec_draft_mail') expect((await mail.press(keyOf(answer), 'send')).structuredContent?.card).toMatchObject({ title: 'Sent' });
      expect(mail.box.sent).toBe(tool !== 'cec_draft_mail');
      const ours = `${OPENS}${markupHtml()}${hasFile ? LINK_BELOW : ''}</div>${isSigned ? SIGNED : ''}</div>`;
      const { contentType, content } = mail.box.draft?.body ?? {};
      expect(contentType).toBe('HTML');
      if ('subject' in args) expect(content).toBe(ours);
      else expect(content).toContain(`<body dir="ltr">${ours}<hr>`);
    }
  }
});

test('T-B1: the line of a file that goes as a sharing link stands below the formatted text', async () => {
  const mail = await connectedCardFiles();
  const key = keyOf(await mail.prepare({ body: '**x**', formatted: true, attachments: [{ work_area: 'large.zip' }], share_large_files: true }));
  expect((await mail.press(key, 'send')).structuredContent?.card).toMatchObject({ title: 'Sent' });
  const url = webUrlOf('id-of-large.zip');
  expect(mail.box.draft?.body).toEqual({
    contentType: 'HTML',
    content: `${OPENS}<p style="margin:0"><strong>x</strong></p><div><br>A file to view online, for the people this email was sent to:<br>large.zip (60.0 MB): <a href="${url}">${url}</a></div></div></div>`,
  });
});

/** A short mark of a value, without what is random in it. */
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

/** All that this call shows and sends, on a copy with the card, one with the box and one with the code, each as a mark. */
async function marksOf(tool: string, args: Record<string, unknown>, isSigned: boolean) {
  const marks: Record<string, string> = {};
  const connect = async (options: object) => {
    const mail = await connectedFiles({ sharingLinksEnabled: true, ...options });
    if (isSigned) await saveSignature(mail.browser, SIGNATURE);
    mail.h.calls.length = 0;
    return mail;
  };
  const { h, token, browser } = await connect({ approvalCardEnabled: true });
  if (tool === 'cec_draft_mail') {
    const saved = await callCard(h, token, tool, args);
    expect(saved.isError, textOf(saved)).toBeUndefined();
    return { answer: markOf(saved), requests: markOf(asked(h)) };
  }
  const key = keyOf(await callCard(h, token, tool, args));
  marks.card = markOf(await callCard(h, token, 'cec_card_show', { key }));
  const onPage = await callNewer(h, token, tool, args, { capabilities: {} });
  marks.page = markOf(await (await browser.get(pathIn(onPage))).text());
  asked(h);
  marks.pressed = markOf(await callCard(h, token, 'cec_card_press', { key, button: 'send' }));
  marks.requests = markOf(asked(h));

  const box = await connect({});
  const inBox = await callNewer(box.h, box.token, tool, args);
  expect(inBox.request?.mode).toBe('form');
  marks.box = markOf(inBox.request);
  const name = 'body' in args ? 'body' : 'text';
  const long = await callNewer(box.h, box.token, tool, { ...args, [name]: `${MARKUP}\n${LONG_BODY}` });
  marks.fullPage = markOf(await (await box.browser.get(pathOfPage(long))).text());

  const code = await connect({ approvalBoxEnabled: false });
  const preview = (await callTool(code.h, code.token, tool, args)).text;
  marks.preview = markOf(preview);
  asked(code.h);
  await callTool(code.h, code.token, tool, { ...args, confirm_code: codeIn(preview) });
  marks.byCode = markOf(asked(code.h));
  return marks;
}

test('T-B2: a text full of marks without formatted, or with false, is the same to the byte as at 0bdfe3a, wherever it is shown or sent', async () => {
  quiet();
  const told: Record<string, unknown> = {};
  const withFalse: Record<string, unknown> = {};
  for (const { what, tool, args } of [...SENDS, ...DRAFTS]) {
    for (const isSigned of [false, true]) {
      const name = `${what}${isSigned ? ', signed' : ''}`;
      told[name] = await marksOf(tool, args, isSigned);
      withFalse[name] = await marksOf(tool, { ...args, formatted: false }, isSigned).catch(() => 'refused');
    }
  }
  // Written by the code of 0bdfe3a. Marks alone, because no text of an email goes into a snapshot.
  await expect(`${JSON.stringify(told, null, 2)}\n`).toMatchFileSnapshot('snapshots/unformatted-emails.json');
  expect(withFalse).toEqual(told);
});

const EVERY_TOOL = {
  ...{ invitesEnabled: true, teamsEnabled: true, mailReadEnabled: true, approvalBoxEnabled: true, approvalCardEnabled: true, sharingLinksEnabled: true },
  ...{ teamsReadEnabled: true, filesEnabled: true, calendarEnabled: true, cancelEnabled: true, mailboxEnabled: true, contactsEnabled: true, tasksEnabled: true },
};
const FOUR = ['cec_draft_mail', 'cec_forward_mail', 'cec_reply_mail', 'cec_send_mail'];
interface Listed {
  name: string;
  inputSchema: { properties: Record<string, { description?: string }> };
}

test('T-B2: only the four email tools take formatted, and nothing else in the words of any tool is new', async () => {
  const { h, token } = await connectedFiles(EVERY_TOOL);
  const told: Record<string, Record<string, string>> = {};
  const taking: string[][] = [];
  for (const [app, capabilities] of [['card', CARD], ['page', FORM_AND_LINK]] as const) {
    const tools = withoutPrivate(withoutVersion(withoutPictures((await toolsFor(h, token, capabilities)) as unknown as Listed[])));
    taking.push(tools.filter(({ inputSchema }) => 'formatted' in inputSchema.properties).map(({ name }) => name).toSorted());
    told[app] = Object.fromEntries(
      tools.map((tool) => {
        const before = structuredClone(tool);
        delete before.inputSchema.properties.formatted;
        for (const each of FOUR.includes(tool.name) ? Object.values(before.inputSchema.properties) : []) {
          if (each.description !== undefined) each.description = each.description.replace(', or simple markup with formatted true', '');
        }
        return [tool.name, markOf(before)];
      }),
    );
  }
  // Written by the code of 0bdfe3a too.
  await expect(`${JSON.stringify(told, null, 2)}\n`).toMatchFileSnapshot('snapshots/tools-before-formatted.json');
  expect(taking).toEqual([FOUR, FOUR]);
});
