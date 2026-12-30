import { afterEach, expect, test, vi } from 'vitest';
import { callNewer, FORM, FORM_AND_LINK, pathOfPage } from '../sample-box.js';
import { callCard, connectedCardFiles, keyOf, LARGE } from '../sample-card.js';
import { connectedFiles } from '../sample-files.js';
import { signaturesOf } from '../sample-formatted.js';
import { expectText, HOSTILE, quiet } from '../sample-hostile.js';
import { connectedMail, EMAIL } from '../sample-mail.js';
import { BESIDE, MARKUP, markupHtml, OPENS } from '../sample-markup.js';
import { pathIn, wordsOf } from '../sample-page.js';
import { ORIGINAL_ID } from '../sample-reply.js';
import { callTool, codeIn } from '../sample-tools.js';
import { COPY, INSIDE, LIBRARY, LINKED, withLinked } from '../sample-ways.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const NOTE = 'The addresses in brackets are shown to you only. They are not part of the email.';
const FORMATTED = { body: MARKUP, formatted: true };
const KINDS = [
  ['cec_send_mail', { ...EMAIL, ...FORMATTED }],
  ['cec_reply_mail', { alias: 'work', message_id: ORIGINAL_ID, text: MARKUP, formatted: true, all: false }],
  ['cec_reply_mail', { alias: 'work', message_id: ORIGINAL_ID, text: MARKUP, formatted: true, all: true }],
  ['cec_forward_mail', { alias: 'work', message_id: ORIGINAL_ID, text: MARKUP, formatted: true, to: ['new@sample.test'] }],
] as const;

type Drawn = Awaited<ReturnType<Awaited<ReturnType<typeof connectedCardFiles>>['open']>>['main'];
const ofClass = (main: Drawn, name: string) => [...main.all('div'), ...main.all('span')].filter(({ className }) => className === name);
const partOf = (main: Drawn) => {
  const [found] = ofClass(main, 'formatted');
  if (!found) throw new Error('no formatted text');
  return found;
};

/** What the card has drawn, in the form of page code: a link is a `span` of its own there, and leads nowhere. */
function asHtml(node: Drawn | string): string {
  if (typeof node === 'string') return node.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
  const { tag, className, title, attributes, style, children } = node;
  const styles = [...style].map(([name, value]) => `${name}:${value}`).join(';');
  const all = [...attributes].filter(([name]) => name !== 'title').map(([name, value]) => ` ${name}="${value}"`);
  const isLink = className === 'link';
  const open = isLink ? `a href="${title.replaceAll('&', '&amp;')}"` : `${tag}${all.join('')}${styles && ` style="${styles}"`}`;
  return `<${open}>${tag === 'br' ? '' : `${children.map(asHtml).join('')}</${isLink ? 'a' : tag}>`}`;
}

test('T-B4: the card draws the very email that is sent, with the address after the words of a link and a line that says so', async () => {
  quiet();
  for (const [tool, args] of KINDS) {
    const mail = await connectedCardFiles();
    const card = await mail.open(await callCard(mail.h, mail.token, tool, args));
    // It is shortened, because it has more than 20 lines or not: either way all of it is there after Show all.
    await card.press('Show all');
    expect(partOf(card.main).children.map(asHtml).join('')).toBe(markupHtml(BESIDE));
    expect(card.text()).toContain('our site (https://site.sample.test/?a=1&b=2) or https://plain.sample.test/x.');
    expect(card.text()).toContain(NOTE);
    // A link leads nowhere, and nothing was drawn but elements and text.
    expect(card.main.all('a')).toEqual([]);
    expect(card.openedLinks).toEqual([]);
    await card.press('Send');
    expect(card.text()).toMatch(/^Sent, /);
    expect(mail.box.draft?.body.content).toContain(`${OPENS}${markupHtml()}</div></div>`);
    expect(mail.box.draft?.body.content).not.toMatch(/59636e|shown to you only/);
  }
});

test('T-B4: the address stands there also when the words look like another one, and the line only with such a link', async () => {
  const mail = await connectedCardFiles();
  const open = async (body: string) => (await mail.open(await mail.prepare({ body, formatted: true }))).text();
  const misleading = await open('**[https://good.sample.test/](https://evil.sample.test/)**');
  expect(misleading).toContain('https://good.sample.test/ (https://evil.sample.test/)');
  expect(misleading).toContain(NOTE);
  expect(await open('[a@sample.test](mailto:b@sample.test)')).toContain('a@sample.test (mailto:b@sample.test)');
  for (const body of ['**x**', 'https://x.sample.test/a', '[https://x.sample.test/a](https://x.sample.test/a)', '[x](javascript:x)']) {
    const text = await open(body);
    expect(text, body).not.toContain(NOTE);
    expect(text, body).not.toContain('(https://x');
  }
});

test('T-B4: a long text is shortened at a whole part, says how much is hidden, and opens', async () => {
  const mail = await connectedCardFiles();
  const items = Array.from({ length: 25 }, (_, index) => `- item ${index + 1}`).join('\n');
  const card = await mail.open(await mail.prepare({ body: `**first**\n\n${items}\n\nlast **words**\nof it`, formatted: true }));
  // The list is there whole, and only what comes after it is not.
  expect(card.text()).toContain('item 25');
  expect(card.text()).not.toContain('last words');
  expect(card.text()).toContain('This text is shortened here. Not shown: 15 more characters, 2 more lines. All of it is sent.');
  await card.press('Show all');
  expect(card.text()).toContain('last words\nof it');
  expect(card.text()).not.toContain('shortened here');
  expect(card.live()).toContain('Show less');

  const long = await mail.open(await mail.prepare({ body: `${'w'.repeat(1500)}\n\nnot **shown**`, formatted: true }));
  expect(long.text()).toContain('Not shown: 9 more characters, 1 more line. All of it is sent.');
  const short = await mail.open(await mail.prepare({ body: `${'w'.repeat(1499)}\n\nis **shown**`, formatted: true }));
  expect(short.text()).toContain('is shown');
  expect(short.text()).not.toContain('shortened');
  expect((await mail.open(await mail.prepare({ body: '', formatted: true }))).text()).toContain('(empty)');
});

test('T-B4, T-B5: hostile text is text on the card and the page, and a hidden character is shown as its number', async () => {
  const mail = await connectedCardFiles();
  const args = { ...EMAIL, body: `**a\u200bb** ${HOSTILE} [x\u202e](https://x.sample.test/)`, formatted: true };
  const card = await mail.open(await callCard(mail.h, mail.token, 'cec_send_mail', args));
  expectText(card, 'card');
  const page = await (await mail.browser.get(pathIn(await callNewer(mail.h, mail.token, 'cec_send_mail', args, { capabilities: {} })))).text();
  for (const text of [card.text(), wordsOf(page)]) {
    for (const words of ['a[U+200B]b', '[U+202E]gpj.exe', 'x[U+202E] (https://x.sample.test/)']) expect(text).toContain(words);
  }
  expect(page).not.toMatch(/<img|<script|\u202e|\u200b/);
});

test('T-B5: the approval page and the full page show the very email that is sent, with the same addresses and line', async () => {
  quiet();
  const look = `${OPENS}${markupHtml(BESIDE)}</div></div>`;
  for (const [tool, args] of KINDS) {
    const card = await connectedCardFiles();
    const path = pathIn(await callNewer(card.h, card.token, tool, args, { capabilities: {} }));
    const page = await (await card.browser.get(path)).text();
    expect(page).toContain(`<div class="panel email">${look}</div>\n<p>${NOTE}</p>`);
    await card.browser.post(path, { answer: 'send' });
    expect(card.box.sent).toBe(true);
    expect(card.box.draft?.body.content).toContain(`${OPENS}${markupHtml()}</div></div>`);

    const box = await connectedFiles();
    const asked = await callNewer(box.h, box.token, tool, args);
    expect([asked.request?.mode, asked.request?.message]).toEqual(['url', expect.stringMatching(/^This email has formatting, which the approval box cannot show\. Open/)]);
    const full = await (await box.browser.get(pathOfPage(asked))).text();
    expect(full).toContain(`<div class="panel email">${look}</div>\n<p>${NOTE}</p>`);
    await box.browser.post(pathOfPage(asked), { answer: 'send' });
    expect(box.box.draft?.body.content).toContain(`${OPENS}${markupHtml()}</div></div>`);
  }
});

test('T-B5: one short word in bold never goes into the box, and the line about brackets is on no page without such a link', async () => {
  const { h, token, browser } = await connectedFiles();
  const word = { ...EMAIL, body: '**x**', formatted: true };
  const asked = await callNewer(h, token, 'cec_send_mail', word);
  expect(asked.request?.mode).toBe('url');
  const page = await (await browser.get(pathOfPage(asked))).text();
  expect(page).toContain('<strong>x</strong>');
  expect(page).not.toContain(NOTE);
  // An app that can show the box alone gets no box either: the email waits in Drafts, as with any other that needs the page.
  const boxAlone = await callNewer(h, token, 'cec_send_mail', { ...word, subject: 'other' }, { capabilities: FORM });
  expect(boxAlone.request).toBeUndefined();
  expect(boxAlone.text).toContain('this client cannot show the link');
});

test('T-B5: the preview gives the markup as it was written and says that formatting is on, and its code is for that alone', async () => {
  quiet();
  const { h, token } = await connectedMail();
  const call = (args: object) => callTool(h, token, 'cec_send_mail', { ...EMAIL, body: MARKUP, ...args });
  const { text } = await call({ formatted: true });
  expect(text).toContain(`\nFormatting: on\nBody:\n${MARKUP}`);
  const plain = await call({});
  expect(plain.text).not.toContain('Formatting');
  expect((await call({ confirm_code: codeIn(text) })).text).toContain('not for this exact action');
  expect((await call({ formatted: true, confirm_code: codeIn(plain.text) })).text).toContain('not for this exact action');
  expect(h.calls.filter(({ method, url }) => method === 'POST' && url.includes('/me/messages'))).toEqual([]);
  expect((await call({ formatted: true, confirm_code: codeIn((await call({ formatted: true })).text) })).isError).toBe(false);

  const files = await connectedFiles({ approvalBoxEnabled: false });
  const reply = await callTool(files.h, files.token, 'cec_reply_mail', { ...KINDS[1][1] });
  expect(reply.text).toContain(`\nFormatting: on\nText:\n${MARKUP}`);
});

test('T-B5: an approval for the text with formatting does not send it without, nor the other way round', async () => {
  quiet();
  const { h, token, browser, box } = await connectedFiles();
  for (const [first, then] of [[{ formatted: true }, {}], [{}, { formatted: true }], [{ formatted: true }, { formatted: false }]]) {
    const asked = await callNewer(h, token, 'cec_send_mail', { ...EMAIL, body: '**x**', ...first });
    if (asked.request?.url) await browser.get(pathOfPage(asked));
    const answer = await callNewer(h, token, 'cec_send_mail', { ...EMAIL, body: '**x**', ...then }, { action: 'accept', state: asked.state, capabilities: FORM_AND_LINK });
    expect(answer.text).not.toContain('accepted the message');
    expect(box.sent).toBe(false);
  }
  // On the card the arguments are the connector's own, so a press sends what that card showed, whatever was asked for since.
  const mail = await connectedCardFiles();
  const formatted = keyOf(await mail.prepare({ body: '**x**', formatted: true }));
  const plain = keyOf(await mail.prepare({ body: '**x**' }));
  await mail.press(formatted, 'send');
  expect(mail.box.draft?.body.content).toBe(`${OPENS}<p style="margin:0"><strong>x</strong></p></div></div>`);
  await mail.press(plain, 'send');
  expect(mail.box.draft?.body).toEqual({ contentType: 'Text', content: '**x**' });
});

test('T-B5: the card still shows the formatting after another signature, another way for a file and Save as draft', async () => {
  quiet();
  const mail = await withLinked(LIBRARY);
  const signatures = signaturesOf(mail.h);
  await signatures.save('zzoffice words', 'Office');
  const card = await mail.open(await mail.prepare({ to: [INSIDE], ...FORMATTED, attachments: [LINKED] }));
  const isFormatted = (hasLink: boolean) => {
    expect(asHtml(partOf(card.main))).toContain('<strong>Main heading</strong>');
    expect(card.text()).toContain(NOTE);
    expect(card.text().includes('A file to open online')).toBe(hasLink);
  };
  isFormatted(true);
  await card.press('None');
  isFormatted(true);
  await card.press(COPY);
  isFormatted(false);
  await card.press('Save as draft');
  expect(card.text()).toMatch(/^Saved as draft/);
  isFormatted(false);
  expect(mail.box.sent).toBe(false);
  expect(mail.box.draft?.body.content).toContain(markupHtml());
});

test('T-B5: a card that goes on as a draft after a refused sharing link keeps the formatting, without the line of the link', async () => {
  quiet();
  const mail = await connectedCardFiles();
  mail.drive.atCreateLink = () => new Response(null, { status: 403 });
  const card = await mail.open(await mail.prepare({ body: '**x** y', formatted: true, attachments: [LARGE], share_large_files: true }));
  expect(card.text()).toContain('A file to view online');
  await card.press('Send');
  expect(card.deciding()).toEqual(['Save as draft', 'Discard']);
  expect(asHtml(partOf(card.main))).toContain('<strong>x</strong> y');
  expect(card.text()).not.toContain('A file to view online');
  await card.press('Save as draft');
  expect(mail.box.draft?.body.content).toBe(`${OPENS}<p style="margin:0"><strong>x</strong> y</p></div></div>`);
});
