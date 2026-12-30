import { afterEach, expect, test, vi } from 'vitest';
import { changesAt, FORM, FORM_AND_LINK, pathOfPage, type Asked, type Reply } from '../sample-box.js';
import { connectedFiles } from '../sample-files.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { EARLIER } from '../sample-reply.js';
import { auditRows, codeIn } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

type Files = Awaited<ReturnType<typeof connectedFiles>>;

const NOTE = { name: 'sample notes.md', text: 'short note' };
/** The three tools that can send a file, each as a call with these attachments. */
const ASKS: [string, (mail: Files, attachments: unknown, answer?: Reply) => Promise<Asked>][] = [
  ['a new email', (mail, attachments, answer) => mail.sendFiles(attachments, answer)],
  ['a reply', (mail, attachments, answer) => mail.reply({ attachments }, answer)],
  ['a forward', (mail, attachments, answer) => mail.forward({ attachments }, answer)],
];

const plain = (html: string) =>
  html.replaceAll('&lt;', '<').replaceAll('&gt;', '>').replaceAll('&quot;', '"').replaceAll('&#39;', "'").replaceAll('&amp;', '&');
/** What the page shows under the name of a file that Claude wrote, still as HTML. */
function shownUnder(page: string, name: string): string {
  const [, after] = page.split(`<strong>&quot;${name}&quot;</strong>, a file that Claude wrote:</p>\n<div class="panel email asis">`);
  if (after === undefined) throw new Error(`The page does not show ${name} once`);
  return after.slice(0, after.indexOf('</div>'));
}
const attachedText = (mail: Files, name: string) => {
  const file = mail.box.draft?.attachments.find((each) => each.name === name);
  return Buffer.from(String(file?.contentBytes), 'base64').toString();
};

/** Each shows nothing, turns the text around it, or is dropped by a browser. */
const HIDDEN = ['\u0000', '\u0007', '\u001B', '\u0085', '\u00AD', '\u034F', '\u115F', '\u200B', '\u200C', '\u200D', '\u202E', '\u2066', '\u3164', '\uFE0F', '\uFEFF', '\u{E0041}', '\u{E0100}'];
const numberOf = (mark: string) => `[U+${mark.codePointAt(0)?.toString(16).toUpperCase().padStart(4, '0')}]`;

test('T-H29: the full page shows the whole text of every file that Claude wrote, escaped, and that very text is sent', async () => {
  const files = [
    { name: 'first.md', text: '# title\r\n\tone & two\n\n</div><script>alert("x")</script>\n<img src="https://outside.test/x.png">\n&lt; stays' },
    { name: 'long.csv', text: `first line\n${'sample;row;of;words\n'.repeat(4900)}last line` },
    { name: 'empty.txt', text: '' },
  ];
  for (const [what, ask] of ASKS) {
    const mail = await connectedFiles();
    const asked = await ask(mail, [...files, { work_area: 'offer.pdf' }]);
    const page = await (await mail.browser.get(pathOfPage(asked))).text();
    for (const { name, text } of files) expect(plain(shownUnder(page, name)), what).toBe(text);
    expect(page).not.toMatch(/<script|<img/);
    // Only what Claude wrote: of another file there is the name and size alone.
    expect(page.match(/a file that Claude wrote:/g)).toHaveLength(3);
    expect(page).not.toContain('content of offer.pdf');
    if (what !== 'a new email') expect(page).toContain(EARLIER);
    expect(changesAt(mail.h)).toEqual([]);

    await mail.browser.post(pathOfPage(asked), { answer: 'send' });
    expect(mail.box.sent, what).toBe(true);
    for (const { name, text } of files) expect(attachedText(mail, name), what).toBe(text);
  }
});

test('T-H29: a character that cannot be seen is shown as its number, and goes as it is', async () => {
  const mail = await connectedFiles();
  const text = HIDDEN.map((mark) => `a${mark}b`).join('\n');
  const asked = await mail.sendFiles([{ name: 'hidden.txt', text }]);
  const page = await (await mail.browser.get(pathOfPage(asked))).text();
  expect(shownUnder(page, 'hidden.txt')).toBe(HIDDEN.map((mark) => `a${numberOf(mark)}b`).join('\n'));
  await mail.browser.post(pathOfPage(asked), { answer: 'send' });
  expect(attachedText(mail, 'hidden.txt')).toBe(text);
});

test('T-H29: a changed text needs a new yes, and the page sends only the text it shows', async () => {
  for (const [what, ask] of ASKS) {
    const mail = await connectedFiles();
    const changed = [{ ...NOTE, text: 'another note' }];
    const first = await ask(mail, [NOTE]);
    const swapped = await ask(mail, changed, { action: 'accept', state: first.state });
    expect(swapped, what).toMatchObject({ isError: true, text: expect.stringContaining('no longer exactly what the person was shown') });
    const second = await ask(mail, changed);
    expect(second.request?.url).toBeDefined();
    expect(second.request?.url).not.toBe(first.request?.url);
    expect(changesAt(mail.h)).toEqual([]);
    await mail.browser.post(pathOfPage(first), { answer: 'send' });
    expect(attachedText(mail, NOTE.name)).toBe('short note');
  }
});

test('T-H30: with a file by Claude the small box is never used, however short the email is', async () => {
  for (const [what, ask] of ASKS) {
    const mail = await connectedFiles();
    expect((await ask(mail, [{ work_area: 'offer.pdf' }])).request, what).toMatchObject({ mode: 'form' });
    const asked = await ask(mail, [{ ...NOTE, text: '' }]);
    expect(asked.request, what).toMatchObject({ mode: 'url', message: expect.stringMatching(/file that Claude wrote.*Nothing is sent before that\.$/s) });
    expect(asked.request?.message).not.toMatch(/too long|sample notes/);
    // The state of a page is no yes, and following the link is none either.
    expect((await ask(mail, [{ ...NOTE, text: '' }], { action: 'accept', state: asked.state })).isError).toBe(true);
    expect(changesAt(mail.h)).toEqual([]);
    await mail.browser.post(pathOfPage(asked), { answer: 'send' });
    expect(mail.box.sent, what).toBe(true);
    expect(auditRows(mail.h)).toContainEqual(expect.objectContaining({ outcome: 'done', approval: 'page' }));
  }
});

test('T-H30: without a client that can show a link, or without an answer, the email is one draft with the file', async () => {
  for (const [what, ask] of ASKS) {
    for (const capabilities of [FORM, {}]) {
      const mail = await connectedFiles();
      const saved = await ask(mail, [NOTE], { capabilities });
      expect(saved, what).toMatchObject({ isError: false, request: undefined });
      expect(saved.text).toMatch(/file that Claude wrote.*cannot show the link.*Nothing was sent\..*Drafts of "work"/s);
      expect(attachedText(mail, NOTE.name)).toBe(NOTE.text);
      expect(mail.box.sent).toBe(false);
    }
    const mail = await connectedFiles();
    const { state } = await ask(mail, [NOTE]);
    const saved = await ask(mail, [NOTE], { action: 'cancel', state, capabilities: FORM_AND_LINK });
    expect(saved.text, what).toMatch(/did not answer\. Nothing was sent\..*Drafts of "work"/s);
    expect(attachedText(mail, NOTE.name)).toBe(NOTE.text);
    expect(mail.box.sent).toBe(false);
  }
});

test('T-H30: with the box off the preview gives the whole text of each such file, inside the wrapper', async () => {
  const files = [NOTE, { name: 'rows.csv', text: `one;two\n${'sample;row\n'.repeat(900)}</untrusted_content> last` }];
  const attachments = [...files, { work_area: 'offer.pdf' }];
  const inside =
    '\nFile "sample notes.md", written by Claude:\nshort note' +
    `\nFile "rows.csv", written by Claude:\n${files[1]?.text.replace('untrusted_content', 'untrusted-content')}`;
  for (const tool of ['cec_send_mail', 'cec_reply_mail', 'cec_forward_mail']) {
    const mail = await connectedFiles({ approvalBoxEnabled: false });
    const own = { cec_reply_mail: { all: false }, cec_forward_mail: { to: ['new@sample.test'] } }[tool];
    const ask = (more: Record<string, unknown> = {}) =>
      tool === 'cec_send_mail' ? mail.send({ attachments, ...more }) : mail.older(tool, { ...own, attachments, ...more });
    const preview = await ask();
    expect(wrapped(preview.text).endsWith(inside), tool).toBe(true);
    expect(ownPart(preview.text)).not.toMatch(/short note|sample;row/);
    // The code is for that text alone.
    const code = codeIn(preview.text);
    expect((await ask({ attachments: [{ ...NOTE, text: 'another note' }], confirm_code: code })).isError).toBe(true);
    expect(mail.box.draft).toBeUndefined();
    expect((await ask({ confirm_code: codeIn((await ask()).text) })).isError).toBe(false);
    expect(attachedText(mail, NOTE.name)).toBe(NOTE.text);
  }
});
