import { afterEach, expect, test, vi } from 'vitest';
import { GRAPH, type Harness } from '../helpers.js';
import { callCard, keyOf, textOf } from '../sample-card.js';
import { UPLOAD } from '../sample-files.js';
import { quiet } from '../sample-hostile.js';
import { EMAIL } from '../sample-mail.js';
import { OPENS } from '../sample-markup.js';
import { pathIn } from '../sample-page.js';
import { CHART, connectedPictures, MB, photo } from '../sample-pictures.js';
import { ORIGINAL_ID, REPLY_ID } from '../sample-reply.js';
import { saveSignature, SIGNATURE } from '../sample-signature.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const TEXT = 'before\n[picture 1]\nbetween\n\n[picture 2]\n\nafter **bold**';
const SIGNED = '<br><div>Sample Owner<br><strong>Sample Firm</strong> &amp; more<br>See <a href="https://site.sample.test/?a=1&amp;b=2">our site</a></div>';
const STYLE = 'style="max-width:100%;height:auto"';
const OURS = [
  `${OPENS}<p style="margin:0">before</p>`,
  `<p style="margin:0"><img src="cid:picture-1-UUID" width="320" height="160" alt="Sample chart" ${STYLE}></p>`,
  '<p style="margin:0">between</p>',
  `<p style="margin:11pt 0 0"><img src="cid:picture-2-UUID" width="600" height="300" alt="Picture 2" ${STYLE}></p>`,
  `<p style="margin:11pt 0 0">after <strong>bold</strong></p></div>${SIGNED}</div>`,
].join('');
const ANSWERED = `<html><head><style>/* <body> */</style></head><body dir="ltr">${OURS}<hr><div>From: Sample Sender</div><div>earlier words from the sender<br>and a second line</div></body></html>`;
const LARGE = 3 * MB + 10;

const to = (...addresses: string[]) => addresses.map((address) => ({ emailAddress: { address } }));
const DRAFT = `/me/messages/${REPLY_ID}`;
const CREATE = `POST /me/messages/${encodeURIComponent(ORIGINAL_ID)}`;
const patched = (toRecipients: object[], ccRecipients: object[] = []) => [
  `PATCH ${DRAFT}`,
  { body: { contentType: 'HTML', content: ANSWERED }, toRecipients, ccRecipients, bccRecipients: [] },
];
/** What makes the draft, for each kind. */
const MADE = {
  new: [['POST /me/messages', { subject: EMAIL.subject, body: { contentType: 'HTML', content: OURS }, toRecipients: to(...EMAIL.to) }]],
  reply: [[`${CREATE}/createReply`, {}], patched(to('sender@sample.test'))],
  replyAll: [[`${CREATE}/createReplyAll`, {}], patched(to('sender@sample.test', 'other@sample.test'), to('copied@sample.test'))],
  forward: [[`${CREATE}/createForward`, undefined], patched(to('new@sample.test'))],
};
const FILE = '#microsoft.graph.fileAttachment';
/** What follows for all of them. */
const ADDED = [
  [
    `POST ${DRAFT}/attachments`,
    { '@odata.type': FILE, name: 'picture-1.png', contentType: 'image/png', contentBytes: Buffer.from(CHART).toString('base64'), isInline: true, contentId: 'picture-1-UUID' },
  ],
  [
    `POST ${DRAFT}/attachments/createUploadSession`,
    { AttachmentItem: { attachmentType: 'file', name: 'picture-2.jpg', size: LARGE, contentType: 'image/jpeg', isInline: true, contentId: 'picture-2-UUID' } },
  ],
  ['PUT upload', `bytes 0-${3 * MB - 1}/${LARGE}`],
  ['PUT upload', `bytes ${3 * MB}-${LARGE - 1}/${LARGE}`],
  [
    `POST ${DRAFT}/attachments`,
    { '@odata.type': FILE, name: 'offer.pdf', contentType: 'application/pdf', contentBytes: Buffer.from('content of offer.pdf').toString('base64') },
  ],
];

const UUID = /[\da-f]{8}(-[\da-f]{4}){3}-[\da-f]{12}/g;
/** Every change that was asked of Microsoft, in order. */
const changes = (h: Harness) =>
  h.calls
    .filter(({ method, url }) => method !== 'GET' && (url === UPLOAD || url.startsWith(GRAPH)))
    .map(({ method, url, body, headers }) =>
      url === UPLOAD ? ['PUT upload', headers.get('content-range')] : [`${method} ${url.slice(GRAPH.length)}`, body ? (JSON.parse(body.replace(UUID, 'UUID')) as object) : undefined],
    );

const NEW = { alias: 'work', to: EMAIL.to, subject: EMAIL.subject, body: TEXT };
const ANSWER = { alias: 'work', message_id: ORIGINAL_ID, text: TEXT };
const FORWARD = { ...ANSWER, to: ['new@sample.test'] };

test.each([
  { what: 'a new email', tool: 'cec_send_mail', args: NEW, made: MADE.new },
  { what: 'a reply', tool: 'cec_reply_mail', args: { ...ANSWER, all: false }, made: MADE.reply },
  { what: 'a reply to all', tool: 'cec_reply_mail', args: { ...ANSWER, all: true }, made: MADE.replyAll },
  { what: 'a forward', tool: 'cec_forward_mail', args: FORWARD, made: MADE.forward },
  { what: 'a draft of a new email', tool: 'cec_draft_mail', args: { ...NEW, kind: 'new' }, made: MADE.new },
  { what: 'a draft of a reply', tool: 'cec_draft_mail', args: { ...ANSWER, kind: 'reply' }, made: MADE.reply },
  { what: 'a draft of a reply to all', tool: 'cec_draft_mail', args: { ...ANSWER, kind: 'reply_all' }, made: MADE.replyAll },
  { what: 'a draft of a forward', tool: 'cec_draft_mail', args: { ...FORWARD, kind: 'forward' }, made: MADE.forward },
])('T-C1: a handed-over PNG and JPG stand between the lines of $what, in exactly these requests', async ({ tool, args, made }) => {
  quiet();
  const mail = await connectedPictures();
  await saveSignature(mail.browser, SIGNATURE);
  const pictures = [{ picture: await mail.hand(CHART), description: 'Sample chart' }, { picture: await mail.hand(photo(LARGE)) }];
  mail.h.calls.length = 0;
  const more = { formatted: true, signature: 'Default', attachments: [{ work_area: 'offer.pdf' }], pictures };
  const answer = await callCard(mail.h, mail.token, tool, { ...args, ...more });
  expect(answer.isError, textOf(answer)).toBeUndefined();
  const isDraft = tool === 'cec_draft_mail';
  if (!isDraft) {
    // Too large for the card, so it is on the page.
    expect(keyOf(answer)).toBe('no-key');
    expect(changes(mail.h)).toEqual([]);
    expect(await (await mail.browser.post(pathIn({ text: textOf(answer) }), { answer: 'send' })).text()).toContain('<h1>Sent</h1>');
  }
  expect(changes(mail.h)).toEqual([...made, ...ADDED, ...(isDraft ? [] : [[`POST ${DRAFT}/send`, undefined]])]);
  // Each is there under the very name that the text gives it, and the bytes are those that were handed over.
  const inText = [...(mail.box.draft?.body.content ?? '').matchAll(/src="cid:([^"]+)"/g)].map(([, name]) => name);
  const added = mail.h.calls.filter(({ url }) => url.includes('/attachments')).map(({ body }) => /"contentId":"([^"]+)"/.exec(body)?.[1]);
  expect(added.filter(Boolean)).toEqual(inText);
  expect(new Set(inText).size).toBe(2);
  expect(Buffer.from(mail.drive.uploads[0]?.bytes ?? []).equals(photo(LARGE))).toBe(true);
});
