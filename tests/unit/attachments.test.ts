import { afterEach, expect, test, vi } from 'vitest';
import { LONG_BODY, pathOfPage } from '../sample-box.js';
import { connectedFiles, driveFile, LINK, manyBytes, MB } from '../sample-files.js';
import { connectedMail } from '../sample-mail.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { file, original, ORIGINAL_ID, people, REPLY_ID } from '../sample-reply.js';
import { png, saveSignature, SIGNATURE } from '../sample-signature.js';
import { auditRows, codeIn } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

type Files = Awaited<ReturnType<typeof connectedFiles>>;
const quiet = () => vi.spyOn(console, 'error').mockImplementation(() => undefined);

const NOTES = { name: 'sample notes.md', text: '# sample\nwritten – by Claude' };
const FOUR = [{ work_area: 'offer.pdf' }, { link: LINK }, { message_id: ORIGINAL_ID, name: 'earlier.pdf' }, NOTES];
const withEarlier = () => original({ attachments: [file('earlier.pdf', 3000)] });
const sizeOnly = (name: string, size: number) => ({ ...driveFile(name), size });

test('H4-2: files from the four places are on the page and then in the email, each as it is', async () => {
  const mail = await connectedFiles({ message: withEarlier() });
  const three = '"offer.pdf" (20 bytes, from the work area), "linked.xlsx" (22 bytes, from a link), "earlier.pdf" (3 KB, from an email in this mailbox)';
  expect((await mail.sendFiles(FOUR.slice(0, 3))).request?.message).toContain(`Files (3): ${three}. Signature: none. Text:`);
  let page = '';
  const { sent } = await mail.sendAfterYes(FOUR, async (asked) => {
    page = await (await mail.browser.get(pathOfPage(asked))).text();
  });
  expect(page).toContain(`<strong>Files (4):</strong> ${`${three}, "sample notes.md" (30 bytes, written by Claude)`.replaceAll('"', '&quot;')}</p>`);
  expect(sent.isError).toBe(false);
  expect(mail.box.sent).toBe(true);
  const base64 = (text: string) => Buffer.from(text).toString('base64');
  expect(mail.box.draft?.attachments).toEqual(
    [
      ['offer.pdf', 'application/pdf', 'content of offer.pdf'],
      ['linked.xlsx', 'application/pdf', 'content of linked.xlsx'],
      ['earlier.pdf', 'application/octet-stream', 'content of id-of-earlier.pdf'],
      ['sample notes.md', 'text/markdown', NOTES.text],
    ].map(([name, contentType, content]) => ({
      '@odata.type': '#microsoft.graph.fileAttachment',
      name,
      contentType,
      contentBytes: base64(content ?? ''),
    })),
  );
  // As before: Microsoft's ID of the email alone, and it is there before the send.
  expect(auditRows(mail.h)).toContainEqual(expect.objectContaining({ outcome: 'done', approval: 'page', itemIds: [REPLY_ID] }));
});

test('H4-4: a reply and a forward take files as well, next to those of the message', async () => {
  const message = original({ attachments: [file('earlier.pdf', 3000), file('picture.png', 500, true)] });
  for (const { what, files, attached } of [
    { what: 'reply', files: 'Files (2): "picture.png" (500 bytes, shown in the text), "offer.pdf" (20 bytes, from the work area)', attached: ['picture.png', 'offer.pdf'] },
    {
      what: 'forward',
      files: 'Files (3): "earlier.pdf" (3 KB), "picture.png" (500 bytes, shown in the text), "offer.pdf" (20 bytes, from the work area)',
      attached: ['earlier.pdf', 'picture.png', 'offer.pdf'],
    },
  ] as const) {
    const mail = await connectedFiles({ message });
    const args = { attachments: [{ work_area: 'offer.pdf' }] };
    const asked = await mail[what](args);
    expect(asked.request?.message).toContain(`${files}. Signature: none.`);
    expect((await mail[what](args, { action: 'accept', state: asked.state })).isError).toBe(false);
    expect(mail.attached()).toEqual(attached);
    expect(mail.box.sent).toBe(true);
  }
});

test('H4-4: a draft whose files read back differently is not sent', async () => {
  quiet();
  for (const what of ['sendFiles', 'reply', 'forward'] as const) {
    for (const tamper of [
      (draft: { attachments: unknown[] }) => draft.attachments.pop(),
      (draft: { attachments: unknown[] }) => draft.attachments.push(file('extra.pdf')),
    ]) {
      const mail = await connectedFiles({ tamper });
      const attachments = [{ work_area: 'offer.pdf' }];
      const ask = (answer?: { action: string; state?: string }) =>
        what === 'sendFiles' ? mail.sendFiles(attachments, answer) : mail[what]({ attachments }, answer);
      const sent = await ask({ action: 'accept', state: (await ask()).state });
      expect(sent.isError, what).toBe(true);
      expect(sent.text).toMatch(/Nothing was sent\..* the files .*Drafts of "work"/s);
      expect(mail.box.sent).toBe(false);
    }
  }
});

test('H4-4: the full page and the preview list the files too, and Send there sends them', async () => {
  const mail = await connectedFiles();
  const attachments = [{ work_area: 'offer.pdf' }, NOTES];
  const asked = await mail.sendFiles(attachments, undefined, { body: LONG_BODY });
  const page = await (await mail.browser.get(pathOfPage(asked))).text();
  expect(page).toContain('&quot;offer.pdf&quot; (20 bytes, from the work area), &quot;sample notes.md&quot; (30 bytes, written by Claude)');
  await mail.browser.post(pathOfPage(asked), { answer: 'send' });
  expect(mail.box.sent).toBe(true);
  expect(mail.attached()).toEqual(['offer.pdf', 'sample notes.md']);

  const older = await connectedFiles({ approvalBoxEnabled: false });
  const preview = await older.send({ attachments });
  expect(wrapped(preview.text)).toContain('\nFiles (2): "offer.pdf" (20 bytes, from the work area), "sample notes.md" (30 bytes, written by Claude)\nBody:');
  expect((await older.send({ attachments, confirm_code: codeIn(preview.text) })).isError).toBe(false);
  expect(older.attached()).toEqual(['offer.pdf', 'sample notes.md']);
});

test('T-H10: a file that the account cannot open, or that is no file, is refused before any box', async () => {
  const special = (type: string) => ({ ...file(`${type}.x`), '@odata.type': `#microsoft.graph.${type}` });
  const message = original({
    attachments: [special('itemAttachment'), special('referenceAttachment'), file('twice.pdf'), file('twice.pdf')],
  });
  const mail = await connectedFiles({ message });
  const { drive } = mail;
  const changes: [string, unknown, () => unknown][] = [
    ['cannot open this link', { link: LINK }, () => (drive.linked = undefined)],
    ['does not lead to a single file', { link: LINK }, () => (drive.linked = { id: 'sample-sub', name: 'Sub folder', size: 1, folder: { childCount: 1 } })],
    ['no message with this ID', { message_id: 'AAsomething-else=', name: 'x.pdf' }, () => undefined],
    ['no file with exactly this name', { message_id: ORIGINAL_ID, name: 'zzother.pdf' }, () => undefined],
    ['several files with this name', { message_id: ORIGINAL_ID, name: 'twice.pdf' }, () => undefined],
    ['not a file', { message_id: ORIGINAL_ID, name: 'itemAttachment.x' }, () => undefined],
    ['not a file', { message_id: ORIGINAL_ID, name: 'referenceAttachment.x' }, () => undefined],
  ];
  for (const [words, attachment, change] of changes) {
    change();
    const refused = await mail.sendFiles([NOTES, attachment]);
    expect(refused, words).toMatchObject({ isError: true, request: undefined });
    expect(refused.text).toContain(words);
    expect(refused.text).toMatch(/^Entry 2 of "attachments".* Nothing was done\.$/s);
    expect(refused.text).not.toMatch(/zz|sample-share/);
  }
  expect(mail.h.calls.every(({ method, url }) => method === 'GET' || url.includes('login.'))).toBe(true);
  // The offer behind a sharing link is never taken up.
  expect(mail.h.calls.some(({ headers }) => /redeem/i.test(headers.get('prefer') ?? ''))).toBe(false);
  expect(mail.box.draft).toBeUndefined();
});

test('T-H10: a file that changed since it was shown is not sent: nothing is made at Microsoft', async () => {
  const message = withEarlier();
  const changes: ((mail: Files) => unknown)[] = [
    ({ drive }) => (drive.items[0] = driveFile('offer.pdf', { cTag: '"c:{x},2"' })),
    ({ drive }) => (drive.items[0] = driveFile('offer.pdf', { id: 'another-id' })),
    ({ drive }) => (drive.items[0] = sizeOnly('offer.pdf', 21)),
    ({ drive }) => (drive.linked = driveFile('linked.xlsx', { cTag: '"c:{x},2"' })),
    ({ drive }) => (drive.linked = driveFile('linked.xlsx', { name: 'renamed.xlsx' })),
    () => (message.attachments = [file('earlier.pdf', 3001)]),
  ];
  for (const change of changes) {
    const mail = await connectedFiles({ message });
    const { sent } = await mail.sendAfterYes(FOUR, () => change(mail));
    expect(sent).toMatchObject({ isError: true, text: expect.stringContaining('no longer exactly what the person was shown') });
    expect(mail.box.draft).toBeUndefined();
    expect(mail.outside()).toEqual([]);
    message.attachments = [file('earlier.pdf', 3000)];
  }
  // Another text under the same name is another call.
  const mail = await connectedFiles({ message });
  const { state } = await mail.sendFiles([NOTES]);
  expect((await mail.sendFiles([{ ...NOTES, text: 'other' }], { action: 'accept', state })).isError).toBe(true);
  expect(mail.box.draft).toBeUndefined();
});

test('T-H10: a file that fails or changes while it is fetched is left out, nothing is sent, and the answer names it', async () => {
  const errors = quiet();
  const attachments = [NOTES, { work_area: 'offer.pdf' }, { work_area: 'notes.docx' }];
  const spoil: ((mail: Files) => Response | undefined)[] = [
    () => new Response('zzmicrosoft words', { status: 403 }),
    // Fewer and more bytes than Microsoft said.
    () => new Response('content of offer.pd'),
    () => new Response('content of offer.pdf and more'),
    // Written over at the very moment, with as many bytes.
    ({ drive }) => void (drive.items[0] = driveFile('offer.pdf', { cTag: '"c:{x},2"' })),
    ({ drive }) => void drive.items.shift(),
  ];
  for (const box of [true, false]) {
    for (const change of spoil) {
      const mail = await connectedFiles();
      mail.drive.atDownload = ({ url }) => (url.includes('offer') ? change(mail) : undefined);
      // With no box possible the email becomes a draft, which must say the same.
      const sent = box ? (await mail.sendAfterYes(attachments)).sent : await mail.sendFiles(attachments, { capabilities: {} });
      expect(sent.isError).toBe(box);
      expect(ownPart(sent.text)).toMatch(/Nothing was sent\..*File 2 of 3 is missing from it/s);
      expect(ownPart(sent.text)).toContain('Drafts of "work"');
      expect(ownPart(sent.text)).not.toContain('offer.pdf');
      expect(wrapped(sent.text)).toBe('Missing: "offer.pdf"');
      expect(mail.attached()).toEqual(['sample notes.md', 'notes.docx']);
      expect(mail.box.sent).toBe(false);
      // Asked for once: nothing is tried again.
      expect(mail.outside().filter(({ url }) => url.includes('offer'))).toHaveLength(1);
      expect(auditRows(mail.h)).toContainEqual(expect.objectContaining({ outcome: box ? 'failed' : 'saved-as-draft', itemIds: [REPLY_ID] }));
    }
  }
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/zzmicrosoft|offer|sample-my/);
});

test('T-H10: a missing file has its place in the list that was shown, and its name on the page too; what else differs is still told', async () => {
  const errors = quiet();
  const message = original({ attachments: [file('earlier.pdf'), file('picture.png', 500, true)] });
  const mail = await connectedFiles({ message, tamper: (draft) => (draft.toRecipients = people('extra@sample.test')) });
  mail.drive.atDownload = () => new Response(null, { status: 403 });
  const args = { attachments: [{ work_area: 'offer.pdf' }] };
  const told = /File 3 of 3 is missing from it.* Besides, the people differ from what was asked\./s;
  const asked = await mail.forward({ ...args, text: LONG_BODY });
  await mail.browser.post(pathOfPage(asked), { answer: 'send' });
  const page = await (await mail.browser.get(pathOfPage(asked))).text();
  expect(page).toMatch(told);
  expect(page).toContain('Missing: &quot;offer.pdf&quot;');
  expect(mail.box.sent).toBe(false);
  const saved = await mail.forward(args, { capabilities: {} });
  expect(ownPart(saved.text)).toMatch(told);
  expect(wrapped(saved.text)).toBe('Missing: "offer.pdf"');
  expect(JSON.stringify(errors.mock.calls)).toContain('reads back differently: the people');
});

test('T-H10: more than 25 MB in all is refused before any box: the files, the logo and what goes along with the message', async () => {
  const limit = 25 * MB;
  const mail = await connectedFiles({ message: original({ attachments: [file('earlier.pdf', 5 * MB), file('picture.png', MB, true)] }) });
  const { drive, sendFiles, forward, reply, browser } = mail;
  const sized = (size: number) => {
    drive.items = [sizeOnly('large.zip', size), driveFile('offer.pdf')];
    return [{ work_area: 'large.zip' }];
  };
  const refusal = { isError: true, request: undefined, text: expect.stringMatching(/At most 25 MB.*Nothing was done\.$/s) };

  expect((await sendFiles(sized(limit))).request).toBeDefined();
  expect(await sendFiles(sized(limit + 1))).toMatchObject(refusal);
  expect(await sendFiles([...sized(limit), { work_area: 'offer.pdf' }])).toMatchObject(refusal);
  expect((await forward({ attachments: sized(limit - 6 * MB) })).request).toBeDefined();
  expect(await forward({ attachments: sized(limit - 6 * MB + 1) })).toMatchObject(refusal);
  // A reply takes only the picture along.
  expect((await reply({ all: false, attachments: sized(limit - MB) })).request).toBeDefined();
  expect(await reply({ all: false, attachments: sized(limit - MB + 1) })).toMatchObject(refusal);
  await saveSignature(browser, { ...SIGNATURE, logo: png(320, 100) });
  expect((await sendFiles(sized(limit - 100))).request).toBeDefined();
  expect(await sendFiles(sized(limit - 99))).toMatchObject(refusal);

  // The message's own files alone can be too much for a forward, and a size that is not known is not let through.
  for (const size of [limit + 1, undefined]) {
    const other = await connectedFiles({ message: original({ attachments: [{ ...file('earlier.pdf'), size }] }) });
    expect(await other.forward()).toMatchObject({ isError: true, request: undefined });
    expect((await other.reply()).request).toBeDefined();
  }
  expect(mail.outside()).toEqual([]);
});

test('H4-3: files under 3 MB are added directly, larger ones in pieces under 4 MB that make up the same file', async () => {
  const mail = await connectedFiles();
  const contents = { 'below.bin': 3 * MB - 1, 'exact.bin': 3 * MB, 'large.bin': 7 * MB + 5 };
  mail.drive.items = Object.entries(contents).map(([name, size]) => driveFile(name, {}, manyBytes(size)));
  const { sent } = await mail.sendAfterYes(Object.keys(contents).map((work_area) => ({ work_area })));
  expect(sent.isError).toBe(false);
  expect(mail.attached()).toEqual(Object.keys(contents));
  expect(mail.drive.uploads.map(({ name }) => name)).toEqual(['exact.bin', 'large.bin']);
  for (const { bytes, size } of mail.drive.uploads) expect(Buffer.compare(bytes, manyBytes(size))).toBe(0);
  const pieces = mail.outside().filter(({ method }) => method === 'PUT');
  expect(pieces.length).toBeGreaterThanOrEqual(4);
  for (const { bytes } of pieces) expect(bytes?.length).toBeLessThan(4 * MB);
}, 20_000);

test('H4-3: an upload that fails half way is not tried again, and nothing is sent', async () => {
  quiet();
  const mail = await connectedFiles();
  mail.drive.items = [driveFile('large.bin', {}, manyBytes(7 * MB))];
  mail.drive.atUpload = () => (mail.drive.uploads[0]?.bytes.length ? new Response(null, { status: 503 }) : undefined);
  const { sent } = await mail.sendAfterYes([{ work_area: 'large.bin' }]);
  expect(sent).toMatchObject({ isError: true, text: expect.stringContaining('File 1 of 1 is missing') });
  expect(mail.outside().filter(({ method }) => method === 'PUT')).toHaveLength(2);
  expect(mail.box.sent).toBe(false);
}, 20_000);

test('H4-2: what an attachment cannot be is refused before Microsoft is asked anything', async () => {
  const { h, sendFiles, reply, forward } = await connectedFiles();
  const refusals: unknown[] = [
    'zzmark',
    { work_area: 'zzmark.pdf' },
    Array(11).fill(NOTES),
    [null],
    ['zzmark.pdf'],
    [{}],
    [{ work_area: 'zzmark.pdf', link: LINK }],
    [{ path: '/zzmark.pdf' }],
    [{ link: 'http://zzmark.sharepoint.com/x' }],
    [{ link: 'zzmark' }],
    [{ link: 'file:///zzmark' }],
    [{ link: 'https://zzmark:x@sample.sharepoint.com/x' }],
    [{ link: `https://zzmark.sharepoint.com/${'x'.repeat(4000)}` }],
    [{ message_id: '../zzmark', name: 'x.pdf' }],
    [{ message_id: ORIGINAL_ID }],
    [{ message_id: ORIGINAL_ID, name: '' }],
    [{ name: 'zzmark.txt' }],
    [{ name: 'zzmark.txt', text: 7 }],
    [{ name: 'zzmark.txt', text: 'x'.repeat(100_001) }],
    ...['zzmark.exe', 'zzmark.html', 'zzmark', '.txt', 'a/zzmark.txt', 'a\\zzmark.txt', 'zzmark.exe\u202Etxt.txt', 'zzmark\n.txt', `${'z'.repeat(252)}.txt`].map((name) => [
      { name, text: 'x' },
    ]),
  ];
  for (const attachments of refusals) {
    for (const ask of [(value: unknown) => sendFiles(value), (value: unknown) => reply({ attachments: value }), (value: unknown) => forward({ attachments: value })]) {
      const refused = await ask(attachments);
      expect(refused, JSON.stringify(attachments).slice(0, 80)).toMatchObject({ isError: true, request: undefined });
      expect(refused.text).toMatch(/"attachments".* Nothing was done\.$/s);
      expect(refused.text).not.toContain('zzmark');
    }
  }
  expect(h.calls).toEqual([]);
  expect((await sendFiles([{ name: 'sample.CSV', text: '😀'.repeat(100_000) }])).request).toBeDefined();
  expect((await sendFiles([])).request?.message).toContain('Files: none.');
});

test('H4-2: a file of a message needs reading mail switched on', async () => {
  const { h, send } = await connectedMail();
  expect((await send({ attachments: [{ message_id: ORIGINAL_ID, name: 'earlier.pdf' }] })).text).toMatch(/reading mail is off.*Nothing was done\.$/s);
  expect(h.calls).toEqual([]);
});
