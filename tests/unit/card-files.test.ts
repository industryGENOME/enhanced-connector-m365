import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { changesAt } from '../sample-box.js';
import { connectedCardFiles, keyOf, LARGE, textOf } from '../sample-card.js';
import { driveFile, LINK, pageOfFile, webUrlOf } from '../sample-files.js';
import { addresses, EMAIL } from '../sample-mail.js';
import { EARLIER, file, original, ORIGINAL_ID, peopleIn } from '../sample-reply.js';
import { png, saveSignature, SIGNATURE } from '../sample-signature.js';
import { auditRows } from '../sample-tools.js';

const ENDS = '2027-01-23';
const DECIDING = ['Send', 'Save as draft', 'Discard'];
const SHARE = { attachments: [LARGE, { work_area: 'offer.pdf' }], share_large_files: true };

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date'], now: new Date('2026-12-24T09:30:00Z') });
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

interface Content {
  people: { label: string; list: { name: string; isOutside: boolean }[] }[];
}

test('T-J11: reply, reply all and forward show and reach the same people, with the earlier message kept and folded', async () => {
  for (const [kind, args, shown] of [
    ['prepareReply', { bcc: ['quiet@sample.test'] }, { to: ['sender@sample.test'], cc: [], bcc: ['quiet@sample.test'] }],
    ['prepareReply', { all: true, cc: ['more@own.test'] }, { to: ['sender@sample.test', 'other@sample.test'], cc: ['copied@sample.test', 'more@own.test'], bcc: [] }],
    ['prepareForward', { cc: ['far@other.test'] }, { to: ['new@sample.test'], cc: ['far@other.test'], bcc: [] }],
  ] as const) {
    const mail = await connectedCardFiles();
    const prepared = await mail[kind](args);
    expect(changesAt(mail.h)).toEqual([]);
    const card = await mail.open(prepared);
    expect(card.deciding()).toEqual(DECIDING);
    const { people } = (await mail.show(keyOf(prepared))).structuredContent?.card?.content as Content;
    const listed = Object.fromEntries(people.map(({ label, list }) => [label.toLowerCase(), list.map(({ name }) => name)]));
    expect({ to: [], cc: [], bcc: [], ...listed }).toEqual(shown);
    for (const { list } of people) for (const { name, isOutside } of list) expect(isOutside, name).toBe(!name.endsWith('@own.test'));
    for (const name of Object.values(shown).flat()) expect(card.text()).toContain(name);

    // One line about the earlier message, and its text only when asked for.
    expect(card.text()).toContain('Name of sender@sample.test <sender@sample.test>');
    expect(card.text()).toContain('sample subject 1');
    expect(card.text()).not.toContain(EARLIER);
    await card.press('Show');
    expect(card.text()).toContain(`${EARLIER}\nand a second line`);

    await card.press('Send');
    expect(card.text()).toMatch(/^Sent, /);
    expect(mail.box.sent).toBe(true);
    expect(peopleIn(mail.box.draft)).toEqual(shown);
    expect(mail.box.draft?.body.content).toMatch(new RegExp(`our new words.*${EARLIER}`, 's'));
  }
});

test('T-J11: a reply that failed before it began is "Not sent"', async () => {
  const mail = await connectedCardFiles({
    renewal: ({ body }) => (body.includes('Mail.Send') ? Response.json({ error: 'invalid_grant' }, { status: 400 }) : undefined),
  });
  const key = keyOf(await mail.prepareReply());
  expect((await mail.press(key, 'send')).structuredContent?.card).toMatchObject({ title: 'Not sent', buttons: [] });
  expect((await mail.show(key)).structuredContent?.card).toMatchObject({ title: 'Not sent' });
  expect(changesAt(mail.h)).toEqual([]);
});

test('T-J12: one and five files are listed with name, size and source, and signature pictures are not counted', async () => {
  const mail = await connectedCardFiles({ message: original({ attachments: [file('earlier.pdf', 5000)] }) });
  await saveSignature(mail.browser, { ...SIGNATURE, logo: png() });
  const one = await mail.open(await mail.prepare({ attachments: [{ work_area: 'offer.pdf' }] }));
  expect(one.text()).toContain('Files (1)');
  expect(one.text()).toMatch(/offer\.pdf.*20 bytes.*from Microsoft 365/s);

  mail.drive.items.push(driveFile('second.pdf'));
  const five = [
    { work_area: 'offer.pdf' },
    { work_area: 'second.pdf' },
    { link: LINK },
    { message_id: ORIGINAL_ID, name: 'earlier.pdf' },
    { name: 'note.txt', text: 'words of the note' },
  ];
  const card = await mail.open(await mail.prepare({ attachments: five }));
  expect(card.text()).toContain('Files (5)');
  for (const line of [
    /offer\.pdf.{0,3}20 bytes, from Microsoft 365/,
    /second\.pdf.{0,3}\d+ bytes, from Microsoft 365/,
    /linked\.xlsx.{0,3}\d+ bytes, from Microsoft 365/,
    /earlier\.pdf.{0,3}5 KB, an earlier email/,
    /note\.txt.{0,3}17 bytes, written by Claude/,
  ]) {
    expect(card.text()).toMatch(line);
  }
  expect(card.text()).not.toContain('picture-1.png');
  await card.press('Send');
  expect(card.text()).toMatch(/^Sent, /);
  expect(mail.attached()).toEqual(['picture-1.png', 'offer.pdf', 'second.pdf', 'linked.xlsx', 'earlier.pdf', 'note.txt']);
});

test('T-J12: the files of a forward are in the list, and pictures inside its text are named apart from them', async () => {
  const message = original({ attachments: [file('contract.pdf', 5000), file('their-logo.png', 900, true)] });
  const mail = await connectedCardFiles({ message });
  const forward = await mail.open(await mail.prepareForward({ attachments: [{ work_area: 'offer.pdf' }] }));
  expect(forward.text()).toContain('Files (2)');
  expect(forward.text()).toMatch(/contract\.pdf.{0,3}5 KB, the forwarded email/);
  expect(forward.text()).toContain('"their-logo.png" (900 bytes)');
  const reply = await mail.open(await mail.prepareReply());
  expect(reply.text()).toMatch(/Files\s*none/);
  expect(reply.text()).toContain('"their-logo.png" (900 bytes)');
  expect(reply.text()).not.toContain('contract.pdf');
});

test('AD-76: Open asks the app for the Microsoft address of a file, over https and at the known addresses alone', async () => {
  const mail = await connectedCardFiles();
  const attachments = [{ work_area: 'offer.pdf' }];
  const card = await mail.open(await mail.prepare({ attachments }));
  await card.press('Open');
  expect(card.openedLinks).toEqual([pageOfFile('offer.pdf')]);
  const wrong = ['http://sample.sharepoint.com/a', 'https://sharepoint.com.other.test/a', 'https://x@sample.sharepoint.com/a', 'javascript:alert(1)', 7, undefined];
  for (const webUrl of wrong) {
    mail.drive.items = [driveFile('offer.pdf', { webUrl })];
    expect((await mail.open(await mail.prepare({ attachments }))).live(), String(webUrl)).toEqual(DECIDING);
  }
  const written = await mail.open(await mail.prepare({ attachments: [{ name: 'note.txt', text: 'x' }] }));
  expect(written.live()).not.toContain('Open');
});

test('T-J13: a file by Claude says that it was not viewed until View shows its whole text, which is the text that is sent', async () => {
  const mail = await connectedCardFiles();
  const text = `first line\n${'long words of the file '.repeat(400)}\nhidden\u200bmark\nlast line`;
  const card = await mail.open(await mail.prepare({ attachments: [{ name: 'note.txt', text }] }));
  expect(card.text()).toContain('You have not viewed this file');
  expect(card.text()).not.toContain('last line');
  await card.press('View');
  expect(card.text()).toContain(text.replace('\u200b', '[U+200B]'));
  expect(card.text()).not.toContain('You have not viewed this file');
  // It was viewed, also after it is folded again.
  await card.press('Hide');
  expect(card.text()).not.toContain('last line');
  expect(card.text()).not.toContain('You have not viewed this file');
  await card.press('Send');
  expect(card.text()).toMatch(/^Sent, /);
  const sent = mail.box.draft?.attachments[0] as { contentBytes: string };
  expect(Buffer.from(sent.contentBytes, 'base64').toString()).toBe(text);
});

test('T-J14: a file sent as a link says so, for whom and until when, and the link is made only after Send, never for a draft', async () => {
  const mail = await connectedCardFiles();
  const card = await mail.open(await mail.prepare({ ...SHARE, cc: ['third.person@sample.test'] }));
  expect(card.text()).toMatch(new RegExp(`large\\.zip.*sent as a link: view only, for everyone in To and Cc, until ${ENDS}.*later changes to the file show`, 'is'));
  expect(changesAt(mail.h)).toEqual([]);
  await card.press('Send');
  expect(card.text()).toMatch(/^Sent, /);
  expect(changesAt(mail.h).map((path) => path.replace(/^.*\//, ''))).toEqual(['createLink', 'grant', 'messages', 'attachments', 'send']);
  expect(mail.box.draft?.body.content).toContain(webUrlOf('id-of-large.zip'));

  const other = await connectedCardFiles();
  const draft = await other.open(await other.prepare(SHARE));
  await draft.press('Save as draft');
  expect(draft.text()).toMatch(/^Saved as draft, .*Nothing was sent\..*not complete.*"large\.zip"/s);
  expect(changesAt(other.h).join()).not.toMatch(/createLink|grant|send$/);
  expect(other.attached()).toEqual(['offer.pdf']);
});

test('T-J30: when Microsoft refuses the link nothing is sent, and the card offers Save as draft and Discard but no Send', async () => {
  const refuse = () => Response.json({ error: { code: 'accessDenied' } }, { status: 403 });
  for (const step of ['atCreateLink', 'atGrant'] as const) {
    const mail = await connectedCardFiles();
    mail.drive[step] = refuse;
    const key = keyOf(await mail.prepare(SHARE));
    const pressed = await mail.press(key, 'send');
    const next = keyOf(pressed);
    expect(next).toMatch(/^[\w-]{43}$/);
    expect(next).not.toBe(key);
    expect(JSON.stringify([pressed.content, pressed.structuredContent, auditRows(mail.h)])).not.toContain(next);
    const view = pressed.structuredContent?.card;
    expect(view).toMatchObject({ title: 'Not sent', buttons: ['draft', 'discard'] });
    expect(view?.detail).toMatch(/does not allow sharing this file outside: "large\.zip".*No email was sent/s);
    if (step === 'atGrant') expect(view?.detail).toMatch(/link to "large\.zip" exists.*nobody was given access/s);
    // Claude is told in fixed words, without the name.
    expect(textOf(pressed)).toMatch(/^The person pressed Send on the card\..*Nothing was sent/s);
    expect(textOf(pressed)).not.toContain('large.zip');

    // Neither value sends.
    expect((await mail.press(next, 'send')).isError).toBe(true);
    expect((await mail.press(key, 'draft')).isError).toBe(true);
    // Opened again from the chat it is drawn anew, with a value that cannot send either (J6-3).
    const reopened = await mail.show(key);
    expect(reopened.structuredContent?.card).toMatchObject({ title: 'Not sent', buttons: ['draft', 'discard'] });
    expect((await mail.press(keyOf(reopened), 'send')).isError).toBe(true);
    expect((await mail.press(next, 'draft')).isError).toBe(true);
    expect(mail.box.draft).toBeUndefined();

    const saved = await mail.press(keyOf(reopened), 'draft');
    expect(saved.structuredContent?.card).toMatchObject({
      title: 'Saved as draft',
      buttons: [],
      detail: expect.stringMatching(/not complete.*"large\.zip"/s),
    });
    expect(mail.attached()).toEqual(['offer.pdf']);
    expect(mail.box.draft?.body.content).not.toContain('sharepoint.com');
    expect(mail.box.sent).toBe(false);
    // The first value, which the chat still has, tells the same.
    expect((await mail.show(key)).structuredContent?.card).toMatchObject({ title: 'Saved as draft', buttons: [] });
  }
});

test('T-J30: the card itself goes on with the new value, and Discard leaves nothing', async () => {
  const mail = await connectedCardFiles();
  mail.drive.atCreateLink = () => Response.json({}, { status: 403 });
  const card = await mail.open(await mail.prepare(SHARE));
  await card.press('Send');
  expect(card.text()).toMatch(/^Not sent, .*large\.zip/s);
  expect(card.deciding()).toEqual(['Save as draft', 'Discard']);
  // It shows what the draft would be, and promises no link any more.
  expect(card.text()).toMatch(/large\.zip.*Not in the draft/s);
  expect(card.text()).not.toMatch(/after you press Send|after the yes|to view online/);
  await card.press('Discard');
  expect(card.text()).toMatch(/^Discarded, /);
  expect(card.deciding()).toEqual([]);
  expect(mail.box.draft).toBeUndefined();
});

test('T-J30: where a send is uncertain no button is offered, and a draft that stays is said to stay', async () => {
  const unsure = await connectedCardFiles({ fails: 'POST sample-reply-id-1/send' });
  const answer = await unsure.press(keyOf(await unsure.prepare(SHARE)), 'send');
  expect(keyOf(answer)).toBe('no-key');
  expect(answer.structuredContent?.card).toMatchObject({
    title: 'Not finished',
    buttons: [],
    detail: expect.stringMatching(/check Sent Items and Drafts/i),
  });

  const partial = await connectedCardFiles();
  const key = keyOf(await partial.prepare({ attachments: [{ work_area: 'offer.pdf' }] }));
  partial.drive.atDownload = () => new Response(null, { status: 503 });
  expect((await partial.press(key, 'send')).structuredContent?.card).toMatchObject({
    title: 'Not sent',
    buttons: [],
    detail: expect.stringMatching(/Nothing was sent.*stays in Drafts.*"offer\.pdf"/s),
  });
  expect((await partial.show(key)).structuredContent?.card).toMatchObject({ title: 'Not sent', detail: expect.stringContaining('Drafts') });
  expect(partial.box.sent).toBe(false);
});

test('T-J15: a long text is shortened with a line that says so, and Show all shows the rest', async () => {
  const mail = await connectedCardFiles();
  const shown = async (body: string) => mail.open(await mail.prepare({ body }));
  for (const [body, hidden] of [
    [`${'a'.repeat(1500)}${'b'.repeat(1234)}`, '1,234 more characters'],
    [`${'line\r\n'.repeat(20)}then\nthe end`, '2 more lines'],
    [`${'\u{1F600}'.repeat(1500)}bb`, '2 more characters'],
  ] as const) {
    const card = await shown(body);
    const whole = body.replaceAll('\r\n', '\n');
    expect(card.text()).toMatch(new RegExp(`shortened.*${hidden}`, 'is'));
    expect(card.text()).not.toContain(whole);
    await card.press('Show all');
    expect(card.text()).toContain(whole);
    expect(card.text()).not.toMatch(/shortened/i);
  }
  for (const body of ['a'.repeat(1500), Array(20).fill('line').join('\n')]) expect((await shown(body)).live()).toEqual(DECIDING);
});

test('T-J15: people, files and buttons are all there with 50 people and 10 files', async () => {
  const mail = await connectedCardFiles();
  const to = addresses(50);
  const attachments = Array.from({ length: 10 }, (_, i) => ({ name: `file-${i + 1}.txt`, text: 'x' }));
  const card = await mail.open(await mail.prepare({ to, attachments, body: 'long words '.repeat(500) }));
  for (const words of [...to, ...attachments.map(({ name }) => name), EMAIL.subject, 'To (50)', 'Files (10)']) {
    expect(card.text()).toContain(words);
  }
  expect(card.deciding()).toEqual(DECIDING);
});

test('J2-3: the card draws the email with its signature: words, bold, links as text, and the logo', async () => {
  const mail = await connectedCardFiles();
  expect((await mail.open(await mail.prepare())).text()).toContain('This account has no signature');
  await saveSignature(mail.browser, { ...SIGNATURE, logo: png(320) });
  const { main, text } = await mail.open(await mail.prepare());
  expect(text()).toContain('Sample Owner\nSample Firm & more\nSee our site');
  expect(main.all('strong').map(({ textContent }) => textContent)).toContain('Sample Firm');
  expect(main.all('a')).toEqual([]);
  expect(main.all('span').find(({ textContent }) => textContent === 'our site')?.title).toBe(SIGNATURE.links[0][1]);
  expect(main.all('img').map(({ src }) => src)).toEqual([expect.stringMatching(/^data:image\/png;base64,/)]);
});
