import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { GRAPH, mcp } from '../helpers.js';
import { changesAt, LONG_BODY, pathOfPage, type Asked } from '../sample-box.js';
import { connectedFiles, driveFile, LINK, MB, webUrlOf, type SampleLink } from '../sample-files.js';
import { TO } from '../sample-mail.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { EARLIER, file, original, ORIGINAL_ID, people, REPLY_ID } from '../sample-reply.js';
import { png, saveSignature, SIGNATURE } from '../sample-signature.js';
import { auditRows, codeIn } from '../sample-tools.js';

const NOW = '2026-12-24T09:30:00Z';
const ENDS = '2027-01-23';

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date'], now: new Date(NOW) });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

type Files = Awaited<ReturnType<typeof connectedFiles>>;
const quiet = () => vi.spyOn(console, 'error').mockImplementation(() => undefined);
const sized = (name: string, size: number) => ({ ...driveFile(name), size });

const LARGE = { work_area: 'large.zip' };
const SMALL = { work_area: 'offer.pdf' };
const CC = ['third.person@sample.test'];
const BCC = ['fourth.person@sample.test'];
const SHARE = { share_large_files: true, cc: CC };
/** What the box, the page and the preview say of a file that goes as a link. */
const AS_LINK = `goes as a link below the text: view only, for the recipients named above, ends on ${ENDS}, later changes to the file show to them`;
const LARGE_URL = webUrlOf('id-of-large.zip');

/** Sending with links switched on, and one file in the work area that is too large to attach. */
async function connectedLinks(options: Parameters<typeof connectedFiles>[0] = {}) {
  const mail = await connectedFiles({ sharingLinksEnabled: true, ...options });
  mail.drive.items = [sized('large.zip', 60 * MB), driveFile('offer.pdf')];
  /** What was asked of Microsoft about links, in order. */
  const linkCalls = () =>
    mail.h.calls.filter(({ url }) => /\/createLink$|\/permissions?\//.test(url)).map(({ method, url, body }) => ({ method, path: url.slice(GRAPH.length), body }));
  const granted = () => linkCalls().filter(({ path }) => path.endsWith('/grant'));
  return { ...mail, linkCalls, granted };
}

/** In no order: the clock stands still here, and the rows are named by the time. */
const rowsOf = (mail: Files) => auditRows(mail.h);
const sentBody =(mail: Files) => mail.box.draft?.body.content ?? '';

test('T-H15: a link is made only after the yes: view only, with an end date, read back, and only then for the recipients of the email', async () => {
  const mail = await connectedLinks();
  const { asked, sent } = await mail.sendAfterYes([LARGE, SMALL], () => expect(changesAt(mail.h)).toEqual([]), SHARE);
  expect(asked.request?.message).toContain(
    `Files (2): "large.zip" (60.0 MB, from the work area, ${AS_LINK}), ` +
      '"offer.pdf" (20 bytes, from the work area). Signature: none. Text:',
  );
  expect(sent.isError).toBe(false);
  expect(sent.text).toContain(`1 file went as a sharing link, view only, until ${ENDS}.`);

  const [create, readBack, grant, ...others] = mail.linkCalls();
  expect(others).toEqual([]);
  expect(create).toMatchObject({ method: 'POST', path: '/drives/sample-drive-id/items/id-of-large.zip/createLink' });
  expect(JSON.parse(create?.body ?? '')).toEqual({ type: 'view', scope: 'users', expirationDateTime: '2027-01-23T09:30:00.000Z' });
  expect(readBack).toMatchObject({ method: 'GET', path: '/drives/sample-drive-id/items/id-of-large.zip/permissions/link-to-id-of-large.zip' });
  expect(grant).toMatchObject({ method: 'POST', path: `/shares/u!${Buffer.from(LARGE_URL).toString('base64url')}/permission/grant` });
  expect(JSON.parse(grant?.body ?? '')).toEqual({ recipients: [...TO, ...CC].map((email) => ({ email })), roles: ['read'] });

  // The email is made after that. The large file is a link in it and never fetched; the small one is attached.
  expect(changesAt(mail.h).map((path) => path.replace(/^.*\//, ''))).toEqual(['createLink', 'grant', 'messages', 'attachments', 'send']);
  expect(mail.box.sent).toBe(true);
  expect(mail.attached()).toEqual(['offer.pdf']);
  expect(mail.outside().map(({ url }) => url).join()).not.toContain('large');
  // Without a signature it stays plain text.
  expect(mail.box.draft?.body).toMatchObject({ contentType: 'Text', content: expect.stringMatching(/^sample body words\nand a second line\n\n/) });
  expect(sentBody(mail)).toContain(`large.zip (60.0 MB): ${LARGE_URL}`);
  // The file whose access changed, and the email.
  expect(rowsOf(mail)).toContainEqual(expect.objectContaining({ outcome: 'done', approval: 'box', itemIds: ['id-of-large.zip', REPLY_ID] }));
  expect(JSON.stringify(rowsOf(mail))).not.toMatch(/@|sample-my/);
});

test('T-H15: without a yes there is no link: a draft says which file is missing, and a no leaves nothing', async () => {
  for (const [reply, isDraft] of [
    [{ action: 'cancel' }, true],
    [{ capabilities: {} }, true],
    [{ action: 'decline' }, false],
  ] as const) {
    const mail = await connectedLinks();
    const { state } = await mail.sendFiles([LARGE, SMALL], undefined, SHARE);
    const answer = await mail.sendFiles([LARGE, SMALL], { ...('action' in reply ? { state } : {}), ...reply }, SHARE);
    expect(mail.linkCalls()).toEqual([]);
    expect(mail.box.sent).toBe(false);
    if (!isDraft) {
      expect(mail.box.draft).toBeUndefined();
      continue;
    }
    expect(ownPart(answer.text)).toMatch(/File 1 of 2 is missing from it: .*sharing link is made only after the person's yes/s);
    expect(ownPart(answer.text)).not.toContain('large.zip');
    expect(wrapped(answer.text)).toBe('Missing: "large.zip"');
    expect(mail.attached()).toEqual(['offer.pdf']);
    expect(sentBody(mail)).toBe('sample body words\nand a second line');
  }
  // A file that fails besides is named as well, with its own place.
  quiet();
  const mail = await connectedLinks();
  mail.drive.atDownload = () => new Response(null, { status: 503 });
  const saved = await mail.sendFiles([LARGE, SMALL], { capabilities: {} }, SHARE);
  expect(ownPart(saved.text)).toMatch(/File 1 of 2 is missing.*File 2 of 2 is missing/s);
  expect(wrapped(saved.text)).toBe('Missing: "large.zip"\nMissing: "offer.pdf"');
});

test('T-H15: a file goes as a link only when it is asked for, does not fit, and comes from the work area or a link', async () => {
  const refusal = (words: RegExp) => ({ isError: true, request: undefined, text: expect.stringMatching(words) });
  const mail = await connectedLinks({ message: original({ attachments: [file('earlier.pdf', 30 * MB)] }) });
  // Not asked for: refused as before, with word of how.
  expect(await mail.sendFiles([LARGE])).toMatchObject(refusal(/At most 25 MB.*"share_large_files".*Nothing was done\.$/s));
  expect(await mail.sendFiles([LARGE], undefined, { share_large_files: false })).toMatchObject(refusal(/At most 25 MB/));
  // Of an email's own files no link can be made.
  const ofEmail = [{ message_id: ORIGINAL_ID, name: 'earlier.pdf' }];
  expect(await mail.sendFiles(ofEmail)).toMatchObject({ text: expect.not.stringContaining('share_large_files') });
  expect(await mail.sendFiles([...ofEmail, SMALL], undefined, SHARE)).toMatchObject(refusal(/At most 25 MB.*work area or from a link/s));
  expect(await mail.forward({ attachments: [LARGE], share_large_files: true })).toMatchObject(refusal(/At most 25 MB/));

  // They fit: attached as always.
  const fits = await mail.sendAfterYes([SMALL], undefined, SHARE);
  expect(fits.asked.request?.message).not.toContain('link');
  expect(fits.sent.isError).toBe(false);
  expect(mail.attached()).toEqual(['offer.pdf']);
  expect(mail.linkCalls()).toEqual([]);

  // As few as possible: the largest first.
  mail.drive.items = [sized('one.zip', 10 * MB), sized('two.zip', 14 * MB), sized('three.zip', 12 * MB)];
  const three = [{ work_area: 'one.zip' }, { work_area: 'two.zip' }, { work_area: 'three.zip' }];
  const message = (await mail.sendFiles(three, undefined, SHARE)).request?.message ?? '';
  expect(message.match(/"[^"]*" \([^)]*goes as a link/g)).toEqual(['"two.zip" (14.0 MB, from the work area, goes as a link']);

  // A file that somebody gave a link to can go too.
  mail.drive.linked = sized('linked.xlsx', 40 * MB);
  expect((await mail.sendAfterYes([{ link: LINK }], undefined, SHARE)).sent.isError).toBe(false);
  expect(sentBody(mail)).toContain(`linked.xlsx (40.0 MB): ${webUrlOf('id-of-linked.xlsx')}`);
});

test('T-H31: anybody in Bcc together with a file that would go as a link is refused before the person is asked', async () => {
  const refusal = { isError: true, request: undefined, text: expect.stringMatching(/At most 25 MB.*anybody in Bcc cannot .*sharing link.*ask the person.*Nothing was done\.$/s) };
  for (const approvalBoxEnabled of [true, false]) {
    for (const share of [{ share_large_files: true }, {}]) {
      const mail = await connectedLinks({ approvalBoxEnabled });
      const args = { attachments: [LARGE, SMALL], bcc: BCC, ...share };
      // With no box possible it must not become a draft either.
      for (const answer of [undefined, { capabilities: {} }]) {
        for (const ask of [() => mail.sendFiles([LARGE, SMALL], answer, args), () => mail.reply(args, answer), () => mail.forward(args, answer)]) {
          const refused = await ask();
          expect(refused).toMatchObject(refusal);
          expect(refused.text).not.toMatch(/fourth|large\.zip|Confirm code/);
        }
      }
      expect(mail.linkCalls()).toEqual([]);
      expect(changesAt(mail.h)).toEqual([]);
      expect(mail.box.draft).toBeUndefined();
    }
  }
});

test('T-H31: Bcc without a link still works, and so does a link without Bcc', async () => {
  const mail = await connectedLinks();
  // The file fits, so it is attached, whether or not a link was asked for.
  expect((await mail.sendAfterYes([SMALL], undefined, { ...SHARE, bcc: BCC })).sent.isError).toBe(false);
  expect(mail.attached()).toEqual(['offer.pdf']);
  expect(mail.linkCalls()).toEqual([]);
  expect((await mail.sendAfterYes([LARGE], undefined, { ...SHARE, bcc: [] })).sent.isError).toBe(false);
  expect(mail.granted()).toHaveLength(1);
  // Somebody who is on the reply already is not in Bcc.
  const answered = await mail.reply({ attachments: [LARGE], share_large_files: true, bcc: ['sender@sample.test'] });
  expect(answered.request?.message).toContain(AS_LINK);
});

test('T-H32: the line about a sharing link says that later changes to the file show, in the box, on the page and in the preview', async () => {
  const says = /large\.zip[^)]*goes as a link[^)]*, later changes to the file show to them\)/;
  const mail = await connectedLinks();
  const args = { attachments: [LARGE], share_large_files: true };
  for (const asked of [await mail.sendFiles([LARGE], undefined, SHARE), await mail.reply(args), await mail.forward(args)]) {
    expect(asked.request?.message).toMatch(says);
  }
  const paged = await mail.sendFiles([LARGE], undefined, { ...SHARE, body: LONG_BODY });
  expect(await (await mail.browser.get(pathOfPage(paged))).text()).toMatch(says);
  expect((await mail.sendFiles([SMALL], undefined, SHARE)).request?.message).not.toContain('later changes');
  const older = await connectedLinks({ approvalBoxEnabled: false });
  expect(wrapped((await older.send({ ...args, cc: CC })).text)).toMatch(says);
});

test('T-H15: links are for work alone and exist only with their switch on', async () => {
  const mail = await connectedLinks();
  await mail.setReadOnly('personal', 'off');
  mail.h.calls.length = 0;
  const refused = await mail.sendFiles([LARGE], undefined, { alias: 'personal', share_large_files: true });
  expect(refused).toMatchObject({ isError: true, request: undefined, text: expect.stringMatching(/Microsoft does not support a link for named people.*Nothing was done\.$/s) });
  expect(mail.h.calls).toEqual([]);
  expect((await mail.sendFiles([LARGE], undefined, { alias: 'personal' })).text).not.toContain('share_large_files');
  expect((await mail.sendFiles([SMALL], undefined, { alias: 'personal', share_large_files: false })).request).toBeDefined();
  for (const value of ['true', 1, null]) {
    expect((await mail.sendFiles([SMALL], undefined, { share_large_files: value })).text).toMatch(/"share_large_files" must be true or false/);
  }

  const off = await connectedFiles();
  off.drive.items = [sized('large.zip', 60 * MB)];
  off.h.calls.length = 0;
  for (const ask of [() => off.sendFiles([LARGE], undefined, { share_large_files: true }), () => off.reply({ share_large_files: true }), () => off.forward({ share_large_files: true })]) {
    expect(await ask()).toMatchObject({ isError: true, request: undefined, text: expect.stringMatching(/^This tool takes .* only\./) });
  }
  expect(off.h.calls).toEqual([]);
  expect((await off.sendFiles([LARGE])).text).toMatch(/At most 25 MB/);
  const listed = async ({ h, token }: Files) => await (await mcp(h, 'tools/list', {}, token)).text();
  expect(await listed(off)).not.toMatch(/share_large_files|sharing link/);
  expect((await listed(mail)).match(/"share_large_files":/g)).toHaveLength(3);
});

test('T-H15, T-H23: a link that does not read back as agreed gives nobody access and stops the email', async () => {
  const errors = quiet();
  const stranger = (kind: string, fields: object) => (link: SampleLink) => (link.grantedToIdentitiesV2 = [{ [kind]: { displayName: 'zzstranger', ...fields } }]);
  const wrong: [string, (link: SampleLink) => unknown][] = [
    ['can be edited', (link) => (link.link.type = 'edit')],
    ['has a role to write', (link) => (link.roles = ['write'])],
    ['has no roles', (link) => (link.roles = undefined)],
    ['for the whole firm', (link) => (link.link.scope = 'organization')],
    ['for anyone', (link) => (link.link.scope = 'anonymous')],
    ['no end date', (link) => (link.expirationDateTime = undefined)],
    ['an empty end date', (link) => (link.expirationDateTime = null)],
    ["Microsoft's date for none", (link) => (link.expirationDateTime = '0001-01-01T00:00:00Z')],
    ['a later end date', (link) => (link.expirationDateTime = '2027-01-24T00:00:00Z')],
    ['lets in somebody else', stranger('user', { email: 'zzother@sample.test' })],
    ['lets in somebody without an address', stranger('user', {})],
    ['lets in a group', stranger('siteGroup', {})],
    ['lets in a recipient and somebody else', (link) => (link.grantedToIdentitiesV2 = [{ user: { email: TO[0] } }, { user: { email: 'zzother@sample.test' } }])],
    ['does not say whom it lets in', (link) => (link.grantedToIdentitiesV2 = undefined)],
    ['has no address', (link) => (link.link.webUrl = undefined)],
    ['has an address that is not https', (link) => (link.link.webUrl = 'http://sample-my.sharepoint.com/x')],
  ];
  for (const [what, tamper] of wrong) {
    const mail = await connectedLinks();
    mail.drive.tamperLink = tamper;
    const { sent } = await mail.sendAfterYes([LARGE, SMALL], undefined, SHARE);
    expect(sent.isError, what).toBe(true);
    expect(ownPart(sent.text), what).toMatch(/Nothing was sent, and the connector gave nobody access\./);
    expect(ownPart(sent.text), what).toMatch(/link .* may still be there/s);
    expect(ownPart(sent.text)).not.toContain('large.zip');
    expect(wrapped(sent.text), what).toBe('The file that stopped it: "large.zip"');
    expect(mail.granted(), what).toEqual([]);
    expect(mail.box.draft, what).toBeUndefined();
    // The file is there, as something was changed about it.
    expect(rowsOf(mail)).toContainEqual(expect.objectContaining({ outcome: 'failed', itemIds: ['id-of-large.zip'] }));
  }
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/zz|large|sample-my|@/);

  // With two files, one bad link is enough: nobody gets access to the other either.
  const mail = await connectedLinks();
  mail.drive.items.push(sized('second.zip', 50 * MB));
  mail.drive.tamperLink = (link) => String(link.id).includes('second') && (link.expirationDateTime = undefined);
  const { sent } = await mail.sendAfterYes([LARGE, { work_area: 'second.zip' }], undefined, SHARE);
  expect(sent.isError).toBe(true);
  expect(mail.drive.links.size).toBe(2);
  expect(mail.granted()).toEqual([]);
  // The good link is there as well, and is told of.
  expect(ownPart(sent.text)).toMatch(/gave nobody access\. A sharing link that nobody was given access to exists now\./);
  expect(wrapped(sent.text)).toBe(`Links given to nobody: "large.zip", until ${ENDS}\nThe file that stopped it: "second.zip"`);
});

test('T-H23: an existing link is fine when it lets in none but recipients, whatever the letters, and ends no later', async () => {
  const mail = await connectedLinks();
  mail.drive.tamperLink = (link) => {
    link.expirationDateTime = '2027-01-10T00:00:00Z';
    link.grantedToIdentitiesV2 = [{ user: { displayName: 'First' }, siteUser: { email: TO[0]?.toUpperCase() } }];
  };
  const { sent } = await mail.sendAfterYes([LARGE], undefined, SHARE);
  expect(sent.isError).toBe(false);
  expect(sent.text).toContain('until 2027-01-10.');
  expect(mail.granted()).toHaveLength(1);
});

test("T-H23: the firm's settings refuse the link or the people: nothing is sent, and Claude is told so", async () => {
  const errors = quiet();
  const refused = (status: number) => () => Response.json({ error: { code: 'zzcode', message: 'zzmicrosoft words' } }, { status });
  for (const status of [400, 403]) {
    const mail = await connectedLinks();
    mail.drive.atCreateLink = refused(status);
    const { sent } = await mail.sendAfterYes([LARGE], undefined, SHARE);
    expect(sent.isError).toBe(true);
    expect(ownPart(sent.text)).toMatch(/"work" does not allow .*Nothing was sent, and the connector gave nobody access\./s);
    expect(mail.granted()).toEqual([]);
    expect(mail.box.draft).toBeUndefined();
  }
  // Microsoft can refuse the people in more than one way: the whole request, or some of them in a good answer.
  const partly = { value: [{ id: 'x', roles: ['read'] }, { error: { code: 'zzcode', message: 'zzmicrosoft words' } }] };
  for (const [grant, isCertain] of [
    [refused(400), true],
    [refused(403), true],
    [() => Response.json(partly, { status: 207 }), false],
    [() => Response.json(partly), false],
    [() => Response.json({ value: [{ id: 'x' }] }, { status: 207 }), false],
  ] as const) {
    const mail = await connectedLinks();
    mail.drive.atGrant = grant;
    const { sent } = await mail.sendAfterYes([LARGE], undefined, SHARE);
    expect(sent.isError).toBe(true);
    expect(ownPart(sent.text)).toMatch(/"work" does not allow .*Nothing was sent/s);
    expect(sent.text).not.toContain('zz');
    if (isCertain) {
      expect(ownPart(sent.text)).toMatch(/gave nobody access\. A sharing link that nobody was given access to exists now\./);
      expect(wrapped(sent.text)).toBe(`Links given to nobody: "large.zip", until ${ENDS}`);
    } else expect(wrapped(sent.text)).toContain(`"large.zip", view only, until ${ENDS}, for ${[...TO, ...CC].join(', ')}`);
    expect(mail.granted()).toHaveLength(1);
    expect(mail.box.draft).toBeUndefined();
  }
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/zz|large|@/);
});

test('T-H23: when the email fails after the link was made, Claude is told that the link exists, for whom and until when', async () => {
  const errors = quiet();
  const exists = `Sharing links: "large.zip", view only, until ${ENDS}, for ${[...TO, ...CC].join(', ')}`;
  const told = (answer: Asked) => {
    expect(answer.isError).toBe(true);
    expect(ownPart(answer.text)).toMatch(/sharing link .* exists.*end it in OneDrive/s);
    expect(wrapped(answer.text)).toContain(exists);
  };
  for (const fails of [`POST ${REPLY_ID}/send`, `POST ${REPLY_ID}/attachments`]) {
    const mail = await connectedLinks({ fails });
    told((await mail.sendAfterYes([LARGE, SMALL], undefined, SHARE)).sent);
    expect(mail.box.sent).toBe(false);
    expect(mail.granted()).toHaveLength(1);
    expect(rowsOf(mail)).toContainEqual(expect.objectContaining({ outcome: 'failed', itemIds: ['id-of-large.zip', REPLY_ID] }));
  }
  // Microsoft gave no answer about the people: they may have access.
  for (const answer of [() => new Response(null, { status: 503 }), () => Response.json({ value: [] })]) {
    const silent = await connectedLinks();
    silent.drive.atGrant = answer;
    const { sent } = await silent.sendAfterYes([LARGE], undefined, SHARE);
    told(sent);
    expect(ownPart(sent.text)).toMatch(/did not say whether it gave these people access.*Nothing was sent\./s);
    expect(silent.box.draft).toBeUndefined();
  }
  // Of two files one fails. The first is shared by then, or may be, and the other link was made and given to nobody.
  for (const atGrant of [
    (count: number) => (count > 1 ? new Response(null, { status: 403 }) : undefined),
    () => new Response(null, { status: 503 }),
  ]) {
    const two = await connectedLinks();
    two.drive.items.push(sized('second.zip', 50 * MB));
    two.drive.atGrant = () => atGrant(two.granted().length);
    const half = (await two.sendAfterYes([LARGE, { work_area: 'second.zip' }], undefined, SHARE)).sent;
    told(half);
    expect(ownPart(half.text)).toMatch(/A sharing link that nobody was given access to exists now\..*The sharing link to 1 file exists now/s);
    expect(wrapped(half.text)).toBe(`Links given to nobody: "second.zip", until ${ENDS}\n${exists}`);
  }
  // The page names it as well.
  const paged = await connectedLinks({ fails: `POST ${REPLY_ID}/send` });
  const asked = await paged.sendFiles([LARGE], undefined, { ...SHARE, body: LONG_BODY });
  await paged.browser.post(pathOfPage(asked), { answer: 'send' });
  expect(await (await paged.browser.get(pathOfPage(asked))).text()).toContain(exists.replaceAll('"', '&quot;'));
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/large|sample-my|@/);
});

test('T-H15: a file that changed since the yes, or another end date, makes no link', async () => {
  const changes: ((mail: Files) => unknown)[] = [
    ({ drive }) => (drive.items[0] = { ...sized('large.zip', 60 * MB), cTag: '"c:{x},2"' }),
    ({ drive }) => (drive.items[0] = sized('large.zip', 61 * MB)),
  ];
  for (const change of changes) {
    const mail = await connectedLinks();
    const { sent } = await mail.sendAfterYes([LARGE], () => change(mail), SHARE);
    expect(sent).toMatchObject({ isError: true, text: expect.stringContaining('no longer exactly what the person was shown') });
    expect(mail.linkCalls()).toEqual([]);
  }
  vi.setSystemTime(new Date('2026-12-24T23:59:00Z'));
  const mail = await connectedLinks();
  const { sent } = await mail.sendAfterYes([LARGE], () => vi.setSystemTime(new Date('2026-12-25T00:01:00Z')), SHARE);
  expect(sent.isError).toBe(true);
  expect(mail.linkCalls()).toEqual([]);
});

test('H5-3: the full page shows the email with the place of the link, and Send there makes it', async () => {
  const mail = await connectedLinks();
  const asked = await mail.sendFiles([LARGE], undefined, { ...SHARE, body: LONG_BODY });
  const page = await (await mail.browser.get(pathOfPage(asked))).text();
  expect(page).toContain(`&quot;large.zip&quot; (60.0 MB, from the work area, ${AS_LINK})`);
  expect(page).toMatch(/last sample line<br><br>.*large\.zip \(60\.0 MB\): \(the link, made after the yes\)/s);
  expect(mail.linkCalls()).toEqual([]);
  await mail.browser.post(pathOfPage(asked), { answer: 'send' });
  expect(mail.box.sent).toBe(true);
  expect(sentBody(mail)).toContain(LARGE_URL);
  expect(mail.granted()).toHaveLength(1);
});

test('H5-3: a reply and a forward carry the link between the text and the signature, above the earlier message', async () => {
  const message = original({ attachments: [file('earlier.pdf', 3000)] });
  for (const what of ['reply', 'forward'] as const) {
    const mail = await connectedLinks({ message });
    await saveSignature(mail.browser, { ...SIGNATURE, logo: png() });
    const args = { attachments: [LARGE, SMALL], share_large_files: true };
    const asked = await mail[what](args);
    expect(asked.request?.message).toContain('goes as a link below the text');
    const sent = await mail[what](args, { action: 'accept', state: asked.state });
    expect(sent.isError, sent.text).toBe(false);
    expect(mail.box.sent).toBe(true);
    expect(mail.attached()).toEqual([...(what === 'forward' ? ['earlier.pdf'] : []), 'picture-1.png', 'offer.pdf']);
    const body = sentBody(mail);
    const url = LARGE_URL.replaceAll('&', '&amp;');
    expect(body).toContain(`<a href="${url}">${url}</a>`);
    const places = ['our new words', url, 'cid:picture-1', EARLIER].map((part) => body.indexOf(part));
    expect(places).toEqual(places.toSorted((a, b) => a - b));
    expect(places[0]).toBeGreaterThan(0);
    const [grant] = mail.granted();
    expect(JSON.parse(grant?.body ?? '')).toMatchObject({ recipients: [{ email: what === 'reply' ? 'sender@sample.test' : 'new@sample.test' }] });
  }
  // One that reads back differently is not sent, and the link is told of.
  quiet();
  const mail = await connectedLinks({ message, tamper: (draft) => (draft.toRecipients = people('extra@sample.test')) });
  const args = { attachments: [LARGE], share_large_files: true };
  const sent = await mail.reply(args, { action: 'accept', state: (await mail.reply(args)).state });
  expect(sent.isError).toBe(true);
  expect(ownPart(sent.text)).toMatch(/Nothing was sent\..*the people.*sharing link .* exists/s);
  expect(mail.box.sent).toBe(false);
});

test('H5-3: with the box off the preview says the same, and the code is the yes', async () => {
  const mail = await connectedLinks({ approvalBoxEnabled: false });
  const args = { attachments: [LARGE], ...SHARE };
  const preview = await mail.send(args);
  expect(wrapped(preview.text)).toContain(AS_LINK);
  expect(mail.linkCalls()).toEqual([]);
  expect((await mail.send({ ...args, confirm_code: codeIn(preview.text) })).isError).toBe(false);
  expect(mail.granted()).toHaveLength(1);
  expect(sentBody(mail)).toContain(LARGE_URL);
});

test('T-H24: making a link asks for files, in a pass of its own, and a draft without the link asks for none', async () => {
  const mail = await connectedLinks();
  mail.h.calls.length = 0;
  await mail.sendAfterYes([LARGE], undefined, SHARE);
  expect(mail.scopes().toSorted()).toEqual(['Files.ReadWrite.All', 'Files.ReadWrite.All', 'Files.ReadWrite.All', 'Mail.ReadWrite Mail.Send']);
  mail.h.calls.length = 0;
  await mail.sendFiles([LARGE], { capabilities: {} }, SHARE);
  expect(mail.scopes().toSorted()).toEqual(['Files.ReadWrite.All', 'Mail.ReadWrite']);
});
