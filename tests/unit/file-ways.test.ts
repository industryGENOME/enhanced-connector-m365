import { afterEach, expect, test, vi } from 'vitest';
import { changesAt } from '../sample-box.js';
import { callCard, textOf } from '../sample-card.js';
import { connectedFiles, driveFile, LINK, MB, pageOfFile } from '../sample-files.js';
import { EMAIL } from '../sample-mail.js';
import { pathIn, wordsOf } from '../sample-page.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { ORIGINAL_ID } from '../sample-reply.js';
import { BY_CLAUDE, COPY, GROUPS, INSIDE, LIBRARY, LINKED, OF_EMAIL, ONE_DRIVE, OUTSIDE, OWN_LINK, SHARED, withLinked } from '../sample-ways.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const PAGE = pageOfFile('linked.xlsx');
const DECIDING = ['Send', 'Save as draft', 'Discard'];
const TOO_LARGE = { size: 60 * MB };

for (const { what, place, fields, args, recommended, why, live, not } of [
  { what: 'all internal, in a library', place: LIBRARY, args: { to: [INSIDE] }, recommended: OWN_LINK, why: 'SharePoint library', live: [COPY] },
  { what: 'one outside in To', place: LIBRARY, args: { to: [INSIDE, OUTSIDE] }, recommended: COPY, why: 'outside', live: [OWN_LINK] },
  { what: 'one outside in Cc', place: LIBRARY, args: { to: [INSIDE], cc: [OUTSIDE] }, recommended: COPY, why: 'outside', live: [OWN_LINK] },
  { what: 'one outside in Bcc', place: LIBRARY, args: { to: [INSIDE], bcc: [OUTSIDE] }, recommended: COPY, why: 'outside', live: [OWN_LINK] },
  { what: 'another domain of the firm', place: LIBRARY, args: { to: ['x@sub.own.test'] }, recommended: COPY, why: 'outside', live: [OWN_LINK] },
  { what: 'all internal, in OneDrive', place: ONE_DRIVE, args: { to: [INSIDE] }, recommended: COPY, why: 'OneDrive', live: [OWN_LINK] },
  { what: 'an unknown place', place: { driveId: 'x' }, args: { to: [INSIDE] }, recommended: COPY, why: 'does not say where', live: [] },
  { what: 'an address that is not known', place: LIBRARY, fields: { webUrl: 'https://other.test/x' }, args: { to: [INSIDE] }, recommended: COPY, why: 'no address', live: [] },
  { what: 'an address that is not known, and one outside', place: LIBRARY, fields: { webUrl: 7 }, args: { to: [OUTSIDE] }, recommended: COPY, why: 'outside', live: [], not: 'cannot go as a link: .*no address' },
  { what: 'too large, internal, in a library', place: LIBRARY, fields: TOO_LARGE, args: { to: [INSIDE] }, recommended: OWN_LINK, why: 'SharePoint library', live: [], not: 'cannot go as a copy' },
  { what: 'too large, with one outside', place: LIBRARY, fields: TOO_LARGE, args: { to: [OUTSIDE], share_large_files: true }, recommended: SHARED, why: '25 MB', live: [OWN_LINK] },
  { what: 'too large, at an unknown place', place: { driveId: 'sample-drive-id' }, fields: TOO_LARGE, args: { to: [OUTSIDE], share_large_files: true }, recommended: SHARED, why: '25 MB', live: [], not: 'does not say where' },
] as { what: string; place: object; fields?: object; args: object; recommended: string; why: string; live: string[]; not?: string }[]) {
  test(`T-J31: ${what}: "${recommended}" is recommended, with its reason`, async () => {
    const mail = await withLinked({ ...place }, { ...fields });
    const card = await mail.open(await mail.prepare({ ...args, attachments: [LINKED] }));
    expect(card.text()).toMatch(new RegExp(`Recommended: ${recommended}, because [^.]*${why}`));
    expect(card.live().filter((label) => label !== 'Open')).toEqual([...live, ...DECIDING]);
    if (live.length > 0) expect(card.text()).toContain(`${recommended} (in use, recommended)`);
    if (not) expect(card.text()).toMatch(new RegExp(not));
    expect(changesAt(mail.h)).toEqual([]);
  });
}

test('T-J31: a file from an email and one by Claude always go as a copy, whoever gets them', async () => {
  const mail = await withLinked(LIBRARY);
  for (const to of [[INSIDE], [OUTSIDE]]) {
    const card = await mail.open(await mail.prepare({ to, attachments: [OF_EMAIL, BY_CLAUDE] }));
    expect(card.text()).toMatch(/from an email always goes as a copy.*Claude wrote always goes as a copy/s);
    expect(card.live()).toEqual(['View', ...DECIDING]);
  }
});

test('T-J31: on a personal account nobody is internal, also at the same address domain', async () => {
  const mail = await withLinked({ ...ONE_DRIVE, driveType: 'personal' });
  await mail.setReadOnly('personal', 'off');
  const card = await mail.open(await mail.prepare({ alias: 'personal', to: [INSIDE], attachments: [LINKED] }));
  expect(card.text()).toMatch(new RegExp(`Recommended: ${COPY}, because [^.]*personal account`));
  expect(card.text()).not.toContain(GROUPS);
});

test('T-J31: too large without the word of the person is refused as before, and so is a link that is not possible', async () => {
  const mail = await withLinked(ONE_DRIVE, TOO_LARGE);
  const refused = await mail.prepare({ to: [INSIDE], attachments: [LINKED] });
  expect(textOf(refused)).toMatch(/At most 25 MB.*"share_large_files".*Nothing was done\./s);
  mail.drive.linked = driveFile('linked.xlsx');
  expect(textOf(await mail.prepare({ attachments: [{ ...LINKED, as: 'link' }] }))).toMatch(
    /Entry 1 of "attachments" cannot go as a link: .*does not say where.*Nothing was done\./s,
  );
});

test('T-J32: a plain link makes no request that creates a link or gives access, and the email holds its own address', async () => {
  for (const [kind, words] of [
    ['prepare', 'sample body words'],
    ['prepareForward', 'our new words'],
  ] as const) {
    const mail = await withLinked(LIBRARY);
    const card = await mail.open(await mail[kind]({ to: [INSIDE], attachments: [LINKED, BY_CLAUDE] }));
    expect(card.text()).toMatch(/gives nobody access.*without access will have to ask for it/is);
    expect(card.text()).toContain(GROUPS);
    // The email on the card has the address already, as it will go.
    expect(card.text()).toContain(PAGE);
    await card.press('Send');
    expect(card.text()).toMatch(/^Sent, /);
    expect(mail.box.sent).toBe(true);
    const content = mail.box.draft?.body.content ?? '';
    expect(content).toContain(PAGE);
    expect(content).toContain(words);
    expect(mail.attached()).toContain('note.txt');
    expect(mail.attached()).not.toContain('linked.xlsx');
    expect(changesAt(mail.h).join('\n')).not.toMatch(/createLink|grant|invite|permission/i);
    // It is not fetched either.
    expect(mail.outside()).toEqual([]);
  }
});

test('T-J32: every link to internal people alone says that groups may include people from outside, and no other does', async () => {
  const shared = await withLinked(ONE_DRIVE, TOO_LARGE);
  const inside = await shared.open(await shared.prepare({ to: [INSIDE], attachments: [LINKED], share_large_files: true }));
  expect(inside.text()).toMatch(new RegExp(`view only, for everyone in To and Cc.*${GROUPS}`, 's'));
  const mail = await withLinked(LIBRARY);
  for (const [to, as] of [
    [[INSIDE, OUTSIDE], 'link'],
    [[INSIDE], 'copy'],
  ] as const) {
    expect((await mail.open(await mail.prepare({ to, attachments: [{ ...LINKED, as }] }))).text()).not.toContain(GROUPS);
  }
});

for (const base of [
  { kind: 'new', subject: EMAIL.subject, body: EMAIL.body },
  { kind: 'forward', message_id: ORIGINAL_ID, text: 'our new words' },
]) {
  test(`T-J35: ${base.kind}: a draft uses the recommended way, makes no sharing link and says how each file went`, async () => {
    for (const [to, as, isLink] of [
      [INSIDE, undefined, true],
      [OUTSIDE, undefined, false],
      [OUTSIDE, 'link', true],
      [INSIDE, 'copy', false],
    ] as const) {
      const mail = await withLinked(LIBRARY);
      const attachments = [{ ...LINKED, ...(as && { as }) }, { work_area: 'large.zip' }, BY_CLAUDE];
      const text = textOf(await callCard(mail.h, mail.token, 'cec_draft_mail', { alias: 'work', ...base, to: [to], attachments }));
      expect(ownPart(text)).toContain('Saved as a draft, not sent.');
      expect(wrapped(text)).toContain(`"linked.xlsx" as ${isLink ? 'a link to the file, with nobody given access' : 'an attached copy'}`);
      expect(wrapped(text)).toContain('"note.txt" as an attached copy');
      expect(wrapped(text)).toContain('Missing: "large.zip"');
      expect(wrapped(text)).not.toContain('"large.zip" as');
      expect(mail.attached().includes('linked.xlsx')).toBe(!isLink);
      expect((mail.box.draft?.body.content ?? '').includes(PAGE)).toBe(isLink);
      expect(changesAt(mail.h).join()).not.toMatch(/createLink|grant|send$/i);
    }
  });
}

test('T-J35: a client without a card gets files as before', async () => {
  const mail = await withLinked(LIBRARY);
  // Everyone is inside and the file is in a library, but there is no card to show a link on.
  const path = pathIn(await mail.sendFiles([{ link: LINK }], undefined, { to: [INSIDE] }));
  const page = wordsOf(await (await mail.browser.get(path)).text());
  expect(page).toContain('"linked.xlsx"');
  expect(page).not.toMatch(/goes as a link|Recommended/);
  expect(wordsOf(await (await mail.browser.post(path, { answer: 'send' })).text())).toContain('Microsoft accepted it.');
  expect(mail.attached()).toEqual(['linked.xlsx']);
  expect((await mail.sendFiles([{ ...LINKED, as: 'link' }], undefined, { to: [INSIDE] })).text).toMatch(/"as".*Nothing was done\./s);
  // With the card off it is no argument at all.
  const off = await connectedFiles();
  expect((await off.sendFiles([{ ...LINKED, as: 'copy' }])).text).toMatch(/it must hold work_area alone.*Nothing was done\./s);
});
