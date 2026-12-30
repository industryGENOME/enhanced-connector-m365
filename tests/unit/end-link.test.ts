import { afterEach, expect, test, vi } from 'vitest';
import { createGraphClient, type GraphDeps } from '../../src/microsoft/graph.js';
import { GRAPH } from '../helpers.js';
import { FORM_AND_LINK } from '../sample-box.js';
import { keyOf, textOf, type Answer } from '../sample-card.js';
import { folder, forThoseWithAccess, WORK_DRIVE, item, LIBRARY, linkOfOwner, opener, OTHER_DRIVE, owner, PERSONAL_DRIVE, sharingLink, type Item } from '../sample-finding.js';
import { connectedLinks, from, IN_LIBRARY } from '../sample-links.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => vi.restoreAllMocks());
const quiet = () => (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) => vi.spyOn(console, level).mockImplementation(() => undefined));
const FILE = `${WORK_DRIVE}/a`;
const cardIn = ({ structuredContent }: Answer) => structuredContent?.card;
const deleted = (file: string, id: string) => `DELETE /drives/${file.replace('/', '/items/')}/permissions/${id}`;

test('T-K10: ending a link asks Microsoft for that one permission only, after the press, on either account and in a library', async () => {
  const { h, reset, linksOf, endLink, changes, access, press } = await connectedLinks();
  for (const [alias, file, id, at, left] of [
    ['work', FILE, 'link-any', 0, 2],
    ['work', FILE, 'link-people', 1, 2],
    ['work', IN_LIBRARY, 'link-lib', 0, 0],
    ['personal', `${PERSONAL_DRIVE}/b`, 'link-b', 0, 0],
  ] as const) {
    reset(alias);
    const link = (await linksOf({ alias, file }))[at];
    const prepared = await endLink({ alias, file, link });
    expect(changes(), id).toEqual([]);
    const done = await press(keyOf(prepared), 'send');
    expect(done.isError, textOf(done)).toBeUndefined();
    expect(textOf(done)).toMatch(/^The person pressed End link on the card\. Ended the sharing link/);
    expect(cardIn(done)).toMatchObject({ title: 'Link ended', buttons: [] });
    expect(changes(), id).toEqual([deleted(file, id)]);
    const call = h.calls.find(({ method }) => method === 'DELETE');
    expect([call?.redirect, call?.limited]).toEqual(['error', true]);
    expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_card_press', alias, outcome: 'done', approval: 'card', itemIds: [file.split('/')[1]] });
    // Everything else that opens the file is as it was.
    expect(await linksOf({ alias, file })).toHaveLength(left);
    expect((await access({ alias, file })).text).not.toContain(link);
    // Used up.
    expect((await press(keyOf(prepared), 'send')).isError).toBe(true);
    expect(changes()).toHaveLength(1);
  }
});

test('T-K10: a DELETE to any other path is refused before a request is made', async () => {
  const asked: { url: string; method: unknown; redirect: unknown }[] = [];
  const fetchStub: typeof fetch = async (url, init) => {
    asked.push({ url: String(url), method: init?.method, redirect: init?.redirect });
    return new Response(null, { status: 204 });
  };
  const graph = createGraphClient({ configured: [], fetch: fetchStub } as unknown as GraphDeps);
  const permissions = '/drives/d/items/a/permissions';
  const inOne = ['', '/', '/..', '/.', '/%2e%2e', '/%2E%2E', '/p/', '/p/..', '/p%2F..', '/p%5C..', '/..\\..', '/p?x=1', '/p#x', '/p\n', '/p/x', '/p%00'];
  for (const path of [
    ...inOne.map((end) => permissions + end),
    '',
    '/',
    '/me/drive/items/a',
    '/drives/d/items/a',
    '/drives/d/items/a/',
    '/drives/d/items/a/versions/p',
    '/drives/d/items/../permissions/p',
    '/drives/../items/a/permissions/p',
    '/drives/d/items/a:/x:/permissions/p',
    '/drives/d/root/permissions/p',
    '/me/drive/items/a/permissions/p',
    '/me/messages/a',
    '/me/events/a',
    '/shares/u!a/permission',
    `x${permissions}/p`,
    `@files.sample.test${permissions}/p`,
    `/${permissions}/p`,
  ]) {
    await expect(graph.endPermission('sample-pass', path), JSON.stringify(path)).rejects.toThrow('not a sharing link');
  }
  expect(asked).toEqual([]);
  await graph.endPermission('sample-pass', '/drives/b!d-1/items/A!1/permissions/aTow%3D%3D');
  expect(asked).toEqual([{ url: `${GRAPH}/drives/b!d-1/items/A!1/permissions/aTow%3D%3D`, method: 'DELETE', redirect: 'error' }]);
});

test('T-K10: a link that comes from a folder, one that is no link, and one that is not there are refused before a card, and the folder is named', async () => {
  const { reset, stub, linksOf, endLink, changes, access } = await connectedLinks();
  const refused = async (args: Record<string, unknown>, why: RegExp) => {
    const answer = await endLink(args);
    expect(answer, JSON.stringify(args)).toMatchObject({ isError: true });
    expect(keyOf(answer)).toBe('no-key');
    expect(ownPart(textOf(answer))).toMatch(why);
    expect(ownPart(textOf(answer))).toMatch(/Nothing was done\.$/);
    expect(changes()).toEqual([]);
    return answer;
  };
  const [any, , above] = await linksOf();
  expect(wrapped(textOf(await refused({ link: above }, /comes from a folder.*everything in it/s)))).toContain('/Above/Offers');

  // Without the path the folder is looked up. An entry that says only that it comes from somewhere is refused as well.
  for (const [entry, name] of [[from(WORK_DRIVE, 'above'), '"Above"'], [{ inheritedFrom: {} }, 'does not name']] as const) {
    stub.access.set('a', [sharingLink('link-above', entry)]);
    expect(wrapped(textOf(await refused({ link: above }, /comes from a folder/)))).toContain(name);
    expect((await access()).text).toContain(name);
  }

  // The same ID, but a person and not a link: what Claude names is looked up, and never taken as it is.
  stub.access.set('a', [{ id: 'link-any', roles: ['read'], grantedToV2: { user: { id: 'x', displayName: 'Sample' } } }]);
  await refused({ link: any }, /no sharing link/);
  for (const link of [undefined, '', 'link-any', '../x', 7, `${any}0`, 'A'.repeat(32)]) await refused({ link }, /"link" must be/);
  await refused({ link: '0'.repeat(32) }, /no sharing link/);
  reset();
  // The link of another file.
  const [other] = await linksOf({ file: IN_LIBRARY });
  await refused({ link: other }, /no sharing link/);
  for (const file of [`${OTHER_DRIVE}/x`, `${WORK_DRIVE}/missing`, `${WORK_DRIVE}/from`, `${LIBRARY}/lib-to`]) await refused({ file, link: any }, /not a file/);
  await refused({ file: 'zzmark', link: any }, /"file" must be/);
  await refused({ link: any, zzmark: 1 }, /This tool takes/);
});

test('T-K10: no answer, card, log or audit row holds the address of a link, or what stands for it', async () => {
  const logs = quiet();
  const { h, access, linksOf, endLink, show, press, open } = await connectedLinks();
  const answers: unknown[] = [(await access()).text];
  const links = await linksOf();
  expect(links).toHaveLength(3);
  for (const link of links) {
    const prepared = await endLink({ link });
    answers.push(prepared);
    if (prepared.isError) continue;
    answers.push(await show(keyOf(prepared)), (await open(prepared)).text(), await press(keyOf(prepared), 'send'));
  }
  const all = JSON.stringify([answers, auditRows(h), logs.map((log) => log.mock.calls)]);
  expect(all).not.toMatch(/zzlink|zzshare|webUrl|shareId/);
  // Microsoft's own ID of a link is not given either: on some accounts it may be part of the address.
  expect(all).not.toMatch(/link-any|link-people|link-above/);
});

test('K6-2: who can open a file is told with what each may do and until when, also on a read-only account, and nothing is changed', async () => {
  const { h, access, setReadOnly, changes, stub } = await connectedLinks();
  await setReadOnly('work', 'on');
  const { text, isError } = await access();
  expect(isError).toBe(false);
  expect(ownPart(text)).toMatch(/5 entries.*3 of them sharing links/s);
  expect(ownPart(text)).not.toMatch(/only part/);
  const lines = wrapped(text).split('\n');
  expect(lines[0]).toContain('a.pdf');
  expect(lines.slice(1)).toEqual([
    expect.stringMatching(/^1\. "Sample Person" · may do everything, as its owner · no end date · set on this file$/),
    expect.stringMatching(/^2\. "Sample Person" · may change it · no end date · set on this file$/),
    expect.stringMatching(/^3\. Sharing link for anyone who has it · may view it · needs a password · ends 2027-01-31 10:30 UTC · set on this file · Link ID: [\da-f]{32}$/),
    expect.stringMatching(/^4\. Sharing link for these people: "First Person \(p0@sample\.test\)", "Second Person \(p1@sample\.test\)" · may change it · no end date · set on this file · Link ID: [\da-f]{32}$/),
    expect.stringMatching(/^5\. Sharing link for everyone in the organization who has it · may view it · no end date · comes from the folder "\/Above\/Offers" · Link ID: [\da-f]{32}$/),
  ]);
  expect(changes()).toEqual([]);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_file_access', alias: 'work', outcome: 'done', itemIds: ['a'] });

  // A file that is not in the own OneDrive is somebody else's.
  const library = await access({ file: IN_LIBRARY });
  expect(ownPart(library.text)).toMatch(/1 entry.*Microsoft may show only part/s);
  expect(wrapped(library.text)).toContain('no end date');
  // What Microsoft does not say clearly is not made to look safe.
  stub.access.set('a', [{ id: 'odd', roles: ['sp.full control'], link: { webUrl: 'https://sample.sharepoint.com/zzlink' }, expirationDateTime: 'soon' }]);
  expect(wrapped((await access()).text)).toMatch(/Sharing link, and Microsoft does not say for whom · has the right "sp\.full control" · its end date is not clear/);
  stub.access.set('a', []);
  expect((await access()).text).toMatch(/lists nobody/);
});

test('K6-2: a list that Microsoft gives in part says so, and what is not a file for the account is refused', async () => {
  const { h, access, stub, asked } = await connectedLinks();
  stub.perPage = 1;
  stub.access.set('a', Array.from({ length: 60 }, (_, index) => sharingLink(`many-${index}`)));
  expect(ownPart((await access()).text)).toMatch(/has more of them than the connector reads/);
  stub.perPage = 200;
  stub.known.push(item(OTHER_DRIVE, 'foreign', 'foreign.pdf'), folder(WORK_DRIVE, 'notebook', 'n', { package: { type: 'oneNote' } }));
  for (const file of [`${OTHER_DRIVE}/foreign`, `${WORK_DRIVE}/notebook`, `${WORK_DRIVE}/from`, `${WORK_DRIVE}/missing`]) {
    expect(await access({ file }), file).toEqual({ isError: true, text: expect.stringMatching(/not a file.*Nothing was done\.$/s) });
  }
  // On personal nothing is asked of another place.
  h.calls.length = 0;
  expect((await access({ alias: 'personal', file: IN_LIBRARY })).isError).toBe(true);
  expect(asked()).toEqual(['GET /me/drive']);
  for (const args of [{ file: undefined }, { file: 'zz' }, { zz: 1 }]) expect((await access(args)).text).toMatch(/Nothing was done\.$/);
  quiet();
  stub.instead = (_, path) => (path.endsWith('/permissions') ? new Response('zzmicrosoft', { status: 500 }) : undefined);
  expect(await access()).toEqual({ isError: true, text: expect.stringMatching(/^Microsoft did not .*Nothing was changed\.$/s) });
});

test('K6-3: the card names the account, the file and the link, and its buttons say what they do', async () => {
  const { linksOf, endLink, open, changes } = await connectedLinks();
  const [any, people] = await linksOf();
  const card = await open(await endLink({ link: any }));
  const shown = ['End this sharing link?', 'sample work sign-in name (work)', 'a.pdf', 'OneDrive: /from', 'anyone who has it', 'may view it', 'ends 2027-01-31 10:30 UTC', 'Nobody can open the file with this link any more'];
  for (const words of shown) expect(card.text()).toContain(words);
  expect(card.live().filter((label) => label !== 'Open')).toEqual(['End link', "Don't"]);
  expect(card.text()).not.toMatch(/\bsen[dt]\b|draft|discard|Subject/i);
  await card.press("Don't");
  expect(card.text()).toContain('Link not ended');
  expect(changes()).toEqual([]);
  const second = await open(await endLink({ link: people }));
  expect(second.text()).toContain('"First Person (p0@sample.test)"');
  await second.press('End link');
  expect(second.text()).toContain('Link ended');
  expect(changes()).toEqual([deleted(FILE, 'link-people')]);
});

test('K6-3: nothing is ended when anything that the card showed is different at the press, without a card, or on a read-only account', async () => {
  quiet();
  const { reset, linksOf, endLink, press, changes, stub, itemOf, setReadOnly } = await connectedLinks();
  const listed = () => stub.access.get('a') as Item[];
  const theLink = () => listed().find(({ id }) => id === 'link-any') as Item;
  const CHANGED: Record<string, () => unknown> = {
    'the version of the file': () => Object.assign(itemOf('a'), { eTag: '"another"' }),
    'the name of the file': () => Object.assign(itemOf('a'), { name: 'other.pdf' }),
    'what the link allows': () => Object.assign(theLink(), { roles: ['write'] }),
    'when the link ends': () => Object.assign(theLink(), { expirationDateTime: '2028-01-31T10:30:00Z' }),
    'whom the link is for': () => Object.assign(theLink().link as Item, { scope: 'organization' }),
    'the link, which comes from a folder now': () => Object.assign(theLink(), from(WORK_DRIVE, 'above')),
    'the link, which is gone': () => stub.access.set('a', listed().filter(({ id }) => id !== 'link-any')),
    'the read-only switch': () => setReadOnly('work', 'on'),
  };
  for (const [what, change] of Object.entries(CHANGED)) {
    reset();
    const [link] = await linksOf();
    const key = keyOf(await endLink({ link }));
    expect(key, what).toMatch(/^[\w-]{43}$/);
    await change();
    const answer = await press(key, 'send');
    expect(answer, what).toMatchObject({ isError: true, structuredContent: { card: { title: 'Link not ended', buttons: [] } } });
    expect(changes(), what).toEqual([]);
  }
  expect(textOf(await endLink({ link: '0'.repeat(32) }))).toContain('read-only');
  await setReadOnly('work', 'off');
  reset();
  const [link] = await linksOf();
  // An app without the card gets the page, and nothing is ended before a press there.
  for (const capabilities of [{}, FORM_AND_LINK]) expect(textOf(await endLink({ link }, capabilities))).toContain('/approvals/');
  expect(changes()).toEqual([]);
});

test('K6-3: a refusal of Microsoft is certain, and no clear answer is not', async () => {
  quiet();
  const { reset, linksOf, endLink, press, stub } = await connectedLinks();
  for (const [status, words, title] of [
    [403, /Microsoft refused.*Nothing was changed/s, 'Link not ended'],
    [404, /Microsoft refused.*Nothing was changed/s, 'Link not ended'],
    [500, /did not say whether.*cec_file_access/s, 'Not finished'],
    [408, /did not say whether.*cec_file_access/s, 'Not finished'],
  ] as const) {
    reset();
    const [link] = await linksOf();
    const key = keyOf(await endLink({ link }));
    stub.instead = ({ method }) => (method === 'DELETE' ? new Response('zzmicrosoft', { status }) : undefined);
    const answer = await press(key, 'send');
    expect(textOf(answer), String(status)).toMatch(words);
    expect(textOf(answer)).not.toContain('zzmicrosoft');
    expect(cardIn(answer)?.title, String(status)).toBe(title);
  }
});

test('OI-65: the entry for those who have access already, and the own access of the owner, are not called sharing links and cannot be ended', async () => {
  const { reset, stub, access, endLink, linksOf, changes } = await connectedLinks();
  for (const [alias, file, entry, words] of [
    ['work', FILE, forThoseWithAccess(), /1\. Not a sharing link: it opens the file only for people who can open it already/],
    ['personal', `${PERSONAL_DRIVE}/b`, linkOfOwner(), /1\. The owner of the OneDrive · may do everything, as its owner/],
  ] as const) {
    reset(alias);
    stub.access.set(String(file.split('/')[1]), [entry]);
    const { text } = await access({ alias, file });
    expect(ownPart(text)).toContain('0 of them sharing links');
    expect(wrapped(text)).toMatch(words);
    expect(text).not.toMatch(/Link ID|zzlink/);
  }
  reset('work');
  // Shared, the same entry is a link, with the ID that it would have had before.
  stub.access.set('a', [owner(WORK_DRIVE), forThoseWithAccess({ scope: 'organization' })]);
  const [link] = await linksOf();
  expect(keyOf(await endLink({ link }))).not.toBe('no-key');
  stub.access.set('a', [owner(WORK_DRIVE), forThoseWithAccess()]);
  const answer = await endLink({ link });
  expect(answer).toMatchObject({ isError: true });
  expect(textOf(answer)).toMatch(/no sharing link/);
  expect(changes()).toEqual([]);
});

test('OI-65: a link at a file that has the list of its folder is told as one from the folder, and is refused', async () => {
  const { stub, access, endLink, linksOf, changes } = await connectedLinks();
  const link = forThoseWithAccess({ scope: 'organization' });
  for (const [file, first] of [
    [FILE, owner(WORK_DRIVE, { inheritedFrom: {} })],
    [IN_LIBRARY, opener('somebody', 'write', { inheritedFrom: { driveId: LIBRARY } })],
  ] as const) {
    stub.access.set(String(file.split('/')[1]), [first, link]);
    expect(wrapped((await access({ file })).text)).toMatch(/2\. Sharing link for everyone in the organization who has it .* comes from a folder above the file, which Microsoft does not name · Link ID/);
    const [id] = await linksOf({ file });
    const answer = await endLink({ file, link: id });
    expect(answer).toMatchObject({ isError: true });
    expect(ownPart(textOf(answer))).toMatch(/comes from a folder/);
  }
  expect(changes()).toEqual([]);
});
