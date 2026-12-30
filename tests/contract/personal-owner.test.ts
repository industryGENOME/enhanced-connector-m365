import { randomUUID } from 'node:crypto';
import { afterEach, expect, test, vi } from 'vitest';
import { callCard, keyOf, textOf } from '../sample-card.js';
import { folder, item, linkOfOwner, PERSONAL_DRIVE, ROOT, sharingLink, type Item } from '../sample-finding.js';
import { from } from '../sample-links.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { connectedSaving, sendPiece } from '../sample-saving.js';

afterEach(() => vi.restoreAllMocks());

const ADDRESS = 'owner@sample.test';
const small = Buffer.from('sample content from Claude');
const TO = `${PERSONAL_DRIVE}/to`;

/** The owner of a personal OneDrive exactly as the app's log of 2026-12-27, 22:04 UTC shows it. */
const seen = (fields: Item = {}): Item =>
  linkOfOwner({
    grantedToV2: { siteUser: { displayName: 'Sample Person', email: ADDRESS, id: '4', loginName: 'i:0h.f|membership|sample@live.com' } },
    grantedTo: { user: { displayName: 'Sample Person', email: ADDRESS, id: '4' } },
    ...fields,
  });

/** Every list of the personal account has that entry, and the OneDrive names its owner or does not. */
async function connectedPersonal(owner: object | undefined) {
  const saving = await connectedSaving({ personalName: ADDRESS });
  saving.reset('personal');
  const { stub } = saving;
  const drive = PERSONAL_DRIVE;
  const inFrom = { parentReference: { driveId: drive, driveType: 'personal', id: 'from', path: `/drives/${drive}/root:/From` } };
  const inTop = { parentReference: { driveId: drive, driveType: 'personal', id: ROOT, path: `/drives/${drive}/root:` } };
  stub.known = [folder(drive, 'from', 'From'), folder(drive, 'to', 'To')];
  stub.children = new Map<string, Item[]>([
    ['from', [item(drive, 'a', 'a.pdf', inFrom), item(drive, 'b', 'b.pdf', inFrom)]],
    ['top', [item(drive, 'c', 'c.pdf', inTop)]],
    ['to', []],
  ]);
  const lists = (entries: Item[]) => {
    for (const id of ['from', 'to', 'a', 'b', 'c']) stub.access.set(id, entries);
    // At the top there is no link.
    stub.access.set(ROOT, entries.map((each) => ({ ...each, link: undefined })));
  };
  lists([seen()]);
  stub.instead = ({ method }, path) => (method === 'GET' && path === '/me/drive' ? Response.json({ id: drive, ...(owner ? { owner } : {}) }) : undefined);
  const names = (id: string) => (stub.children.get(id) ?? []).map(({ name }) => name);
  return { ...saving, lists, names };
}

const OWNERS = { 'by an ID of another form': { user: { id: 'zz-other-form' } }, 'without an ID': { user: { displayName: 'Sample Person' } }, 'not at all': undefined };

for (const [how, owner] of Object.entries(OWNERS)) {
  test(`OI-64: on personal the whole way works with the entry that Microsoft gives, where the OneDrive names its owner ${how}`, async () => {
    const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
    vi.spyOn(console, 'log').mockImplementation(() => undefined);
    const { h, stub, addressFor, outcome, names, tool } = await connectedPersonal(owner);
    // Saving looks at the folder when it is asked for, and again right before Microsoft gets the file.
    for (const [into, name] of [[TO, 'in a folder.bin'], ['top', 'at the top.bin']] as const) {
      const { address, job, text } = await addressFor(small, { alias: 'personal', folder: into, name });
      expect(address, text).not.toBe('no-address');
      expect((await sendPiece(h, address, 0, small)).status).toBe(200);
      expect(ownPart(await outcome(job, 'personal'))).toContain('The file is saved');
    }
    expect(names('to')).toEqual(['in a folder.bin']);
    expect(names('top')).toContain('at the top.bin');

    // Copies and moves, into the folder, out of it and from the top.
    const direct = async (name: string, file: string, folderId: string) => {
      const { isError, text } = await tool(name, { alias: 'personal', files: [`${PERSONAL_DRIVE}/${file}`], folder: folderId });
      expect(isError, `${name} ${file}: ${text}`).toBe(false);
      stub.finishCopies();
    };
    await direct('cec_copy_files', 'a', TO);
    await direct('cec_move_files', 'b', TO);
    await direct('cec_move_files', 'c', TO);
    await direct('cec_move_files', 'b', 'top');
    await direct('cec_copy_files', 'a', 'top');
    expect(names('to')).toEqual(['in a folder.bin', 'a.pdf', 'c.pdf']);
    expect(names('from')).toEqual(['a.pdf']);
    expect(names('top')).toEqual(expect.arrayContaining(['b.pdf', 'a.pdf']));
    expect(errors).not.toHaveBeenCalled();
  });

  test(`OI-65: on personal that entry is the owner and no sharing link, and cannot be ended, where the OneDrive names its owner ${how}`, async () => {
    const { h, token, tool, changes } = await connectedPersonal(owner);
    const file = `${PERSONAL_DRIVE}/a`;
    const { text } = await tool('cec_file_access', { alias: 'personal', file });
    expect(ownPart(text)).toContain('0 of them sharing links');
    expect(wrapped(text)).toMatch(/1\. The owner of the OneDrive · may do everything, as its owner/);
    expect(text).not.toMatch(/Link ID|zz/);
    for (const link of ['0'.repeat(32), randomUUID().replaceAll('-', '')]) {
      const answer = await callCard(h, token, 'cec_end_link', { alias: 'personal', file, link });
      expect(answer).toMatchObject({ isError: true });
      expect(keyOf(answer)).toBe('no-key');
      expect(textOf(answer)).toMatch(/no sharing link/);
    }
    expect(changes()).toEqual([]);
  });
}

test('OI-64: on personal a folder with a link for others next to that entry, in any form, is refused on the whole way', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const { lists, addressFor, tool, changes, names } = await connectedPersonal(undefined);
  const link = (fields: Item, scope?: string): Item => ({ id: 'shared', roles: ['read'], shareId: 'u!zz', link: { webUrl: 'https://1drv.ms/zz', ...(scope ? { scope, type: 'view' } : {}) }, ...fields });
  for (const [what, others] of Object.entries({
    'for anyone': [seen(), link({}, 'anonymous')],
    'without a scope': [seen(), link({})],
    'without a scope, for changing': [seen(), link({ roles: ['write'] })],
    'that names the owner as who made it': [seen(), link({ grantedTo: seen().grantedTo })],
    'in one with the entry of the owner': [seen({ link: { scope: 'anonymous', type: 'view', webUrl: 'https://1drv.ms/zz' } })],
    'in one with the entry of the owner, as a right': [seen({ roles: ['owner', 'read'] })],
    'for a person': [seen(), { id: 'p', roles: ['read'], grantedToV2: { siteUser: { id: '9', email: 'somebody@sample.test' } }, grantedTo: { user: { id: '9', email: 'somebody@sample.test' } } }],
    'for a person, who is only invited': [seen(), link({ invitation: { email: 'somebody@sample.test' } })],
  })) {
    lists(others);
    expect((await addressFor(small, { alias: 'personal', folder: TO })).text, what).toMatch(/Others can open this folder/);
    for (const name of ['cec_copy_files', 'cec_move_files']) {
      const { isError, text } = await tool(name, { alias: 'personal', files: [`${PERSONAL_DRIVE}/a`], folder: TO });
      expect({ isError, text }, `${what} ${name}`).toEqual({ isError: true, text: expect.stringMatching(/Others can open this folder/) });
    }
  }
  expect(changes()).toEqual([]);
  expect(names('to')).toEqual([]);
});

/**
 * The live test of 2026-12-27, about 22:21 UTC: a link for anyone on a folder of a personal OneDrive, and one on a file in
 * it. What the tools said of each entry is known, and that no entry was unclear. The fields themselves were not seen.
 */
test('OI-64, OI-65: on personal real links stand next to the owner: the folder is refused, and only the link of the file itself can be ended', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const { h, token, stub, tool, addressFor, changes, press, names } = await connectedPersonal(undefined);
  const may = { roles: ['write'] };
  const ofFolder = sharingLink('link-folder', may, { type: 'edit' });
  stub.access.set('from', [ofFolder, seen()]);
  stub.access.set('a', [sharingLink('link-file', may, { type: 'edit' }), { ...ofFolder, ...from(PERSONAL_DRIVE, 'from', '/From') }, seen()]);
  const file = `${PERSONAL_DRIVE}/a`;
  const FROM = `${PERSONAL_DRIVE}/from`;

  // Nothing goes into the shared folder or out of it.
  expect((await addressFor(small, { alias: 'personal', folder: FROM })).text).toMatch(/Others can open this folder/);
  const refused = [
    await tool('cec_copy_files', { alias: 'personal', files: [`${PERSONAL_DRIVE}/c`], folder: FROM }),
    await tool('cec_move_files', { alias: 'personal', files: [`${PERSONAL_DRIVE}/c`], folder: FROM }),
    await tool('cec_move_files', { alias: 'personal', files: [file], folder: TO }),
  ];
  expect(refused.map(({ isError }) => isError)).toEqual([true, true, true]);
  expect(refused[0]?.text).toMatch(/Others can open this folder/);
  expect(refused[1]?.text).toMatch(/Others can open this folder/);
  expect(refused[2]?.text).toMatch(/moved out of a folder that others can open/);
  expect(changes()).toEqual([]);
  expect(names('from')).toEqual(['a.pdf', 'b.pdf']);

  const access = async () => (await tool('cec_file_access', { alias: 'personal', file })).text;
  const text = await access();
  expect(ownPart(text)).toContain('Microsoft lists 3 entries of who can open this file, 2 of them sharing links.');
  expect(wrapped(text)).toMatch(/1\. Sharing link for anyone.* may change it .* set on this file · Link ID: \w+\n2\. Sharing link for anyone.* may change it .* comes from the folder "\/From" · Link ID: \w+\n3\. The owner of the OneDrive [^\n]* set on this file$/m);

  const [ofFile, ofTheFolder] = [...text.matchAll(/Link ID: (\w+)/g)].map(([, id]) => id);
  const end = (link: unknown) => callCard(h, token, 'cec_end_link', { alias: 'personal', file, link });
  const above = await end(ofTheFolder);
  expect(above).toMatchObject({ isError: true });
  expect(textOf(above)).toMatch(/comes from a folder/);
  expect(keyOf(above)).toBe('no-key');
  const done = await press(keyOf(await end(ofFile)), 'send');
  expect(done.isError, textOf(done)).toBeUndefined();
  expect(changes()).toEqual([`DELETE /drives/${PERSONAL_DRIVE}/items/a/permissions/link-file`]);
  expect(ownPart(await access())).toContain('2 entries of who can open this file, 1 of them sharing links');
  // All of it was clear, so the log says nothing, as in the live test.
  expect(errors).not.toHaveBeenCalled();
});
