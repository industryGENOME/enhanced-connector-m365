import { afterEach, expect, test, vi } from 'vitest';
import type { LinkedAccount } from '../../src/accounts/store.js';
import type { GraphClient } from '../../src/microsoft/graph.js';
import { accessOf, ownerOf } from '../../src/microsoft/who-can-open.js';
import { PERSONAL_OBJECT_ID, PERSONAL_TENANT } from '../helpers.js';
import type { Item } from '../sample-finding.js';

afterEach(() => vi.restoreAllMocks());

const ADDRESS = 'owner@sample.test';
const SHORT_ID = '5555555555555555';
const PERSONAL: LinkedAccount = { alias: 'personal', type: 'personal', identity: `${PERSONAL_TENANT}.${PERSONAL_OBJECT_ID}`, signInName: ADDRESS, readOnly: false, secretName: 'sample' };
const WORK: LinkedAccount = { ...PERSONAL, alias: 'work', type: 'work', identity: 'sample-tenant.sample-object' };

const OWNER_ID = 'sample-owner';
async function isPrivate(entries: Item[], account = PERSONAL, ownerId: string | undefined = OWNER_ID): Promise<boolean> {
  const graph = { request: async () => Response.json({ value: entries }) } as unknown as GraphClient;
  return (await accessOf(graph, 'sample-pass', { drive: 'd', id: 'i' }, ownerOf(account, ownerId))).isPrivate;
}

/** The entry as the app's log of 2026-12-27 shows it. The log names the fields and not what is in them. */
const entry = (user: Item = {}, siteUser: Item = {}, fields: Item = {}): Item => ({
  id: 'p',
  shareId: 'u!zz',
  roles: ['owner'],
  grantedToV2: { siteUser: { displayName: 'Sample Person', email: ADDRESS, id: '4', loginName: 'i:0h.f|membership|sample@live.com', ...siteUser } },
  grantedTo: { user: { displayName: 'Sample Person', email: ADDRESS, id: 'sample-owner', ...user } },
  link: { webUrl: 'https://1drv.ms/zz' },
  ...fields,
});

test('OI-64: the owner of a personal OneDrive is known in each form that Microsoft may give, with a link and, at the top, without one', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  for (const [what, each] of Object.entries({
    'the ID that the OneDrive gives': entry(),
    'the short ID of the account': entry({ id: SHORT_ID }),
    'the object ID of the account': entry({ id: PERSONAL_OBJECT_ID.toUpperCase() }),
    'its address as the ID': entry({ id: ADDRESS }),
    'a number of the site, with its address': entry({ id: '4', email: ADDRESS.toUpperCase() }),
    'no ID, with its address': entry({ id: undefined }),
    'another address of the owner, next to the known ID': entry({ email: 'other@sample.test' }, { email: 'other@sample.test' }),
    'empty parts': entry({}, {}, { grantedTo: { user: { id: 'sample-owner' }, application: {}, device: {} } }),
  })) {
    expect(await isPrivate([each]), what).toBe(true);
    expect(await isPrivate([{ ...each, link: undefined }]), `${what}, at the top`).toBe(true);
  }
  expect(errors).not.toHaveBeenCalled();
});

test('OI-64: whatever could be somebody else is refused on a personal account', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const other = 'somebody@sample.test';
  for (const [what, each] of Object.entries({
    'another short ID with the same address': entry({ id: '1234567890abcdef' }),
    'another GUID with the same address': entry({ id: '77777777-7777-4777-8777-777777777777' }),
    'an ID of an unknown form': entry({ id: 'zz-unknown' }),
    'another address as the ID': entry({ id: other }),
    'another address': entry({ id: '4', email: other }, { email: other }),
    'the same name alone': entry({ id: undefined, email: undefined }, { email: undefined }),
    'another person as the site knows them': entry({}, { email: other }),
    'a site person without an address': entry({}, { email: undefined }),
    'another person next to the owner': entry({}, {}, { grantedToIdentitiesV2: [{ user: { id: 'x', email: other } }] }),
    'a group': entry({}, {}, { grantedToV2: { siteGroup: { id: '4', displayName: 'Sample', email: ADDRESS } } }),
    'only the address, but another right': entry({ id: '4' }, {}, { roles: ['write'] }),
    'only the address, and one more right': entry({ id: '4' }, {}, { roles: ['owner', 'write'] }),
    'a link for anyone': entry({}, {}, { link: { scope: 'anonymous', webUrl: 'https://1drv.ms/zz' } }),
    'an invitation': entry({}, {}, { invitation: { email: other } }),
    'nothing in either': entry({}, {}, { grantedToV2: {}, grantedTo: {} }),
  })) {
    expect(await isPrivate([each]), what).toBe(false);
    expect(await isPrivate([entry(), each]), `${what}, next to the owner`).toBe(false);
  }
  // Without the owner of the OneDrive, or an address of the account, there is less to know them by.
  expect(await isPrivate([entry()], PERSONAL, '')).toBe(false);
  expect(await isPrivate([entry({ id: '4' })], { ...PERSONAL, signInName: 'personal' })).toBe(false);
});

test('OI-64: on a work account the address and the forms of a personal ID prove nothing', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  for (const user of [{ id: '4' }, { id: SHORT_ID }, { id: ADDRESS }, {}]) {
    expect(await isPrivate([entry(user)], WORK)).toBe(false);
    expect(await isPrivate([{ ...entry(user), link: undefined }], WORK)).toBe(false);
  }
});

test('OI-64: the log says of which form an ID is that is not known, and never what it is', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  await isPrivate([entry({ id: '1234567890abcdef' }, { email: 'zz@sample.test' })]);
  await isPrivate([entry({ id: 'i:0h.f|membership|zz' }, { id: undefined })]);
  expect(errors.mock.calls.flat()).toEqual([
    expect.stringContaining("(siteUser ID a number, email another address; user ID another personal ID, email the account's address)"),
    expect.stringContaining("(siteUser ID none, email the account's address; user ID a login name, email the account's address)"),
  ]);
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/zz|sample|1234567890|Person/);
});

/** What the log of 2026-12-27, 22:04 UTC shows: a number of the site in both places, each next to the address of the account. */
const seen = (fields: Item = {}, v2: Item = {}): Item =>
  entry({ id: '4' }, {}, { grantedToV2: { siteUser: { displayName: 'Sample Person', email: ADDRESS, id: '4', loginName: 'i:0h.f|membership|sample@live.com' }, ...v2 }, ...fields });
const NO_OWNER_ID = { ...ownerOf(PERSONAL, undefined) };

/** The same, for what the OneDrive says of its owner. */
async function isPrivateFor(entries: Item[], owner = NO_OWNER_ID): Promise<boolean> {
  const graph = { request: async () => Response.json({ value: entries }) } as unknown as GraphClient;
  return (await accessOf(graph, 'sample-pass', { drive: 'd', id: 'i' }, owner)).isPrivate;
}

test('OI-64: the entry that the log shows is the owner, whatever of it the log did not show', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  for (const [what, each] of Object.entries({
    'as it is': seen(),
    'with a right that has a name of SharePoint': seen({ roles: ['owner', 'sp.full control'] }),
    'with a note of the kind of an identity': seen({}, { 'siteUser@odata.type': '#sample' }),
    'with other numbers': seen({ grantedTo: { user: { id: '7', email: ADDRESS } } }),
  })) {
    for (const shape of [each, { ...each, link: undefined }]) {
      expect(await isPrivateFor([shape], ownerOf(PERSONAL, OWNER_ID)), what).toBe(true);
      expect(await isPrivateFor([shape]), `${what}, and the OneDrive does not name its owner`).toBe(true);
    }
  }
  expect(errors).not.toHaveBeenCalled();
});

test('OI-64: with an owner that the OneDrive does not name, all else is refused as before', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  for (const [what, each] of Object.entries({
    'the right of a link next to the one of the owner': seen({ roles: ['owner', 'write'] }),
    'the same for reading': seen({ roles: ['owner', 'read'] }),
    'no right': seen({ roles: [] }),
    'a link for anyone': seen({ link: { scope: 'anonymous' } }),
    'a link for people': seen({ link: { scope: 'users' } }),
    'nobody named': seen({ grantedToV2: undefined, grantedTo: undefined }),
    'another address in one place': seen({ grantedTo: { user: { id: '4', email: 'somebody@sample.test' } } }),
    'no address in one place': seen({ grantedTo: { user: { id: '4' } } }),
    'another person besides': seen({}, { user: { id: '1234567890abcdef', email: ADDRESS } }),
  })) {
    expect(await isPrivateFor([each]), what).toBe(false);
    expect(await isPrivateFor([seen(), each]), `${what}, next to the owner`).toBe(false);
  }
  expect(await isPrivateFor([seen()], ownerOf({ ...PERSONAL, signInName: 'personal' }, undefined))).toBe(false);
  expect(await isPrivateFor([seen()], ownerOf(WORK, undefined))).toBe(false);
});

test('OI-64: every refusal on a personal account says in the log why, also for what is left out of it', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  await isPrivateFor([seen({ roles: ['owner', 'write', 'zz odd'] })]);
  await isPrivateFor([seen({}, { 'zz odd': { id: 'zz' } })]);
  await isPrivateFor([{ ...seen({ roles: ['read'] }), link: undefined }]);
  expect(errors.mock.calls.flat()).toEqual([
    expect.stringMatching(/refused because it does not give the right of an owner alone, roles owner write 1 not shown, .*the OneDrive does not name its owner/),
    expect.stringMatching(/refused because whom it names is not shown to be the owner, .*a part not shown ID an unknown form of 2 characters.*grantedToV2\(siteUser\(.*\) 1 not shown\)/),
    expect.stringMatching(/refused because it does not give the right of an owner alone, roles read/),
  ]);
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/zz|sample|Person/);
});
