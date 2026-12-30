import type { HarnessOptions } from './helpers.js';
import { callCard } from './sample-card.js';
import { folder, WORK_DRIVE, LIBRARY, opener, owner, PERSONAL_DRIVE, sharingLink } from './sample-finding.js';
import { connectedSharing } from './sample-sharing.js';

/** What a list of who can open something says of the folder that an entry comes from. */
export const from = (drive: string, id: string, path?: string) => ({
  inheritedFrom: { driveId: drive, id, ...(path === undefined ? {} : { path: `/drives/${drive}/root:${path}` }) },
});

export const IN_LIBRARY = `${LIBRARY}/lib-a`;

/**
 * For who can open a file, and ending a link. On work `a.pdf` has the owner, a person, a link for anyone that ends, one for
 * two people, and one that comes from its folder. `lib a.pdf` in the library and `b.pdf` have one link each.
 */
export async function connectedLinks(options: HarnessOptions = {}) {
  const sharing = await connectedSharing(options);
  const { h, token, stub, tool } = sharing;
  const people = ['First Person', 'Second Person'].map((displayName, index) => ({ user: { id: `p${index}`, displayName, email: `p${index}@sample.test` } }));
  const reset = (alias: 'work' | 'personal' = 'work') => {
    sharing.reset(alias);
    stub.known.push(folder(alias === 'work' ? WORK_DRIVE : PERSONAL_DRIVE, 'above', 'Above'));
    stub.access.set('a', [
      owner(WORK_DRIVE),
      opener('somebody', 'write'),
      sharingLink('link-any', { expirationDateTime: '2027-01-31T10:30:00Z', hasPassword: true }),
      sharingLink('link-people', { roles: ['write'], grantedToIdentitiesV2: people }, { type: 'edit', scope: 'users' }),
      sharingLink('link-above', from(WORK_DRIVE, 'above', '/Above/Offers'), { scope: 'organization' }),
    ]);
    stub.access.set('lib-a', [sharingLink('link-lib', { expirationDateTime: '0001-01-01T00:00:00Z' })]);
    stub.access.set('b', [sharingLink('link-b')]);
    h.calls.length = 0;
    h.vaultCalls.length = 0;
  };
  reset();
  const access = (args: Record<string, unknown> = {}) => tool('cec_file_access', { alias: 'work', file: `${WORK_DRIVE}/a`, ...args });
  const endLink = (args: Record<string, unknown> = {}, capabilities?: object) =>
    callCard(h, token, 'cec_end_link', { alias: 'work', file: `${WORK_DRIVE}/a`, ...args }, capabilities);
  /** The IDs of the links of a file in the order of the list, as Claude is given them. */
  const linksOf = async (args: Record<string, unknown> = {}) => [...(await access(args)).text.matchAll(/Link ID: (\w+)/g)].map(([, id]) => String(id));
  return { ...sharing, reset, access, endLink, linksOf };
}
