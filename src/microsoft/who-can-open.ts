import type { LinkedAccount } from '../accounts/store.js';
import { drivePath, isSameId, listItems, type Entry, type ItemId } from './drive.js';
import { reasonOf, type GraphClient } from './graph.js';

const isGiven = (value: unknown) => (Array.isArray(value) ? value.length > 0 : value !== undefined && value !== null);

/** The scopes of a link that lets other people in. */
const SHARED_WITH: unknown[] = ['anonymous', 'organization', 'users'];
const scopeOf = ({ link }: Entry) => ((link ?? {}) as Entry).scope;

/** Everybody that an entry of Microsoft's list names. `grantedTo` and `grantedToIdentities` are the older forms of the same. */
const namedIn = ({ grantedToV2, grantedTo, grantedToIdentitiesV2, grantedToIdentities }: Entry) =>
  [grantedToV2, grantedTo, grantedToIdentitiesV2, grantedToIdentities].flat().filter(isGiven) as Entry[];

/** Whose OneDrive it is: what Microsoft gives of the owner, and what the sign-in of the account gave. */
export interface Owner {
  ownerId: string | undefined;
  isPersonal: boolean;
  /** Other forms of the same ID, for a personal account. */
  otherIds: readonly string[];
  /** The address that the account signs in with, for a personal account. No two accounts have the same. */
  address: string | undefined;
}

export function ownerOf({ type, identity, signInName }: LinkedAccount, ownerId: string | undefined): Owner {
  if (type === 'work') return { ownerId, isPersonal: false, otherIds: [], address: undefined };
  // `<tenant ID>.<object ID>`. The object ID of a personal account is zeros and then the ID that OneDrive has for it.
  const objectId = identity.slice(identity.indexOf('.') + 1);
  const short = /^0{8}-0{4}-0{4}-([\da-f]{4})-([\da-f]{12})$/i.exec(objectId)?.slice(1).join('');
  return { ownerId, isPersonal: true, otherIds: short ? [objectId, short, short.replace(/^0+/, '')] : [], address: signInName.includes('@') ? signInName : undefined };
}

/** The parts of an identity that name somebody. Microsoft may put empty ones next to them, and notes with `@` in their name. */
const partsOf = (who: Entry) => Object.entries(who).filter(([kind, part]) => !kind.includes('@') && isGiven(part) && !(typeof part === 'object' && Object.keys(part as Entry).length === 0));
const isKnownId = (id: unknown, { ownerId, otherIds }: Owner) => [ownerId, ...otherIds].some((known) => isSameId(id, known));
const isSiteNumber = (id: unknown) => typeof id === 'string' && /^\d{1,9}$/.test(id);

function isOwner(who: Entry, owner: Owner): boolean {
  // `siteUser` is the same person, as SharePoint knows them.
  return partsOf(who).every(([kind]) => kind === 'user' || kind === 'siteUser') && isKnownId((who.user as Entry | undefined)?.id, owner);
}

/**
 * Whether all that an entry of a personal account names is the owner. There Microsoft names the same person as `user` in
 * one place and as `siteUser` alone in another, with an ID of SharePoint (live test of 2026-12-27). So each must be the
 * owner by an ID that is known, or by an address: the one of the account, or the one that Microsoft gives next to the known
 * ID in the same entry. A name is never looked at, and an ID that is not known and could be somebody else's is refused,
 * whatever the address says.
 */
function isOwnerThroughout(permission: Entry, owner: Owner): boolean {
  const named = namedIn(permission);
  const known = named.map(({ user }) => (user ?? {}) as Entry).filter(({ id }) => isKnownId(id, owner));
  const addresses = [owner.address, ...known.map(({ email }) => email)].filter((each) => typeof each === 'string' && each.includes('@'));
  const isAddress = (value: unknown) => addresses.some((each) => isSameId(value, each));
  return named.every((who) => {
    const parts = partsOf(who);
    return (
      parts.length > 0 &&
      parts.every(([kind, part]) => {
        const { id, email } = part as Entry;
        // The number that a site has for a person says nothing of who it is.
        if (kind === 'siteUser') return isAddress(email);
        return kind === 'user' && (isKnownId(id, owner) || isAddress(id) || (isAddress(email) && (id === undefined || isSiteNumber(id))));
      })
    );
  });
}

/**
 * Whether this entry is the link that a work account has for every file and folder, also for one that is not shared. It
 * opens it for people who can open it already. Once the item is shared, the same entry has another scope, with the same ID
 * and address, so the scope alone tells (live test of 2026-12-27).
 */
export const letsNobodyIn = (permission: Entry) => scopeOf(permission) === 'existingAccess' && !isGiven(permission.invitation) && namedIn(permission).length === 0;

/**
 * Why an entry of Microsoft's list is not taken for the owner alone: with none of these, nothing in it could stand for
 * somebody else. The same words go to the app's log, so that it always tells what refused an entry.
 *
 * On a personal account Microsoft lists the owner's own access as a link (live test of 2026-12-27). A link that somebody is
 * given has another role, or a scope that says for whom.
 */
function doubtsOf(permission: Entry, owner: Owner): string[] {
  const { link, invitation, roles, grantedToIdentitiesV2, grantedToIdentities } = permission;
  const { isPersonal, ownerId } = owner;
  const named = namedIn(permission);
  const rights: unknown[] = Array.isArray(roles) ? roles : [];
  // SharePoint's own names of rights may stand next to it. Another right could be that of a link for others.
  const isOwnerRight = rights.includes('owner') && rights.every((right) => right === 'owner' || (named.length > 0 && typeof right === 'string' && right.startsWith('sp.')));
  const isLink = isGiven(link);
  const areKnown = named.every((who) => isOwner(who, owner));
  return [
    isLink && !isPersonal && 'it is a link',
    isLink && SHARED_WITH.includes(scopeOf(permission)) && 'the link lets others in',
    isGiven(invitation) && 'it is an invitation',
    !isLink && (isGiven(grantedToIdentitiesV2) || isGiven(grantedToIdentities)) && 'it names the people of a link',
    (isLink || (isPersonal && !areKnown)) && !isOwnerRight && 'it does not give the right of an owner alone',
    named.length === 0 && !isLink && 'it names nobody',
    named.length === 0 && ownerId === undefined && 'it names nobody and the owner of the OneDrive is not known',
    !areKnown && !(isPersonal && isOwnerThroughout(permission, owner)) && 'whom it names is not shown to be the owner',
  ].filter((doubt) => doubt !== false);
}
const isOwnerAlone = (permission: Entry, owner: Owner) => doubtsOf(permission, owner).length === 0;

/** Whether this entry is the owner's own access in the form of a link, and so not a sharing link. */
export const isOwnersLink = (permission: Entry, owner: Owner) => isGiven(permission.link) && isOwnerAlone(permission, owner);

/** What an ID or an address in an entry looks like and whether it is the owner's, without any of it. */
function formOf(value: unknown, owner: Owner): string {
  if (typeof value === 'number') return 'a number that is no text';
  if (typeof value !== 'string' || !value) return 'none';
  if (isKnownId(value, owner)) return "the owner's ID";
  if (owner.address !== undefined && isSameId(value, owner.address)) return "the account's address";
  if (value.includes('|')) return 'a login name';
  if (value.includes('@')) return 'another address';
  if (/^\d{1,9}$/.test(value)) return 'a number';
  if (/^[\da-f]{12,16}$/i.test(value)) return 'another personal ID';
  return /^[\da-f]{8}(-[\da-f]{4}){3}-[\da-f]{12}$/i.test(value) ? 'another GUID' : `an unknown form of ${value.length} characters`;
}

/** Why an entry was refused and what it looks like, for the app's log: names of fields and Microsoft's own words for a role and a scope. */
function shapeOf(permission: Entry, owner: Owner): string {
  const isWord = (value: unknown): value is string => typeof value === 'string' && /^\w{1,40}$/.test(value);
  /** What is not a plain word is counted, so that nothing is left out without a sign of it. */
  const words = (values: unknown[]) => {
    const others = values.filter((value) => isGiven(value) && !isWord(value)).length;
    return [...values.filter(isWord), ...(others > 0 ? [`${others} not shown`] : [])].join(' ') || 'none';
  };
  const fields = (value: unknown, depth: number): string =>
    words(
      Object.entries((value ?? {}) as Entry)
        .filter(([, each]) => isGiven(each))
        .map(([name]) => name),
    )
      .split(' ')
      .map((name) => {
        const each = (value as Entry | undefined)?.[name];
        return depth > 0 && typeof each === 'object' && each !== null ? `${name}(${fields(Array.isArray(each) ? each[0] : each, depth - 1)})` : name;
      })
      .join(' ');
  const forms = namedIn(permission)
    .slice(0, 4)
    .flatMap(partsOf)
    .map(([kind, part]) => `${isWord(kind) ? kind : 'a part not shown'} ID ${formOf((part as Entry).id, owner)}, email ${formOf((part as Entry).email, owner)}`);
  return [
    `refused because ${doubtsOf(permission, owner).join(' and ')}`,
    `roles ${words([permission.roles].flat())}`,
    `scope ${words([scopeOf(permission)])}`,
    `names ${forms.length === 0 ? 'nobody' : `(${forms.join('; ')})`}`,
    `the OneDrive ${owner.ownerId === undefined ? 'does not name its owner' : `names its owner by ${formOf(owner.ownerId, { ...owner, ownerId: undefined })}`}`,
    `fields ${fields({ ...permission, roles: undefined }, 2)}`,
  ].join(', ');
}

/** Whether Microsoft gives the folder itself without the mark that it is shared. */
async function hasNoSharedMark(graph: GraphClient, pass: string, folder: ItemId): Promise<boolean> {
  const { id, shared } = (await (await graph.request(pass, 'GET', `${drivePath(folder)}?$select=id,shared`)).json()) as Entry;
  return typeof id === 'string' && !isGiven(shared);
}

/** Those in one entry of the list and what they may do, without what says nothing of it. */
export function permissionGist({ id, roles, link, invitation, expirationDateTime, ...who }: Entry): string {
  const { scope, type } = (link ?? {}) as Entry;
  const { grantedToV2, grantedTo, grantedToIdentitiesV2, grantedToIdentities } = who;
  return JSON.stringify([id, roles, scope, type, invitation, expirationDateTime, grantedToV2, grantedTo, grantedToIdentitiesV2, grantedToIdentities]);
}

export interface Access {
  isPrivate: boolean;
  /** Another one whenever the list is another. It names people, so it is only ever hashed. */
  gist: string;
}

/**
 * Who can open this file or folder, and whether that is nobody but the owner of the OneDrive. Microsoft's list also holds
 * what comes from a folder above it. Whenever the list cannot be read or is not clear, it counts as shared. The owner is
 * given all of the list, so an empty one is clear where the folder has no mark of being shared
 *).
 */
export async function accessOf(graph: GraphClient, pass: string, item: ItemId, owner: Owner): Promise<Access> {
  try {
    const { items, isCut } = await listItems(graph, pass, `${drivePath(item)}/permissions`);
    const those = items.filter((permission) => !letsNobodyIn(permission));
    const others = those.filter((permission) => !isOwnerAlone(permission, owner));
    // One that names the owner must be there, unless the list is empty.
    const isPrivate = !isCut && (items.length === 0 ? await hasNoSharedMark(graph, pass, item) : those.length > 0 && others.length === 0);
    const unclear = others.filter((permission) => (isGiven(permission.link) ? !SHARED_WITH.includes(scopeOf(permission)) : owner.isPersonal || [permission.roles].flat().includes('owner')));
    if (unclear.length > 0) console.error(`It is not clear who can open a file or folder: ${unclear.slice(0, 3).map((each) => shapeOf(each, owner)).join('; ')}`);
    return { isPrivate, gist: JSON.stringify([isPrivate, isCut, ...those.map(permissionGist).sort()]) };
  } catch (error) {
    console.error(`It could not be read who can open a file or folder: ${reasonOf(error)}`);
    return { isPrivate: false, gist: 'unknown' };
  }
}

export const isPrivate = async (...what: Parameters<typeof accessOf>): Promise<boolean> => (await accessOf(...what)).isPrivate;
