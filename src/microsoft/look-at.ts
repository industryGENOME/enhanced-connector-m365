import type { LinkedAccount } from '../accounts/store.js';
import { quoted, type FileOnCard } from '../guardrails/shown.js';
import type { Refusal } from '../tools.js';
import type { Source, Target } from './copy-move.js';
import { drivePath, filePermissions, isFolder, isNotForUs, isSameId, ownDrive, parentOf, type Entry, type ItemId } from './drive.js';
import { openAddress } from './file-client.js';
import { isInLibrary, placeOf } from './find-files.js';
import { GraphError, type GraphClient } from './graph.js';
import { sizeOf } from './mail.js';
import { accessOf, ownerOf } from './who-can-open.js';

const LOOK = '$select=id,name,size,file,folder,root,package,remoteItem,parentReference,webUrl,eTag,cTag';

/** A file as it is now, with all that the card says of it. */
export interface Seen extends Source {
  eTag: string;
  cTag: unknown;
  isInLibrary: boolean;
  /** For a person. Microsoft's text. */
  place: string;
  address: string | undefined;
}

/** All of a file that must still be the same when it is used. */
export const gistOf = ({ drive, id, name, size, parentId, eTag, cTag, place }: Seen) => JSON.stringify([drive, id, name, size, parentId, eTag, cTag, place]);

function toSeen({ drive }: ItemId, entry: Entry): Seen {
  const { id, name, size, eTag, cTag, webUrl } = entry;
  if (typeof id !== 'string' || !id || typeof name !== 'string' || !name || typeof size !== 'number' || typeof eTag !== 'string' || !eTag) {
    throw new GraphError('Microsoft Graph gave a file without an ID, a name, a size or a version');
  }
  const { id: parentId } = parentOf(entry);
  return {
    drive,
    id,
    name,
    size,
    parentId: typeof parentId === 'string' && parentId ? parentId : undefined,
    eTag,
    cTag,
    isInLibrary: isInLibrary(entry),
    place: placeOf(entry),
    address: openAddress(webUrl),
  };
}

/** The folder itself, for a person to recognise. */
function folderPlace(entry: Entry): string {
  if (entry.root) return isInLibrary(entry) ? 'SharePoint: the top of the library' : 'OneDrive: /';
  const place = placeOf(entry);
  return `${place}${place.includes(': ') ? (place.endsWith('/') ? '' : '/') : ': '}${String(entry.name)}`;
}

/** `role` is what becomes of it, in the connector's own words. The place is Microsoft's, so in quotes. */
export const onCard = ({ name, size, place, address }: Seen, role = ''): FileOnCard => ({
  name,
  size: sizeOf(size),
  source: `${role}in ${quoted(place)}`,
  address,
});

/** Looks at everything for one account, whose files and folders are in its own OneDrive or, for a work account, in a library. */
export async function looker(graph: GraphClient, account: LinkedAccount, personId: string, nothing: string) {
  const pass = await graph.passFor(personId, account, filePermissions(account), nothing);
  const { id, ownerId } = await ownDrive(graph, pass);
  const own = { id, ...ownerOf(account, ownerId) };
  const isOwn = ({ drive }: ItemId) => isSameId(drive, own.id);
  const entryAt = async (path: string): Promise<Entry | undefined> => {
    try {
      return (await (await graph.request(pass, 'GET', `${path}?${LOOK}`)).json()) as Entry;
    } catch (error) {
      if (isNotForUs(error)) return undefined;
      throw error;
    }
  };
  /** Undefined for what is not there or in a place that is not for the connector, such as the OneDrive of somebody else. */
  const at = async (wanted: ItemId): Promise<Entry | undefined> => {
    // A personal account has no library, so nothing is asked of another place.
    if (!isOwn(wanted) && account.type !== 'work') return undefined;
    const entry = await entryAt(drivePath(wanted));
    if (!entry || !isSameId(parentOf(entry).driveId, wanted.drive)) return undefined;
    return isOwn(wanted) || isInLibrary(entry) ? entry : undefined;
  };
  return {
    pass,
    own,
    isOwn,
    async file(wanted: ItemId): Promise<Seen | undefined> {
      const entry = await at(wanted);
      return entry?.file && !entry.folder && !entry.package && !entry.remoteItem ? toSeen(wanted, entry) : undefined;
    },
    async folder(wanted: ItemId | undefined): Promise<{ target: Target; place: string } | undefined> {
      const entry = wanted ? await at(wanted) : await entryAt('/me/drive/root');
      if (!entry || !isFolder(entry) || typeof entry.id !== 'string') return undefined;
      const place = folderPlace(entry);
      return { target: { drive: wanted?.drive ?? own.id, id: entry.id, name: entry.root ? place : String(entry.name) }, place };
    },
    access: (item: ItemId) => accessOf(graph, pass, item, own),
  };
}
export type Looker = Awaited<ReturnType<typeof looker>>;

export const notAFile = ({ alias, type }: LinkedAccount, what: string): Refusal => ({
  refused: `${what} is not a file that "${alias}" can use here: only one in ${type === 'work' ? 'its own OneDrive or a SharePoint library' : 'its own OneDrive'}. A folder, a notebook or a shortcut is not taken.`,
});
