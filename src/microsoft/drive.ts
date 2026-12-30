import type { LinkedAccount } from '../accounts/store.js';
import { GraphError, pathOf, type GraphClient } from './graph.js';
import { MAX_PAGES } from './mail.js';

/** The one folder whose files Claude can list and attach by name. */
export const WORK_AREA = 'Claude Work Area';
const FOLDER = `/me/drive/root:/${encodeURIComponent(WORK_AREA)}`;

/** GP-13 for a work account; GP-34 for the personal one. The list has none that only reads files. */
export const filePermissions = ({ type }: LinkedAccount) => [type === 'work' ? 'Files.ReadWrite.All' : 'Files.ReadWrite'];

/** What the file tools call the top of the account's own OneDrive. */
export const TOP = 'top';

export type Entry = Record<string, unknown>;

/** Microsoft's answers for something that is not there or not for this account. */
export const isNotForUs = (error: unknown) => error instanceof GraphError && [400, 403, 404].includes(error.status ?? 0);

/** How many things are looked at at a time. Our own choice of number. */
const AT_ONCE = 5;
/** Does something for each, a few at a time, and gives the results in the same order. */
export async function fewAtATime<T, R>(all: readonly T[], work: (each: T) => Promise<R>, atOnce = AT_ONCE): Promise<R[]> {
  const results: R[] = [];
  for (let at = 0; at < all.length; at += atOnce) results.push(...(await Promise.all(all.slice(at, at + atOnce).map(work))));
  return results;
}

/** A file in OneDrive or SharePoint as it is now. Name and date are Microsoft's, so only ever shown wrapped or `quoted`. */
export interface DriveFile {
  id: string;
  name: string;
  size: number;
  /** Changes with the content. */
  version: string;
  contentType: unknown;
  changedAt: unknown;
  /** Where a person opens it in the browser, as Microsoft gives it. */
  webUrl: unknown;
  /** Its path in whichever OneDrive or library it is, for a sharing link. Undefined where Microsoft does not say. */
  path: string | undefined;
  place: Place;
}

/** Where a file is kept. `unknown` where Microsoft does not say, or says something new. */
export interface Place {
  kind: 'library' | 'oneDrive' | 'unknown';
  /** Microsoft's ID of the SharePoint site of a library. */
  siteId?: string;
}

function placeOf({ driveType, siteId }: { driveType?: unknown; siteId?: unknown }): Place {
  if (driveType === 'documentLibrary') return { kind: 'library', ...(typeof siteId === 'string' && siteId ? { siteId } : {}) };
  return { kind: driveType === 'business' || driveType === 'personal' ? 'oneDrive' : 'unknown' };
}

/** The file, or undefined for a folder, a notebook, or a shortcut to something kept elsewhere. */
function toFile(entry: Entry): DriveFile | undefined {
  const { id, name, size, cTag, eTag, file, folder, package: bundle, remoteItem } = entry;
  if (!file || folder || bundle || remoteItem) return undefined;
  const version = cTag ?? eTag;
  if (typeof id !== 'string' || !id || typeof name !== 'string' || !name || typeof size !== 'number' || typeof version !== 'string') {
    throw new GraphError('Microsoft Graph gave a file without an ID, a name, a size or a version');
  }
  const { mimeType } = file as { mimeType?: unknown };
  const parent = (entry.parentReference ?? {}) as { driveId?: unknown; driveType?: unknown; siteId?: unknown };
  const { driveId } = parent;
  return {
    id,
    name,
    size,
    version,
    contentType: mimeType,
    changedAt: entry.lastModifiedDateTime,
    webUrl: entry.webUrl,
    path: typeof driveId === 'string' && driveId ? drivePath({ drive: driveId, id }) : undefined,
    place: placeOf(parent),
  };
}

/** GP-14. There is none for a personal account, which has no SharePoint. */
export const SITE_PERMISSIONS = ['Sites.Read.All'];

/** What a SharePoint site is called, or undefined where Microsoft gives no name. */
export async function siteName(graph: GraphClient, pass: string, siteId: string): Promise<string | undefined> {
  const { displayName } = (await (await graph.request(pass, 'GET', `/sites/${encodeURIComponent(siteId)}?$select=id,displayName`)).json()) as Entry;
  return typeof displayName === 'string' && displayName.trim() ? displayName : undefined;
}

/** The file at this path of Microsoft Graph, or undefined when something else is there. */
export async function fileAt(graph: GraphClient, pass: string, path: string): Promise<DriveFile | undefined> {
  return toFile((await (await graph.request(pass, 'GET', path)).json()) as Entry);
}

/** Paths made from Microsoft's own IDs alone, never from a name. */
export const itemPath = (id: string) => `/me/drive/items/${encodeURIComponent(id)}`;

/**
 * The path of what a link leads to. Microsoft reads the link from this form of it. Without a `redeemSharingLink`
 * wish the sharing offer is not taken up: only what the account can open already is given.
 */
export const linkPath = (link: string) => `${sharePath(link)}/driveItem`;

/** The path of a sharing link itself. */
export const sharePath = (link: string) => `/shares/u!${Buffer.from(link).toString('base64url')}`;

/** What Microsoft says of the folder that it is in. */
export const parentOf = ({ parentReference }: Entry) => (parentReference ?? {}) as { driveId?: unknown; id?: unknown; driveType?: unknown; path?: unknown };

/** Whether Microsoft calls it a folder and it is one: a notebook and a shortcut to something kept elsewhere are not. */
export const isFolder = ({ folder, package: bundle, remoteItem }: Entry) => Boolean(folder) && !bundle && !remoteItem;

/** A list of items as Microsoft gives it, page by page. `isCut` says that Microsoft has more of it. */
export async function listItems(
  graph: GraphClient,
  pass: string,
  path: string,
  isEnough: (soFar: readonly Entry[]) => boolean = () => false,
): Promise<{ items: Entry[]; isCut: boolean }> {
  const items: Entry[] = [];
  let next = path;
  for (let page = 1; ; page += 1) {
    const answer = (await (await graph.request(pass, 'GET', next)).json()) as Entry;
    if (!Array.isArray(answer.value)) throw new GraphError('Microsoft Graph gave no list of files');
    items.push(...(answer.value as Entry[]));
    const more = answer['@odata.nextLink'];
    if (more === undefined) return { items, isCut: false };
    const following = pathOf(more);
    if (following === undefined) throw new GraphError('Microsoft Graph gave a next page outside Microsoft Graph');
    if (page === MAX_PAGES || isEnough(items)) return { items, isCut: true };
    next = following;
  }
}

/** The account's own OneDrive, with Microsoft's ID of its owner where it gives one. */
export async function ownDrive(graph: GraphClient, pass: string): Promise<{ id: string; ownerId: string | undefined }> {
  const { id, owner } = (await (await graph.request(pass, 'GET', '/me/drive?$select=id,owner')).json()) as Entry;
  if (typeof id !== 'string' || !id) throw new GraphError('Microsoft Graph gave a OneDrive without an ID');
  const ownerId = (owner as { user?: { id?: unknown } } | undefined)?.user?.id;
  return { id, ownerId: typeof ownerId === 'string' && ownerId ? ownerId : undefined };
}

/** Microsoft writes an ID of a personal account in small letters at times, and in capitals at others. */
export const isSameId = (one: unknown, other: unknown) => typeof one === 'string' && typeof other === 'string' && one.toLowerCase() === other.toLowerCase();

/** What a file or folder is called between Claude and the file tools: the ID of its OneDrive or library, and its own. */
export interface ItemId {
  drive: string;
  id: string;
}
// No dot, so that neither part can lead to another address.
const ITEM_ID = /^([\w!-]{1,300})\/([\w!-]{1,300})$/;
export function readItemId(value: unknown): ItemId | undefined {
  const [, drive, id] = ITEM_ID.exec(typeof value === 'string' ? value : '') ?? [];
  return drive === undefined || id === undefined ? undefined : { drive, id };
}
export const writeItemId = ({ drive, id }: ItemId) => `${drive}/${id}`;
export const drivePath = ({ drive, id }: ItemId) => `/drives/${encodeURIComponent(drive)}/items/${encodeURIComponent(id)}`;

/** What has this name in the folder, whatever it is, or undefined when nothing has. Capitals make no difference to Microsoft. */
export async function itemNamed(graph: GraphClient, pass: string, folder: ItemId, name: string): Promise<Entry | undefined> {
  // Either would lead to another address, and no file can be called that.
  if (name === '.' || name === '..') throw new GraphError('Microsoft Graph gave a name that no file can have');
  try {
    return (await (await graph.request(pass, 'GET', `${drivePath(folder)}:/${encodeURIComponent(name)}?$select=id,name,size,file`)).json()) as Entry;
  } catch (error) {
    if (error instanceof GraphError && error.status === 404) return undefined;
    throw error;
  }
}

/**
 * The files directly in the work area. `isCut` says that Microsoft has more. Undefined when there is no such
 * folder in the account's own OneDrive: a shortcut of that name leads to somebody else's.
 */
export async function filesInWorkArea(graph: GraphClient, pass: string): Promise<{ files: DriveFile[]; isCut: boolean } | undefined> {
  let folder: Entry;
  try {
    folder = (await (await graph.request(pass, 'GET', FOLDER)).json()) as Entry;
  } catch (error) {
    if (error instanceof GraphError && error.status === 404) return undefined;
    throw error;
  }
  if (!folder.folder || folder.remoteItem) return undefined;
  if (typeof folder.id !== 'string' || !folder.id) throw new GraphError('Microsoft Graph gave a folder without an ID');

  const { items, isCut } = await listItems(graph, pass, `${itemPath(folder.id)}/children?$top=200`);
  return { files: items.flatMap((entry) => toFile(entry) ?? []), isCut };
}
