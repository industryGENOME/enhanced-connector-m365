import type { LinkedAccount } from '../accounts/store.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { ToolFailure, type ReadTool, type Refusal } from '../tools.js';
import {
  drivePath,
  fewAtATime,
  filePermissions,
  isFolder,
  isNotForUs,
  isSameId,
  linkPath,
  listItems,
  ownDrive,
  parentOf,
  readItemId,
  SITE_PERMISSIONS,
  TOP,
  writeItemId,
  type Entry,
} from './drive.js';
import { libraryAddress, openAddress } from './file-client.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { takesOnly } from './input.js';
import { MAX_PAGES, sizeOf } from './mail.js';

const MAX_COUNT = 50;
const USUAL_COUNT = 20;
/** For each page of a list, and for the one question to the search service. */
const PAGE = 200;
/** Our own choice of number. As far as the pages of a list go. */
const MAX_SKIP = MAX_PAGES * PAGE - MAX_COUNT;
/** Our own choice of number. */
const MAX_WORDS = 200;

const FIELDS = '$select=id,name,size,lastModifiedDateTime,webUrl,file,folder,package,remoteItem,parentReference';

interface Search {
  words?: string;
  folder?: string;
  count?: number;
  skip?: number;
}

/**
 * Each word in quotes for Microsoft's search service, which wants them all. Only what is listed here is kept, so nothing
 * can end the quotes, and inside them every operator is a plain word.
 */
export const plainWords = (words: string) => words.split(/[^\p{L}\p{M}\p{N}@._'+-]+/u).filter((word) => /[\p{L}\p{N}]/u.test(word));
const phrasesOf = (words: string) =>
  plainWords(words)
    .map((word) => `"${word}"`)
    .join(' ');

/** What is wrong with the arguments, or undefined. Never repeats any of what it was given. */
function problemWith(args: Record<string, unknown>): string | undefined {
  const { words, folder, count, skip, ...others } = args;
  if (Object.keys(others).length > 0) return takesOnly(['alias', 'words', 'folder', 'count', 'skip'], true);
  if ((words === undefined) === (folder === undefined)) return 'Give either "words" to look for or the "folder" to list, and not both.';
  if (words !== undefined && !(typeof words === 'string' && words.length <= MAX_WORDS && !/[\p{Cc}\u2028\u2029]/u.test(words) && phrasesOf(words))) {
    return `"words" must be one line of at most ${MAX_WORDS} characters, with a letter or a number in it.`;
  }
  if (folder !== undefined && folder !== TOP && !readItemId(folder)) return `"folder" must be "${TOP}", or the ID of a folder exactly as cec_find_files gives it.`;
  for (const [name, value, least, most] of [['count', count, 1, MAX_COUNT], ['skip', skip, 0, MAX_SKIP]] as const) {
    if (value !== undefined && !(Number.isInteger(value) && Number(value) >= least && Number(value) <= most)) {
      return `"${name}" must be a whole number from ${least} to ${most}.`;
    }
  }
  return undefined;
}

const idOf = (drive: unknown, id: unknown) => (typeof drive === 'string' && typeof id === 'string' ? readItemId(writeItemId({ drive, id })) : undefined);

/** Whether it is a file or a folder of its own, and all that is told of it is there. */
const isWhole = (entry: Entry) =>
  Boolean(entry.file ?? entry.folder) && typeof entry.name === 'string' && typeof entry.size === 'number' && idOf(parentOf(entry).driveId, entry.id) !== undefined;
const isWanted = (entry: Entry) => isFolder(entry) || (Boolean(entry.file) && !entry.package && !entry.remoteItem);
/** By what Microsoft says of the place, or else by its address: an answer of the search service has only that. */
export const isInLibrary = (entry: Entry) => {
  const { driveType } = parentOf(entry);
  return driveType === undefined ? libraryAddress(entry.webUrl) !== undefined : driveType === 'documentLibrary';
};

export function decoded(path: string): string {
  try {
    return decodeURIComponent(path);
  } catch {
    return path;
  }
}

/** The folder that it is in, for a person to recognise. */
export function placeOf(entry: Entry): string {
  const { path } = parentOf(entry);
  const inside = typeof path === 'string' && path.includes('root:') ? decoded(path.slice(path.indexOf('root:') + 5)) || '/' : undefined;
  if (!isInLibrary(entry)) return inside === undefined ? 'OneDrive' : `OneDrive: ${inside}`;
  const address = libraryAddress(entry.webUrl)?.pathname;
  if (address === undefined) return inside === undefined ? 'SharePoint' : `SharePoint: ${inside}`;
  const opener = address.indexOf('/_layouts/');
  if (opener === -1) return `SharePoint: ${decoded(address.slice(0, address.lastIndexOf('/'))) || '/'}`;
  // One that only opens an Office file names the site alone, at times after a mark such as "/:w:/r". The library
  // is in neither, so it is left out.
  const site = decoded(address.slice(0, opener).replace(/^\/:\w:\/\w(?=\/|$)/, '')) || '/';
  return `SharePoint: ${site}${inside === undefined ? '' : `, folder ${inside}`}`;
}

const childCountOf = ({ folder }: Entry) => (folder as { childCount?: unknown } | undefined)?.childCount;
/**
 * Whether a list may be wrong about how much a folder holds. On personal it gives no number, or 0 for a folder that is
 * not empty: which of the two was not said, so both are looked up.
 */
const isCountUnsure = ({ type }: LinkedAccount, entry: Entry) => {
  const count = childCountOf(entry);
  return isFolder(entry) && (typeof count !== 'number' || (type === 'personal' && count === 0));
};

/** For Claude, a line for each thing. All of it is from Microsoft, so only ever shown wrapped. */
function describe(entry: Entry, number: number): string {
  const { id, name, size, lastModifiedDateTime: changed, folder, webUrl } = entry;
  const { driveId, id: parentId } = parentOf(entry);
  const [own, parent] = [idOf(driveId, id), idOf(driveId, parentId)];
  const childCount = childCountOf(entry);
  return [
    `${number}. ${folder ? 'Folder' : 'File'}: ${String(name)}`,
    `${folder ? `Holds: ${typeof childCount === 'number' ? childCount : 'Microsoft does not say'}` : `Size: ${sizeOf(size)}`} · Changed: ${typeof changed === 'string' ? changed : '(no date)'}`,
    `Place: ${placeOf(entry)}`,
    `Open: ${openAddress(webUrl) ?? '(no address that the connector knows)'}`,
    `ID: ${own ? writeItemId(own) : '(none)'}`,
    ...(parent ? [`Folder ID: ${writeItemId(parent)}`] : []),
  ]
    .map(onOneLine)
    .join('\n');
}

/** What was found, before it is cut to what was asked for. `note` is in the connector's own words. */
interface Found {
  items: Entry[];
  isCut: boolean;
  note?: string;
}

/** Each thing once. What has no ID yet is kept. */
function once(entries: readonly Entry[]): Entry[] {
  const seen = new Set<string>();
  return entries.filter((entry) => {
    const id = idOf(parentOf(entry).driveId, entry.id);
    const key = id && writeItemId(id).toLowerCase();
    if (key === undefined) return true;
    if (seen.has(key)) return false;
    return seen.add(key);
  });
}

/** One from each in turn, so that many files in one place do not hide those in the other. */
const inTurn = (one: readonly Entry[], other: readonly Entry[]) =>
  Array.from({ length: Math.max(one.length, other.length) }, (_, index) => [one.slice(index, index + 1), other.slice(index, index + 1)]).flat(2);

/** cec_find_files. It exists only on a copy that saves files: see `createApp`. */
export function findFilesTool(graph: GraphClient): ReadTool {
  /** At least `most` files and folders of a list, if there are as many. */
  async function wantedAt(pass: string, path: string, most: number): Promise<Found> {
    const { items, isCut } = await listItems(graph, pass, `${path}?${FIELDS}&$top=${PAGE}`, (soFar) => soFar.filter(isWanted).length >= most);
    return { items: items.filter(isWanted), isCut };
  }

  /** The libraries that the account can open. Microsoft does not offer this for a personal account. */
  async function inSharePoint(pass: string, words: string): Promise<Found> {
    const request = { entityTypes: ['driveItem'], query: { queryString: phrasesOf(words) }, from: 0, size: PAGE };
    const answer = (await (await graph.request(pass, 'POST', '/search/query', { requests: [request] })).json()) as {
      value?: { hitsContainers?: { hits?: { resource?: Entry }[]; moreResultsAvailable?: unknown }[] }[];
    };
    const containers = answer.value?.[0]?.hitsContainers;
    if (!Array.isArray(containers)) throw new GraphError('Microsoft Graph gave no answer to a search');
    return {
      // It finds what is in a OneDrive as well: in the account's own that was looked for already, and another is not for
      // the connector.
      // What kind of thing it is, is asked of the place itself: this service called a folder a file, and gave it twice.
      items: once(containers.flatMap(({ hits }) => hits ?? []).map(({ resource }) => ({ ...resource, file: undefined, folder: undefined }))).filter(isInLibrary),
      isCut: containers.some(({ moreResultsAvailable }) => moreResultsAvailable === true),
    };
  }

  async function byWords(account: LinkedAccount, personId: string, pass: string, words: string, most: number): Promise<Found> {
    // A slash would be taken as part of the address, whatever is done to it.
    const text = words.replace(/[/\\]+/g, ' ').replaceAll("'", "''");
    const searched = await wantedAt(pass, `/me/drive/root/search(q='${encodeURIComponent(text)}')`, most);
    // Microsoft's search left out folders that had been at the top for days, so the names there are looked through.
    const top = await wantedAt(pass, '/me/drive/root/children', Infinity).catch((error: unknown): Found => {
      console.error(`The top of a OneDrive was not looked through: ${reasonOf(error)}`);
      return { items: [], isCut: true };
    });
    const wanted = plainWords(words).map((word) => word.toLowerCase());
    const named = top.items.filter(({ name }) => wanted.every((word) => String(name).toLowerCase().includes(word)));
    const own = { items: once([...searched.items, ...named]), isCut: searched.isCut || top.isCut };
    if (account.type !== 'work') return own;
    try {
      const sitePass = await graph.passFor(personId, account, SITE_PERMISSIONS, 'SharePoint was not searched.');
      const shared = await inSharePoint(sitePass, words);
      return { items: inTurn(own.items, shared.items), isCut: own.isCut || shared.isCut };
    } catch (error) {
      console.error(`SharePoint was not searched: ${error instanceof ToolFailure ? error.reason : reasonOf(error)}`);
      return { ...own, note: 'SharePoint could not be searched, so this is from OneDrive alone.' };
    }
  }

  async function inFolder(account: LinkedAccount, pass: string, folder: string, most: number): Promise<Found | Refusal> {
    const wanted = readItemId(folder);
    if (!wanted) return wantedAt(pass, '/me/drive/root/children', most);
    const isOwn = isSameId((await ownDrive(graph, pass)).id, wanted.drive);
    const elsewhere = {
      refused: `"${account.alias}" can be used for ${account.type === 'work' ? 'its own OneDrive and SharePoint libraries' : 'its own OneDrive'} only, and this folder is not there.`,
    };
    if (!isOwn && account.type !== 'work') return elsewhere;
    let found: Entry;
    try {
      found = (await (await graph.request(pass, 'GET', `${drivePath(wanted)}?${FIELDS}`)).json()) as Entry;
    } catch (error) {
      if (isNotForUs(error)) return { refused: `"${account.alias}" cannot open this folder, or it is not there.` };
      throw error;
    }
    if (!isOwn && !isInLibrary(found)) return elsewhere;
    return isFolder(found) ? wantedAt(pass, `${drivePath(wanted)}/children`, most) : { refused: 'This is not a folder. A notebook or a shortcut cannot be listed either.' };
  }

  /**
   * The item with all that is told of it. Undefined when it is not for the connector or cannot be looked up, whatever the
   * reason: one that fails must not take with it what was found besides.
   */
  async function whole(account: LinkedAccount, pass: string, entry: Entry): Promise<Entry | undefined> {
    const wanted = idOf(parentOf(entry).driveId, entry.id);
    if (wanted && isWhole(entry)) {
      if (!isWanted(entry)) return undefined;
      if (!isCountUnsure(account, entry)) return entry;
      // Without an answer the folder is given all the same, and never with a number that may be wrong.
      const again = await byItself(pass, drivePath(wanted));
      return { ...entry, folder: { childCount: again && childCountOf(again) } };
    }
    const isFromSearch = isInLibrary(entry);
    if (!wanted && !isFromSearch) return undefined;
    const found = await byItself(pass, wanted ? drivePath(wanted) : linkPath(String(entry.webUrl)));
    return found && isWhole(found) && isWanted(found) && (isInLibrary(found) || !isFromSearch) ? found : undefined;
  }

  /** What Microsoft gives for one item when it is asked for alone, or undefined, whatever the reason. */
  async function byItself(pass: string, path: string): Promise<Entry | undefined> {
    try {
      return (await (await graph.request(pass, 'GET', `${path}?${FIELDS}`)).json()) as Entry;
    } catch (error) {
      if (!isNotForUs(error)) console.error(`A file that was found was not looked up: ${reasonOf(error)}`);
      return undefined;
    }
  }

  return {
    kind: 'read',
    isFileTool: true,
    labels: { openWorldHint: false },
    name: 'cec_find_files',
    title: 'Files: find',
    description:
      'Finds files and folders by words, or lists one folder. It looks in the OneDrive of a linked account, and for a work account also in the SharePoint libraries that the person can open. It gives the name, size, date, place and address of each, and the ID that the other file tools take. Files in the OneDrive of somebody else, notebooks and shortcuts are left out. Changes nothing and opens no file.',
    input: {
      words: { type: 'string', maxLength: MAX_WORDS, description: 'Words to look for in names and contents. Search operators are taken as plain words. Not together with "folder".' },
      folder: {
        type: 'string',
        description: `The folder to list: "${TOP}" for the top of the account's own OneDrive, or an ID or folder ID exactly as this tool gave it. Not together with "words".`,
      },
      count: { type: 'integer', minimum: 1, maximum: MAX_COUNT, description: `How many to give. ${USUAL_COUNT} if not given.` },
      skip: { type: 'integer', minimum: 0, maximum: MAX_SKIP, description: 'How many to pass over, to get the next ones of the same list.' },
    },
    problemWith,

    async read(account, args, personId) {
      const { words, folder = TOP, count = USUAL_COUNT, skip = 0 } = args as Search;
      const pass = await graph.passFor(personId, account, filePermissions(account), 'Nothing was read.');
      try {
        // One more than asked for shows whether there are more.
        const most = skip + count + 1;
        const found = words === undefined ? await inFolder(account, pass, folder, most) : await byWords(account, personId, pass, words, most);
        if ('refused' in found) return found;
        const asked = found.items.slice(skip, skip + count);
        // The search service leaves so much out that most of its hits are looked up.
        const looked = await fewAtATime(asked, (entry) => whole(account, pass, entry));
        const given = once(looked.filter((entry) => entry !== undefined));
        const missing = looked.filter((entry) => entry === undefined).length;
        const next = skip + count;
        const hasMore = found.items.length > next;
        const lines = [
          given.length === 0 ? `Nothing ${skip > 0 ? 'more ' : ''}found in "${account.alias}".` : `${given.length} found in "${account.alias}".`,
          missing > 0 ? `${missing} more could not be opened as a file or folder, and ${missing === 1 ? 'is' : 'are'} left out.` : undefined,
          hasMore && next <= MAX_SKIP
            ? `There are more: call again with "skip" ${next}.`
            : hasMore || found.isCut
              ? 'There may be more than this tool can give: use other words, or list one folder.'
              : undefined,
          found.note,
        ];
        return {
          itemIds: given.map(({ id }) => String(id)),
          text: lines.filter((line) => line !== undefined).join(' '),
          ...(given.length > 0 ? { microsoftText: given.map((entry, index) => describe(entry, skip + index + 1)).join('\n\n') } : {}),
        };
      } catch (error) {
        if (error instanceof ToolFailure) throw error;
        throw new ToolFailure('Microsoft did not give the list of files. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
