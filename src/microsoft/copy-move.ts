import type { LinkedAccount } from '../accounts/store.js';
import { BUSY, BUSY_REASON } from '../busy.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { NotBegun, ToolFailure, type Refusal, type ToolResult, type WriteTool } from '../tools.js';
import {
  drivePath,
  fewAtATime,
  filePermissions,
  isFolder,
  isNotForUs,
  isSameId,
  itemNamed,
  ownDrive,
  parentOf,
  readItemId,
  TOP,
  type Entry,
  type ItemId,
} from './drive.js';
import { askForJob, type FileJobs } from './file-jobs.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { takesOnly } from './input.js';
import { isPrivate, ownerOf } from './who-can-open.js';

/** More at once need the card. */
const MAX_FILES = 10;
/** The way for everything that these two may not do by themselves. */
const USE_CARD = 'If it can be done at all, it is with cec_share_files, where the person approves it on a card.';
const LOOK = '$select=id,name,size,file,folder,root,package,remoteItem,parentReference';
/** What Microsoft is to do with a name in use. Always `fail`, never `replace`: that deletes the file that was there. */
const CONFLICT = '@microsoft.graph.conflictBehavior';

/** What is wrong with the arguments, or undefined. Never repeats any of what it was given. */
function problemWith({ files, folder, ...others }: Record<string, unknown>): string | undefined {
  if ('from_alias' in others) return `This tool takes files from the account's own OneDrive alone. ${USE_CARD}`;
  if (Object.keys(others).length > 0) return takesOnly(['alias', 'files', 'folder'], true);
  if (!Array.isArray(files) || files.length === 0) return `"files" must be a list of 1 to ${MAX_FILES} file IDs.`;
  if (files.length > MAX_FILES) return `This tool takes at most ${MAX_FILES} files at once. ${USE_CARD}`;
  const wrong = files.findIndex((file) => !readItemId(file));
  if (wrong >= 0) return `Entry ${wrong + 1} of "files" is not the ID of a file exactly as cec_find_files gives it.`;
  if (new Set(files).size < files.length) return 'A file is named twice in "files". Name each once.';
  if (folder !== TOP && !readItemId(folder)) return `"folder" must be "${TOP}", or the ID of a folder exactly as cec_find_files gives it.`;
  return undefined;
}

export interface Source extends ItemId {
  name: string;
  size: number;
  /** The ID of the folder that it is in, where Microsoft says so. */
  parentId: string | undefined;
}

export interface Target extends ItemId {
  name: string;
}

/** What is about to be done, once everything has been looked at. */
interface Looked {
  pass: string;
  files: Source[];
  target: Target;
}

export const count = (files: readonly unknown[]) => `${files.length} file${files.length === 1 ? '' : 's'}`;
/** Names are Microsoft's, so only ever shown wrapped. */
export const listOf = (files: readonly { name: string }[]) => files.map(({ name }) => onOneLine(name)).join('\n');
/** One form for names that are the same to Microsoft. */
const folded = (name: string) => name.normalize('NFC').toLowerCase();

/** Refuses names that are the same, and any that is in use in the folder. The app looks first, on both accounts. */
export async function problemWithNames(graph: GraphClient, pass: string, target: Target, files: readonly { name: string }[]): Promise<Refusal | undefined> {
  const names = files.map(({ name }) => folded(name));
  const twice = files.filter((_, index) => names.indexOf(names[index] ?? '') !== index);
  if (twice.length > 0) {
    return { refused: 'Two of these files have the same name, and the folder can hold only one of them.', microsoftText: listOf(twice) };
  }
  const areTaken = await fewAtATime(files, async ({ name }) => (await itemNamed(graph, pass, target, name)) !== undefined);
  if (!areTaken.includes(true)) return undefined;
  return {
    refused: 'The folder has something of the same name already. Nothing is replaced and nothing gets another name.',
    microsoftText: listOf(files.filter((_, index) => areTaken[index])),
  };
}

/** What is at this path, or undefined when nothing is there for this account. */
async function entryAt(graph: GraphClient, pass: string, path: string): Promise<Entry | undefined> {
  try {
    return (await (await graph.request(pass, 'GET', `${path}?${LOOK}`)).json()) as Entry;
  } catch (error) {
    if (isNotForUs(error)) return undefined;
    throw error;
  }
}

/** An ID of a personal account can lead into another OneDrive, whichever one stands before it. */
const isIn = (entry: Entry, drive: string) => isSameId(parentOf(entry).driveId, drive);

/** The folder of the account's own OneDrive, whose ID is `drive`, that something is to go into. Without `folder` it is the top. */
export async function folderIn(graph: GraphClient, pass: string, drive: string, folder: ItemId | undefined): Promise<Target | Refusal> {
  const into = await entryAt(graph, pass, folder ? drivePath(folder) : '/me/drive/root');
  if (!into || !isFolder(into) || typeof into.id !== 'string' || !isIn(into, drive)) {
    return { refused: '"folder" is not a folder in this OneDrive. A notebook or a shortcut cannot be used either.' };
  }
  return { drive, id: into.id, name: into.root ? 'the top of the OneDrive' : String(into.name) };
}

/**
 * The folder, if files of these names may be saved there now without the person's yes: a private one of the account's own
 * OneDrive, where nothing has any of the names. `nothing` says that nothing was done, when it cannot be looked at, and
 * `saveFirst` what to do for any other folder.
 */
export async function privateFolder(
  graph: GraphClient,
  personId: string,
  account: LinkedAccount,
  folder: ItemId | undefined,
  files: readonly { name: string }[],
  nothing: string,
  saveFirst: string,
): Promise<{ pass: string; target: Target } | Refusal> {
  const pass = await graph.passFor(personId, account, filePermissions(account), nothing);
  try {
    const { id: drive, ownerId } = await ownDrive(graph, pass);
    const owner = ownerOf(account, ownerId);
    // Before anything is asked of another place, which for a personal account could be SharePoint.
    if (folder && !isSameId(folder.drive, drive)) return { refused: `This tool saves into the own OneDrive of "${account.alias}" alone. ${saveFirst}` };
    const target = await folderIn(graph, pass, drive, folder);
    if ('refused' in target) return target;
    if (!(await isPrivate(graph, pass, target, owner))) {
      return { refused: `Others can open this folder, or Microsoft does not say clearly that nobody else can. ${saveFirst}` };
    }
    return (await problemWithNames(graph, pass, target, files)) ?? { pass, target };
  } catch (error) {
    throw new ToolFailure(`Microsoft did not give what the connector has to look at first. ${nothing}`, reasonOf(error));
  }
}

/** Looks at the files and the folder, and refuses all but a change between private folders of the account's own OneDrive. */
async function look(graph: GraphClient, account: LinkedAccount, args: Record<string, unknown>, personId: string, isMove: boolean): Promise<Looked | Refusal> {
  const pass = await graph.passFor(personId, account, filePermissions(account), 'Nothing was changed.');
  const wanted = (args.files as string[]).map((file) => readItemId(file) as ItemId);
  const folder = readItemId(args.folder);
  try {
    const { id: drive, ownerId } = await ownDrive(graph, pass);
    const owner = ownerOf(account, ownerId);
    // Before anything is asked of another place, which for a personal account could be SharePoint.
    if ([...wanted, ...(folder ? [folder] : [])].some((each) => !isSameId(each.drive, drive))) {
      return { refused: `This tool works inside the own OneDrive of "${account.alias}" alone, and not all of this is there. ${USE_CARD}` };
    }
    const target = await folderIn(graph, pass, drive, folder);
    if ('refused' in target) return target;

    const files: Source[] = [];
    for (const [index, entry] of (await fewAtATime(wanted, (file) => entryAt(graph, pass, drivePath(file)))).entries()) {
      if (!entry?.file || entry.folder || entry.package || entry.remoteItem || !isIn(entry, drive)) {
        return { refused: `Entry ${index + 1} of "files" is not a file in this OneDrive. A folder, a notebook or a shortcut cannot be copied or moved.` };
      }
      const { id, name, size } = entry;
      if (typeof id !== 'string' || !id || typeof name !== 'string' || !name || typeof size !== 'number') {
        throw new GraphError('Microsoft Graph gave a file without an ID, a name or a size');
      }
      const { id: parentId } = parentOf(entry);
      files.push({ drive, id, name, size, parentId: typeof parentId === 'string' && parentId ? parentId : undefined });
    }

    if (!(await isPrivate(graph, pass, target, owner))) {
      return { refused: `Others can open this folder, or Microsoft does not say clearly that nobody else can. ${USE_CARD}` };
    }
    if (isMove) {
      const from = [...new Set(files.map(({ parentId }) => parentId))];
      const areShared = await fewAtATime(from, async (id) => id === undefined || !(await isPrivate(graph, pass, { drive, id }, owner)));
      if (areShared.includes(true)) {
        return { refused: `A file would be moved out of a folder that others can open, or of which Microsoft does not say clearly that nobody else can. ${USE_CARD}` };
      }
    }

    return (await problemWithNames(graph, pass, target, files)) ?? { pass, files, target };
  } catch (error) {
    throw new ToolFailure('Microsoft did not give what the connector has to look at first. Nothing was changed.', reasonOf(error));
  }
}

/** Why Microsoft did not do it, and whether it is certain that it did not. */
export function whyNot(error: unknown): { why: string; isCertain: boolean } {
  const status = error instanceof GraphError ? (error.status ?? 0) : 0;
  if (status === 409) return { why: 'its name is in use in the folder by now', isCertain: true };
  if (status === 429) return { why: 'Microsoft was busy', isCertain: true };
  // 408 says that the time ran out, and not that nothing was done.
  if (status >= 400 && status < 500 && status !== 408) return { why: 'Microsoft refused it', isCertain: true };
  return { why: 'Microsoft did not say whether it was done', isCertain: false };
}

/** Asks Microsoft for one file after the other. It ends at the first that fails, and nothing is tried again. */
async function changeEach(files: readonly Source[], change: (file: Source) => Promise<unknown>) {
  const done: Source[] = [];
  for (const file of files) {
    try {
      await change(file);
    } catch (error) {
      return { done, stop: { file, reason: reasonOf(error), ...whyNot(error) } };
    }
    done.push(file);
  }
  return { done };
}

/** What is not the same for a copy and a move, whichever tool asks for it. */
interface Kind {
  verb: 'copy' | 'move';
  /** What becomes of a file once Microsoft said yes. */
  after: 'being copied' | 'moved';
  change(pass: string, account: LinkedAccount, file: Source, target: Target): Promise<unknown>;
  /** What Claude is told besides about the files that Microsoft took, or may have taken. */
  besides?(personId: string, account: LinkedAccount, target: Target, files: readonly Source[]): string;
}

export function copyKind(graph: GraphClient, jobs: FileJobs): Kind {
  return {
    verb: 'copy',
    after: 'being copied',
    change(pass, { type }, file, { drive, id }) {
      // Microsoft does not take this for a personal OneDrive. There only the look at all names before the first copy protects.
      const query = type === 'work' ? `?${CONFLICT}=fail` : '';
      // The answer names an address for the progress. It is never used: cec_file_job looks for the file itself.
      return graph.request(pass, 'POST', `${drivePath(file)}/copy${query}`, { parentReference: { driveId: drive, id } });
    },
    besides(personId, account, { drive, id }, files) {
      const job = jobs.add(personId, account, { folder: { drive, id }, files: files.map(({ name, size }) => ({ name, size })) });
      return `A copy is finished only when it is in the folder. ${askForJob(job)}`;
    },
  };
}

export function moveKind(graph: GraphClient): Kind {
  return {
    verb: 'move',
    after: 'moved',
    change: (pass, _account, file, { id }) => graph.request(pass, 'PATCH', drivePath(file), { parentReference: { id }, [CONFLICT]: 'fail' }),
  };
}

/** Makes the change, file by file, and tells what became of each. `where` is in the connector's own words. */
export async function changeAll(
  { verb, after, change, besides }: Kind,
  personId: string,
  account: LinkedAccount,
  { pass, files, target }: Looked,
  where: string,
): Promise<ToolResult> {
  const { done, stop } = await changeEach(files, (file) => change(pass, account, file, target));
  const taken = stop && !stop.isCertain ? [...done, stop.file] : done;
  const more = taken.length > 0 && besides ? [besides(personId, account, target, taken)] : [];
  if (!stop) {
    const text = [`${verb === 'move' ? 'Moved' : 'Microsoft is copying'} ${count(files)} ${where}.`, ...more].join(' ');
    return { itemIds: [...files.map(({ id }) => id), target.id], text, microsoftText: `To the folder: ${onOneLine(target.name)}\n${listOf(files)}` };
  }
  if (taken.length === 0 && stop.reason === BUSY_REASON) throw new NotBegun(BUSY, BUSY_REASON);
  const stateOf = (file: Source) => (file === stop.file ? stop.why : done.includes(file) ? after : 'not begun');
  // With none that Microsoft took, or may have taken, it is certain that nothing was changed.
  const Failure = taken.length === 0 ? NotBegun : ToolFailure;
  throw new Failure(
    [
      `${done.length} of ${count(files)} ${done.length === 1 ? 'is' : 'are'} ${after} ${where}. It ended at the next one: ${stop.why}.`,
      ...(stop.isCertain ? [] : ['Look in the folder before you do anything more.']),
      'Nothing is tried again by itself.',
      ...more,
    ].join(' '),
    `a ${verb} ended early: ${stop.reason}`,
    files.map((file) => onOneLine(`${file.name}: ${stateOf(file)}`)).join('\n'),
  );
}

/** Neither asks the person: what needs a yes is refused, and cec_share_files is named. */
function planner(graph: GraphClient, kind: Kind): WriteTool['plan'] {
  const { verb } = kind;
  return async (account, args, personId) => {
    const looked = await look(graph, account, args, personId, verb === 'move');
    if ('refused' in looked) return looked;
    const { files, target } = looked;
    const ids = files.map(({ id }) => id);
    const where = `in the OneDrive of "${account.alias}"`;
    return {
      // Without the folder, which is not one of the items that the bulk limit counts.
      itemIds: ids,
      summary: `${verb} ${count(files)} ${where}`,
      async run({ saveItemIds }) {
        await saveItemIds([...ids, target.id]);
        return changeAll(kind, personId, account, looked, where);
      },
    };
  };
}

const inputOf = (verb: Kind['verb']) => ({
  files: {
    type: 'array',
    items: { type: 'string' },
    minItems: 1,
    maxItems: MAX_FILES,
    description: `The files to ${verb}, each by its ID exactly as cec_find_files gave it.`,
  },
  folder: {
    type: 'string',
    description: `The folder they go to: its ID exactly as cec_find_files gave it, or "${TOP}" for the top of the account's own OneDrive.`,
  },
});

const LIMITS =
  'It works inside the own OneDrive of the account alone, and without asking the person. A SharePoint library, a folder that others can open or more files need cec_share_files, where the person approves on a card. Files of a personal account can only be copied to a work account, and with that tool alone. A name that is in use in the folder is refused: nothing is replaced and nothing gets another name. Folders, notebooks and shortcuts are not taken.';

/** cec_copy_files. It exists only on a copy with the file tools switched on: see `createApp`. */
export function copyFilesTool(graph: GraphClient, jobs: FileJobs): WriteTool {
  return {
    kind: 'write',
    guarded: false,
    isFileTool: true,
    labels: { destructiveHint: false, openWorldHint: false },
    name: 'cec_copy_files',
    title: 'Files: copy',
    description: `Copies up to ${MAX_FILES} files into a private folder of the same OneDrive. ${LIMITS} Only the latest version of a file goes, and the copy gets the access of its new folder. Microsoft makes the copy after this call: cec_file_job tells when it is there.`,
    input: inputOf('copy'),
    required: ['files', 'folder'],
    problemWith,
    plan: planner(graph, copyKind(graph, jobs)),
  };
}

/** cec_move_files. It exists only on a copy with the file tools switched on: see `createApp`. */
export function moveFilesTool(graph: GraphClient): WriteTool {
  return {
    kind: 'write',
    guarded: false,
    isFileTool: true,
    labels: { openWorldHint: false },
    name: 'cec_move_files',
    title: 'Files: move',
    description: `Moves up to ${MAX_FILES} files into another private folder of the same OneDrive. ${LIMITS} Moving a file out of a folder that others can open needs cec_share_files as well.`,
    input: inputOf('move'),
    required: ['files', 'folder'],
    problemWith,
    plan: planner(graph, moveKind(graph)),
  };
}
