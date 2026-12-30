import type { AccountStore, LinkedAccount } from '../accounts/store.js';
import type { FileChange } from '../guardrails/file-card.js';
import { quoted, senderOf } from '../guardrails/shown.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { NO_DISK, type TempFiles } from '../temp-files.js';
import { NotBegun, ToolFailure, type PlannedAction, type Refusal, type RunContext, type WriteTool } from '../tools.js';
import { changeAll, copyKind, count, listOf, moveKind, problemWithNames } from './copy-move.js';
import { drivePath, fewAtATime, filePermissions, isSameId, readItemId, TOP, type ItemId } from './drive.js';
import type { FileClient } from './file-client.js';
import type { FileJobs } from './file-jobs.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { takesOnly } from './input.js';
import { gistOf, looker, notAFile, onCard, type Looker, type Seen } from './look-at.js';
import { FROM_ALIAS, sourceAccount } from './other-account.js';
import { isTooLarge, MAX_SIZE, NOT_SAVED, type NewFile, type SavingJobs } from './saving-jobs.js';

/** On one card. No more, so that a person can still read it. */
const MAX_FILES = 50;
const TOOL = 'cec_share_files';
const ACTIONS: readonly unknown[] = ['copy', 'move', 'replace'] satisfies FileChange[];
const NOTHING = 'Nothing was changed.';
const AS_GIVEN = 'exactly as cec_find_files gives it';

/** What is wrong with the arguments, or undefined. Never repeats any of what it was given. */
function problemWith({ action, files, folder, replaces, from_alias: from, ...others }: Record<string, unknown>, { type }: LinkedAccount): string | undefined {
  if (Object.keys(others).length > 0) return takesOnly(['alias', 'action', 'files', 'folder', 'replaces', 'from_alias'], true);
  if (!ACTIONS.includes(action)) return '"action" must be "copy", "move" or "replace".';
  if (from !== undefined && action !== 'copy') return 'Files of another account can only be copied. Leave "from_alias" out, or use "action" "copy".';
  if (!Array.isArray(files) || files.length === 0 || files.length > MAX_FILES) return `"files" must be a list of 1 to ${MAX_FILES} file IDs: one card holds no more.`;
  const wrong = files.findIndex((file) => !readItemId(file));
  if (wrong >= 0) return `Entry ${wrong + 1} of "files" is not the ID of a file ${AS_GIVEN}.`;
  if (new Set(files).size < files.length) return 'A file is named twice in "files". Name each once.';
  if (action !== 'replace') {
    if (replaces !== undefined) return '"replaces" is only for "action" "replace". A copy or a move never replaces a file.';
    return folder === TOP || readItemId(folder) ? undefined : `"folder" must be "${TOP}", or the ID of a folder ${AS_GIVEN}.`;
  }
  if (type !== 'work') return 'A file in a personal OneDrive is never replaced. Offer the person to save the new one next to it, under another name.';
  if (folder !== undefined) return '"folder" is not for "action" "replace": the file stays where it is.';
  if (files.length > 1) return 'Replacing takes one file in "files": the one with the new content.';
  if (!readItemId(replaces)) return `"replaces" must be the ID of the file that gets the new content, ${AS_GIVEN}.`;
  return replaces === files[0] ? 'A file cannot be replaced by itself.' : undefined;
}

const accessFact = (isShared: boolean): [label: string, value: string] => [
  'Access',
  isShared ? 'Others can open this place. People there will be able to open it.' : 'Nobody else can open this folder.',
];

/** Why Microsoft did not take the new content, and whether it is certain that it did not. */
function whyNotReplaced(error: unknown, shownOn: RunContext['shownOn']): string | undefined {
  const status = error instanceof GraphError ? (error.status ?? 0) : 0;
  if (status === 412) return `The file has changed since the ${shownOn} showed it, so Microsoft did not replace it.`;
  if (status === 423) return 'Microsoft did not replace the file, because somebody has it open or locked.';
  // 408 says that the time ran out, and not that nothing was done.
  return status >= 400 && status < 500 && status !== 408 ? 'Microsoft refused the new content.' : undefined;
}

/** cec_share_files. It exists only on a copy with the file tools switched on: see `createApp`. */
export function shareFilesTool(graph: GraphClient, client: FileClient, jobs: FileJobs, temp: TempFiles, accounts: AccountStore, saving: SavingJobs): WriteTool {
  async function planTransfer(look: Looker, account: LinkedAccount, args: Record<string, unknown>, personId: string): Promise<PlannedAction | Refusal> {
    const wanted = (args.files as string[]).map((file) => readItemId(file) as ItemId);
    const into = await look.folder(readItemId(args.folder));
    if (!into) return { refused: `"folder" is not a folder that "${account.alias}" can use here. A notebook or a shortcut is not taken either.` };
    const { target, place } = into;
    const files: Seen[] = [];
    for (const [index, file] of (await fewAtATime(wanted, look.file)).entries()) {
      if (!file) return notAFile(account, `Entry ${index + 1} of "files"`);
      files.push(file);
    }

    const isMove = args.action === 'move';
    const stays = files.filter(({ drive }) => !isSameId(drive, target.drive));
    if (isMove && stays.length > 0 && stays.length < files.length) {
      return {
        refused: 'Microsoft can move only those of these files that are in the same OneDrive or library as the folder. Ask for them in two calls: these here can only be copied.',
        microsoftText: listOf(stays),
      };
    }
    // Microsoft cannot do it, so a copy is offered.
    const isOffer = isMove && stays.length > 0;
    const change = isMove && !isOffer ? 'move' : 'copy';

    const taken = await problemWithNames(graph, look.pass, target, files);
    if (taken) return taken;
    const { isPrivate, gist } = await look.access(target);
    const isShared = !look.isOwn(target) || !isPrivate;
    let leavesShared = false;
    if (change === 'move') {
      const from = [...new Set(files.map(({ parentId }) => parentId))];
      leavesShared =
        !look.isOwn(target) || (await fewAtATime(from, async (id) => id === undefined || !(await look.access({ drive: target.drive, id })).isPrivate)).includes(true);
    }

    const facts: [label: string, value: string][] = [
      ['Goes to', quoted(place)],
      accessFact(isShared),
      ...(change === 'copy' ? [['Copy', 'Only the latest version goes, and it gets the access of the new folder.'] as [string, string]] : []),
      ...(isOffer
        ? [['Not a move', 'Microsoft cannot move a file to another library, so this makes a copy. The original stays where it is, and you can delete it yourself.'] as [string, string]]
        : []),
      ...(leavesShared ? [['Leaves', 'Others can open the place where it is now. They may no longer be able to open it.'] as [string, string]] : []),
    ];
    const these = files.length === 1 ? 'this file' : `these ${files.length} files`;
    const summary = `${change} ${count(files)} with "${account.alias}"`;
    const kind = change === 'move' ? moveKind(graph) : copyKind(graph, jobs);
    return {
      itemIds: [...files.map(({ id }) => id), target.id],
      summary,
      boundIds: [target.drive, target.id, target.name, gist, ...files.map(gistOf)],
      cardTitle: `${change === 'move' ? 'Move' : 'Copy'} ${these}?`,
      shown: { action: summary, facts, fileChange: change, onCard: { files: files.map((file) => onCard(file)) } },
      run: () => changeAll(kind, personId, account, { pass: look.pass, files, target }, `with "${account.alias}"`),
    };
  }

  /** From the personal account to the work account, which Microsoft cannot do: the connector fetches each file and saves it as a new one. */
  async function planBring(source: LinkedAccount, account: LinkedAccount, args: Record<string, unknown>, personId: string): Promise<PlannedAction | Refusal> {
    if (!temp.isUsable) return { refused: NO_DISK.unusable };
    const wanted = (args.files as string[]).map((file) => readItemId(file) as ItemId);
    const folder = readItemId(args.folder);
    const look = await looker(graph, account, personId, NOTHING);
    if (folder && !look.isOwn(folder)) {
      return { refused: `Files of another account go into the own OneDrive of "${account.alias}" alone. From there this tool can copy them on, without "from_alias".` };
    }
    const theirs = await looker(graph, source, personId, NOTHING);
    const files: Seen[] = [];
    for (const [index, file] of (await fewAtATime(wanted, theirs.file)).entries()) {
      if (!file) return notAFile(source, `Entry ${index + 1} of "files"`);
      if (isTooLarge(file.size)) return { refused: `Entry ${index + 1} of "files" is larger than ${MAX_SIZE}.` };
      files.push(file);
    }
    /** Where they go, with all of it that must be the same at the press and before each file. */
    const placeNow = async (looking: Looker) => {
      const into = await looking.folder(folder);
      if (!into) return undefined;
      const access = await looking.access(into.target);
      return { ...into, isPrivate: access.isPrivate, gist: JSON.stringify([into.target, into.place, access.gist]) };
    };
    const into = await placeNow(look);
    if (!into) return { refused: `"folder" is not a folder that "${account.alias}" can use here. A notebook or a shortcut is not taken either.` };
    const { target, place, isPrivate, gist } = into;
    const taken = await problemWithNames(graph, look.pass, target, files);
    if (taken) return taken;

    const between = `from "${source.alias}" to "${account.alias}"`;
    const summary = `copy ${count(files)} ${between}`;
    const itemIds = [...files.map(({ id }) => id), target.id];
    const newsShownOn = (shownOn: RunContext['shownOn']) => files.map(
      (file): NewFile => ({
        name: file.name,
        size: file.size,
        async *fetch(from) {
          yield* client.stream(await graph.passFor(personId, from, filePermissions(from), NOT_SAVED), drivePath(file), file.size);
        },
        async look(now, from) {
          const seen = await (await looker(graph, from, personId, NOT_SAVED)).file(file);
          if (!seen || gistOf(seen) !== gistOf(file)) return { refused: `the file has changed since the ${shownOn} showed it.` };
          const looking = await looker(graph, now, personId, NOT_SAVED);
          const there = await placeNow(looking);
          if (there?.gist !== gist) return { refused: `the folder, or who can open it, has changed since the ${shownOn} showed it.` };
          return (await problemWithNames(graph, looking.pass, target, [file])) ?? { pass: looking.pass, target };
        },
      }),
    );
    return {
      itemIds,
      fromAlias: source.alias,
      summary,
      boundIds: [source.identity, gist, ...files.map(gistOf)],
      cardTitle: `Copy ${files.length === 1 ? 'this file' : `these ${files.length} files`} ${between}?`,
      shown: {
        action: summary,
        facts: [
          ['Comes from', `the OneDrive of ${senderOf(source)}`],
          ['Goes to', `${quoted(place)} of "${account.alias}"`],
          accessFact(!isPrivate),
          ['Copy', 'Only the latest version goes, and it gets the access of the new folder. The originals stay where they are.'],
        ],
        fileChange: 'bring',
        onCard: { files: files.map((file) => onCard(file, `of "${source.alias}", `)) },
      },
      run: async ({ shownOn }) => {
        const ask = saving.begin(personId, { tool: TOOL, account, from: source, approval: shownOn, folderId: target.id, files: newsShownOn(shownOn) });
        return { itemIds, text: `The connector is copying ${count(files)} ${between} now, one after the other. ${ask}`, microsoftText: `To the folder: ${onOneLine(target.name)}\n${listOf(files)}` };
      },
    };
  }

  /** The new content comes by way of the app's own disk, so that it is known to be whole before Microsoft is given any. */
  async function planReplace(look: Looker, account: LinkedAccount, args: Record<string, unknown>, personId: string): Promise<PlannedAction | Refusal> {
    if (!temp.isUsable) return { refused: NO_DISK.unusable };
    const [wanted, replaced] = [(args.files as string[])[0], args.replaces].map((id) => readItemId(id) as ItemId) as [ItemId, ItemId];
    if (!look.isOwn(wanted)) return { refused: `The new content must be a file in the own OneDrive of "${account.alias}".` };
    const [source, target] = [await look.file(wanted), await look.file(replaced)];
    if (!source) return notAFile(account, 'The entry of "files"');
    if (!target) return notAFile(account, '"replaces"');
    if (target.id === source.id) return { refused: 'A file cannot be replaced by itself.' };
    if (isTooLarge(source.size)) return { refused: `The new content may have at most ${MAX_SIZE}.` };
    const { gist } = await look.access(target);
    const shown = [gistOf(source), gistOf(target)];
    const summary = `replace the content of a file with "${account.alias}"`;
    const names = `The file: ${onOneLine(target.name)}\nThe new content is that of: ${onOneLine(source.name)}`;

    const run = async ({ shownOn }: RunContext) => {
      const file = await temp.open(personId, source.size);
      if (typeof file === 'string') throw new NotBegun(`${NO_DISK[file]} ${NOTHING}`, `no temporary file: ${file}`);
      try {
        try {
          for await (const piece of client.stream(look.pass, drivePath(source), source.size)) await file.append(piece);
        } catch (error) {
          throw new NotBegun(`The new content could not be fetched whole. ${NOTHING}`, reasonOf(error));
        }
        // Right before, because Microsoft's page does not say that it heeds If-Match here.
        let now: (Seen | undefined)[];
        try {
          now = await Promise.all([look.file(source), look.file(target)]);
        } catch (error) {
          throw new NotBegun(`Microsoft did not say whether the files are still as the ${shownOn} showed them. ${NOTHING}`, reasonOf(error));
        }
        if (now.some((each, index) => !each || gistOf(each) !== shown[index])) {
          throw new NotBegun(`One of the files has changed since the ${shownOn} showed it. ${NOTHING}`, 'a file changed before it was replaced');
        }
        try {
          await client.replace(look.pass, drivePath(target), target.eTag, file);
        } catch (error) {
          const why = whyNotReplaced(error, shownOn);
          if (why !== undefined) throw new NotBegun(`${why} ${NOTHING}`, reasonOf(error));
          throw new ToolFailure(
            'Microsoft did not say whether the file has the new content. Look at the file and its version history before you do anything more. Nothing is tried again by itself.',
            reasonOf(error),
          );
        }
      } finally {
        await file.remove();
      }
      return {
        itemIds: [target.id, source.id],
        text: `Replaced the content of the file with "${account.alias}". It is still the same file, with the same access, and the file that the new content came from stays.`,
        microsoftText: names,
      };
    };
    return {
      itemIds: [target.id, source.id],
      summary,
      boundIds: [gist, ...shown],
      cardTitle: 'Replace the content of this file?',
      shown: {
        action: summary,
        facts: [
          ['File', quoted(target.name)],
          ['Access', 'Everyone who can open this file now will see the new content.'],
          ['Versions', 'The earlier version stays in the version history at Microsoft.'],
        ],
        fileChange: 'replace',
        onCard: { files: [onCard(target, 'gets the new content, '), onCard(source, 'gives the new content and stays where it is, ')] },
      },
      run,
    };
  }

  const description = [
    'Prepares a card on which the person approves copying, moving or replacing files.',
    'This call only prepares it: nothing is done before the person presses the button on the card, and there is no other way to approve it.',
    `Use it for what cec_copy_files and cec_move_files may not do by themselves: a SharePoint library, a folder that others can open, moving out of either, and more than 10 files. One card holds up to ${MAX_FILES} files.`,
    'A name that is in use in the folder is refused. Microsoft cannot move a file to another library: then the card offers a copy, and the original stays.',
    `"replace" puts the content of one file of the own OneDrive, of at most ${MAX_SIZE}, into another file, which stays the same file. It is for a work account alone.`,
    `With "from_alias" it copies files of the personal account, of at most ${MAX_SIZE} each, into the own OneDrive of a work account. No file goes the other way. The connector makes these copies after the press: cec_file_job tells what became of each.`,
    'Folders, notebooks and shortcuts are not taken.',
  ].join(' ');
  return {
    kind: 'write',
    guarded: true,
    isCardOnly: true,
    isFileTool: true,
    labels: { openWorldHint: false },
    name: TOOL,
    title: 'Files: copy, move or replace with approval',
    description,
    onCard: description,
    input: {
      action: { type: 'string', enum: ACTIONS, description: 'What the card asks the person for.' },
      files: {
        type: 'array',
        items: { type: 'string' },
        minItems: 1,
        maxItems: MAX_FILES,
        description: 'The files to copy or move, each by its ID exactly as cec_find_files gave it. With "replace": the one file with the new content.',
      },
      folder: {
        type: 'string',
        description: `With "copy" and "move": the folder they go to, by its ID exactly as cec_find_files gave it, or "${TOP}" for the top of the account's own OneDrive.`,
      },
      replaces: { type: 'string', description: 'With "replace": the file that gets the new content, by its ID exactly as cec_find_files gave it.' },
      from_alias: { type: 'string', description: `Only with "copy", and only for files of another account. ${FROM_ALIAS}` },
    },
    required: ['action', 'files'],
    problemWith,

    async plan(account, args, personId) {
      const source = args.from_alias === undefined ? undefined : sourceAccount(accounts, personId, account, args.from_alias);
      if (source && 'refused' in source) return source;
      try {
        if (source) return await planBring(source, account, args, personId);
        const look = await looker(graph, account, personId, NOTHING);
        return await (args.action === 'replace' ? planReplace : planTransfer)(look, account, args, personId);
      } catch (error) {
        if (error instanceof ToolFailure) throw error;
        throw new ToolFailure(`Microsoft did not give what the connector has to look at first. ${NOTHING}`, reasonOf(error));
      }
    },
  };
}
