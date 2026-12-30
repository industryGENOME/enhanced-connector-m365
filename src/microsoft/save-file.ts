import type { AccountStore, LinkedAccount } from '../accounts/store.js';
import type { AuditLog, AuditRow, OpenRow } from '../guardrails/audit.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { LASTS, type TempFiles } from '../temp-files.js';
import { NotBegun, ToolFailure, type ToolResult, type WriteTool } from '../tools.js';
import { privateFolder, whyNot } from './copy-move.js';
import { drivePath, readItemId, TOP, writeItemId, type ItemId } from './drive.js';
import type { FileClient } from './file-client.js';
import { askForJob, type FileJobs } from './file-jobs.js';
import { reasonOf, type GraphClient } from './graph.js';
import { isFileName, takesOnly } from './input.js';
import { accountNow, isTooLarge, logSaved, MAX_BYTES, MAX_SIZE, UNSURE } from './saving-jobs.js';
import type { SavingWords } from './saving-words.js';
import { isChecksum, NOT_CHECKSUM, type Upload as Incoming, type Uploads } from './uploads.js';

const TOOL = 'cec_save_file';

const NOTHING = 'Nothing was saved.';
const NEWER = `A newer address ended the one for this file before all of it had arrived. ${NOTHING}`;
const TOO_LATE = `The address ended before the whole file had arrived. ${NOTHING} Call ${TOOL} again for a new one.`;
const OTHER_CONTENT = `What arrived does not have the checksum that was given. ${NOTHING} Call ${TOOL} again for a new address.`;
const NOT_KEPT = `The connector could not keep a piece of the file. ${NOTHING}`;
const SAVING = 'The whole file has arrived and is being saved now. Ask again in a moment.';

/** One file that is to be saved. */
interface Upload {
  /** How it comes in. */
  incoming: Incoming;
  personId: string;
  account: LinkedAccount;
  /** The folder as Claude named it. Undefined for the top. */
  folder: ItemId | undefined;
  /** Microsoft's ID of that folder. */
  folderId: string;
  name: string;
  size: number;
  sha256: string;
  /** What became of it, once that is known. */
  end?: ToolResult;
}

/** What is wrong with the arguments, or undefined. Never repeats any of what it was given. */
function problemWith({ folder, name, size, sha256, ...others }: Record<string, unknown>): string | undefined {
  if (Object.keys(others).length > 0) return takesOnly(['alias', 'folder', 'name', 'size', 'sha256'], true);
  if (folder !== TOP && !readItemId(folder)) return `"folder" must be "${TOP}", or the ID of a folder exactly as cec_find_files gives it.`;
  if (!isFileName(name)) {
    return '"name" must be a plain file name of at most 255 characters, without any of " * : < > ? / \\ | or a line break, without a space at either end and without a dot at the end.';
  }
  if (!Number.isInteger(size) || Number(size) < 1 || isTooLarge(Number(size))) return `"size" must be the size of the file in bytes: a whole number from 1 to ${MAX_BYTES}, which is 237 MB.`;
  return isChecksum(sha256) ? undefined : NOT_CHECKSUM;
}

export interface FileSavesDeps {
  uploads: Uploads;
  graph: GraphClient;
  client: FileClient;
  jobs: FileJobs;
  temp: TempFiles;
  accounts: AccountStore;
  audit: AuditLog;
  words: SavingWords;
}

/**
 * Saving a file from Claude's workspace. The tool gives an address for one file. The pieces come there in
 * order and wait on the app's own disk. When all are there and the checksum is right, the file goes to Microsoft in one
 * request, after the last piece was answered, and cec_file_job tells what became of it.
 */
export class FileSaves {
  /** The last one of each person. */
  readonly #uploads = new Map<string, Upload>();
  readonly #deps: FileSavesDeps;

  constructor(deps: FileSavesDeps) {
    this.#deps = deps;
  }

  /** cec_save_file. It exists only on a copy that saves files: see `createApp`. */
  tool(): WriteTool {
    const { saveFirst, noDisk } = this.#deps.words;
    return {
      kind: 'write',
      guarded: false,
      isFileTool: true,
      labels: { destructiveHint: false, openWorldHint: false },
      name: TOOL,
      title: 'Files: save from Claude',
      description: [
        "Saves a file from your workspace as a new file in the account's own OneDrive.",
        `It gives an address for this one file and a program to run in your workspace, which sends it there in pieces. At most ${MAX_SIZE}, and one file at a time.`,
        'The address lasts one hour and works once, and a new one ends the last. The connector saves the file by itself when all of it has arrived: cec_file_job tells when it is there.',
        `It saves into a private folder alone, and without asking the person. ${saveFirst}`,
        'A name that is in use in the folder is refused: nothing is replaced and nothing gets another name.',
      ].join(' '),
      input: {
        folder: { type: 'string', description: `The folder it goes to: its ID exactly as cec_find_files gave it, or "${TOP}" for the top of the account's own OneDrive.` },
        name: { type: 'string', description: 'What the file is to be called there, with its ending.' },
        size: { type: 'integer', minimum: 1, maximum: MAX_BYTES, description: `The size of the file in bytes, at most ${MAX_SIZE}.` },
        sha256: { type: 'string', description: 'The SHA-256 checksum of the file, as 64 lowercase hexadecimal digits.' },
      },
      required: ['folder', 'name', 'size', 'sha256'],
      problemWith,
      plan: async (account, args, personId) => {
        if (!this.#deps.temp.isUsable) return { refused: noDisk.unusable };
        const folder = readItemId(args.folder);
        const name = String(args.name);
        const looked = await privateFolder(this.#deps.graph, personId, account, folder, [{ name }], NOTHING, saveFirst);
        if ('refused' in looked) return looked;
        const { id: folderId } = looked.target;
        const wanted = { personId, account, folder, folderId, name, size: Number(args.size), sha256: String(args.sha256) };
        return {
          itemIds: [folderId],
          summary: `save a file from Claude in the OneDrive of "${account.alias}"`,
          run: async () => ({ itemIds: [folderId], text: await this.#begin(wanted) }),
        };
      },
    };
  }

  /** Sets a place on the disk aside and gives what Claude is told: the address, in the program that uses it. */
  async #begin(wanted: Pick<Upload, 'personId' | 'account' | 'folder' | 'folderId' | 'name' | 'size' | 'sha256'>): Promise<string> {
    const { temp, jobs, uploads, words } = this.#deps;
    const { personId, account, size, sha256 } = wanted;
    const old = this.#uploads.get(personId)?.incoming;
    // One that has arrived is being saved, and goes on.
    if (old && old.next < old.size) await uploads.drop(old, old.until > Date.now() ? NEWER : TOO_LATE);
    // Before the place is set aside, so that the address never outlasts the copy.
    const until = Date.now() + LASTS;
    const file = await temp.open(personId, size);
    if (typeof file === 'string') throw new NotBegun(`${words.noDisk[file]} ${NOTHING}`, `no temporary file: ${file}`);
    const incoming = uploads.open({
      size,
      sha256,
      file,
      until,
      words: { late: TOO_LATE, otherContent: OTHER_CONTENT, notKept: NOT_KEPT },
      onWhole: () => void this.#save(upload),
      onDropped: (why) => {
        if (this.#uploads.get(personId) === upload) this.#uploads.delete(personId);
        upload.end = { itemIds: [], text: why };
      },
    });
    const upload: Upload = { ...wanted, incoming };
    // The address of one that was saved ends with the new one.
    const last = this.#uploads.get(personId);
    if (last) uploads.forget(last.incoming);
    this.#uploads.set(personId, upload);
    const ask = askForJob(jobs.add(personId, account, { tell: () => this.#tell(upload) }));
    return [
      'The address is ready for this one file, for one hour and one use. Save the program below as send.py in your workspace and run: python3 send.py <the file>.',
      'If it says that it is not finished, run the same command again. When the whole file has arrived the connector saves it by itself.',
      `${ask} Tell the person that it is saved only once cec_file_job says so. If the program stops, tell the person what it printed, and do not try another way.\n\n${uploads.programFor(incoming, ask)}`,
    ].join(' ');
  }

  #tell({ end, incoming: { next, size, until } }: Upload): ToolResult {
    if (end) return end;
    if (next === size) return { itemIds: [], text: SAVING };
    if (until <= Date.now()) return { itemIds: [], text: TOO_LATE };
    return { itemIds: [], text: `${next} of ${size} bytes have arrived. Nothing was saved yet. If the program is not running, run the same command again.` };
  }

  /** Gives the whole file to Microsoft, under an audit row of its own, and deletes the copy whatever became of it. */
  async #save(upload: Upload): Promise<void> {
    const { personId, account, folderId, incoming, size } = upload;
    const { file } = incoming;
    const row: AuditRow = { tool: TOOL, alias: account.alias, itemIds: [folderId], outcome: 'failed', confirmCodeUsed: false, approval: 'none' };
    const started = Date.now();
    let open: OpenRow | undefined;
    let end: ToolResult;
    try {
      open = await this.#deps.audit.begin(personId, row);
      end = await this.#put(upload, row);
      if (row.outcome === 'done') logSaved('Saved a file from Claude', size, started);
    } catch (error) {
      const explained = error instanceof ToolFailure ? error : undefined;
      console.error(`A file from Claude was not saved: ${explained?.reason ?? reasonOf(error)}`);
      end = { itemIds: [], text: explained?.text ?? `${open ? 'The connector failed before Microsoft was given the file.' : 'The audit log cannot be written.'} ${NOTHING}` };
    }
    await file.remove();
    try {
      await open?.end();
    } catch (error) {
      console.error(`The audit row of a file from Claude was not completed: ${reasonOf(error)}`);
    }
    upload.end = end;
  }

  /** Looks at everything again, because an hour may have gone by, and then asks Microsoft once. */
  async #put({ personId, account: linked, folder, name, incoming: { file } }: Upload, row: AuditRow): Promise<ToolResult> {
    const refuse = (outcome: AuditRow['outcome'], text: string, microsoftText?: string): ToolResult => {
      row.outcome = outcome;
      return { itemIds: [], text: `${text} ${NOTHING}`, microsoftText };
    };
    const allowed = (): LinkedAccount | ToolResult => {
      const now = accountNow(this.#deps.accounts, personId, linked, true);
      return 'why' in now ? refuse(now.outcome, now.why) : now;
    };
    const account = allowed();
    if (!('alias' in account)) return account;
    const looked = await privateFolder(this.#deps.graph, personId, account, folder, [{ name }], NOTHING, this.#deps.words.saveFirst);
    if ('refused' in looked) return refuse('refused-input', looked.refused, looked.microsoftText);
    const { pass, target } = looked;
    const still = allowed();
    if (!('alias' in still)) return still;

    let id: string;
    try {
      id = await this.#deps.client.save(pass, drivePath(target), name, file);
    } catch (error) {
      const { why, isCertain } = whyNot(error);
      throw new ToolFailure(isCertain ? `The file was not saved: ${why}. ${NOTHING}` : `${UNSURE} Nothing is tried again by itself.`, reasonOf(error));
    }
    row.outcome = 'done';
    row.itemIds = [id, target.id];
    return {
      itemIds: [id],
      text: `The file is saved as a new file in the OneDrive of "${linked.alias}".`,
      microsoftText: `${onOneLine(name)} · ID: ${writeItemId({ drive: target.drive, id })}`,
    };
  }
}
