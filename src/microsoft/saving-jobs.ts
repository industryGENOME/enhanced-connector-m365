import type { AccountStore, LinkedAccount } from '../accounts/store.js';
import { inOneCall } from '../busy.js';
import type { AuditLog, AuditRow, OpenRow } from '../guardrails/audit.js';
import { CopyNotWritten } from '../guardrails/audit-copy.js';
import { onOneLine } from '../guardrails/untrusted.js';
import type { TempFiles, TempPlace } from '../temp-files.js';
import { NotBegun, ToolFailure, type Refusal, type ToolResult } from '../tools.js';
import { count, whyNot, type Target } from './copy-move.js';
import { drivePath, writeItemId, type ItemId } from './drive.js';
import type { FileClient } from './file-client.js';
import { askForJob, type FileJobs } from './file-jobs.js';
import { reasonOf } from './graph.js';
import type { SavingWords } from './saving-words.js';

const MB = 1024 * 1024;
/**
 * The most for one file that is saved, in bytes, and in words. We would allow 250 MB, but Microsoft did not take a file of
 * 262,144,000 bytes in one request. This is the largest that it took (measured on a work account on 2026-12-27).
 */
export const MAX_BYTES = 249_000_000;
export const MAX_SIZE = '237 MB (249,000,000 bytes)';
export const isTooLarge = (size: number) => size > MAX_BYTES;

/** Follows what became of one file of a job, for a pass that Microsoft does not give. */
export const NOT_SAVED = 'It was not saved.';
export const UNSURE = 'Microsoft did not say whether the file was saved. Look in the folder, with cec_find_files, before you do anything more.';

/** For L-10. No name, address or ID. */
export function logSaved(what: string, bytes: number, startedAt: number): void {
  const memory = Math.round(process.resourceUsage().maxRSS / 1024);
  console.log(`${what}: ${Math.ceil(bytes / MB)} MB in ${Math.round((Date.now() - startedAt) / 1000)} s. Most memory used so far: ${memory} MB`);
}

/**
 * The account as it is now, or why it can no longer be used for what it was looked at for. Linked anew it has another
 * secret, and nothing that was begun before is for that one. Only one that is to be changed must not be read-only.
 */
export function accountNow(
  accounts: AccountStore,
  personId: string,
  { alias, secretName }: LinkedAccount,
  isChanged: boolean,
): LinkedAccount | { outcome: AuditRow['outcome']; why: string } {
  const account = accounts.list(personId).find((each) => each.alias === alias && each.secretName === secretName);
  if (!account) return { outcome: 'refused-alias', why: `"${alias}" is no longer linked as it was when this was asked for.` };
  return isChanged && account.readOnly ? { outcome: 'refused-read-only', why: `"${alias}" is read-only now.` } : account;
}

/** One file that is to be saved as a new one. */
export interface NewFile {
  /** Microsoft's text, so only ever shown wrapped. */
  name: string;
  /** No more bytes than this come. */
  size: number;
  /** All of it, piece by piece, from this account as it is now. It throws unless all of it came. */
  fetch(from: LinkedAccount): AsyncIterable<Uint8Array>;
  /** Looks at everything again, once all of it is on the disk: where it goes now, or why it may not. */
  look(account: LinkedAccount, from: LinkedAccount): Promise<{ pass: string; target: Target } | Refusal>;
}

/** Files that are to be saved for one call or one press. */
interface Order {
  tool: string;
  /** The one that is changed. */
  account: LinkedAccount;
  /** The one they come from, where that is another. */
  from?: LinkedAccount;
  approval: AuditRow['approval'];
  /** Microsoft's ID of the folder, for the audit log. */
  folderId: string;
  files: readonly NewFile[];
}

/** One job while it runs, and what became of it. In memory alone. */
interface Progress extends Order {
  saved: ItemId[];
  /** Why it ended early, at the file after the last one that was saved. */
  stop?: { why: string; isCertain: boolean };
}

/** Says why a file was not saved, for what the job meets when it looks again. */
class Refused extends ToolFailure {
  constructor(
    readonly outcome: AuditRow['outcome'],
    why: string,
  ) {
    super(why, `a file of a job was not saved: ${outcome}`);
  }
}
/** Nobody knows whether the file is there. */
class Unsure extends ToolFailure {}

/** What cec_file_job tells. */
function tell({ account: { alias }, files, saved, stop }: Progress): ToolResult {
  const where = `in the OneDrive of "${alias}"`;
  const stateOf = (index: number) => {
    const id = saved[index];
    if (id) return `saved · ID: ${writeItemId(id)}`;
    if (index > saved.length) return 'not begun';
    if (!stop) return 'being saved now';
    return stop.isCertain ? 'not saved' : 'not certain';
  };
  const soFar = `${saved.length} of ${count(files)} ${saved.length === 1 ? 'is' : 'are'} saved ${where}.`;
  const text =
    saved.length === files.length
      ? `${files.length === 1 ? 'The file is saved as a new file' : `All ${files.length} files are saved as new files`} ${where}.`
      : stop
        ? `${soFar} It ended at the next one: ${stop.why} Nothing is tried again by itself.`
        : `${soFar} The next one is being saved now. Ask again in a moment.`;
  return { itemIds: saved.map(({ id }) => id), text, microsoftText: files.map(({ name }, index) => onOneLine(`${name}: ${stateOf(index)}`)).join('\n') };
}

export interface SavingJobsDeps {
  client: FileClient;
  jobs: FileJobs;
  temp: TempFiles;
  accounts: AccountStore;
  audit: AuditLog;
  words: SavingWords;
}

/**
 * Files that the connector fetches itself and saves as new ones: attachments, and files of the personal account for the work account.
 * They can take minutes, so they are saved after the call was answered, one after the other by way of the app's own disk,
 * and cec_file_job tells what became of each. A job holds the person's one place on that disk until it ends.
 */
export class SavingJobs {
  readonly #deps: SavingJobsDeps;

  constructor(deps: SavingJobsDeps) {
    this.#deps = deps;
  }

  /** Begins it, and gives what Claude is to ask. It throws when there is no place on the disk: then nothing is begun. */
  begin(personId: string, order: Order): string {
    const { temp, jobs, words } = this.#deps;
    const place = temp.take(personId, Math.max(...order.files.map(({ size }) => size)));
    if (typeof place === 'string') throw new NotBegun(`${words.noDisk[place]} Nothing was saved.`, `no temporary file: ${place}`);
    const progress: Progress = { ...order, saved: [] };
    const job = jobs.add(personId, order.account, { tell: () => tell(progress) });
    // It never throws. The call ends before it does, so its waiting is counted apart from that of the call.
    void inOneCall(() => this.#work(personId, progress, place));
    return askForJob(job);
  }

  /** Under one audit row of its own, which holds the ID of each file as soon as it is saved. */
  async #work(personId: string, progress: Progress, place: TempPlace): Promise<void> {
    const { tool, account, from, approval, folderId, files, saved } = progress;
    const row: AuditRow = {
      tool,
      alias: account.alias,
      ...(from ? { fromAlias: from.alias } : {}),
      itemIds: [folderId],
      outcome: 'failed',
      confirmCodeUsed: false,
      approval,
    };
    const startedAt = Date.now();
    let open: OpenRow | undefined;
    let bytes = 0;
    let stop: Progress['stop'];
    try {
      open = await this.#deps.audit.begin(personId, row);
      for (const file of files) {
        const { id, length } = await this.#save(personId, progress, file, place);
        saved.push(id);
        bytes += length;
        row.itemIds = [...saved.map((each) => each.id), folderId];
        // The next one is not begun when this cannot be written. After the last one its end says it all.
        if (saved.length < files.length) await open.save();
      }
      row.outcome = 'done';
      logSaved(`Saved ${count(files)} with ${tool}`, bytes, startedAt);
    } catch (error) {
      const explained = error instanceof ToolFailure ? error : undefined;
      if (error instanceof Refused) row.outcome = error.outcome;
      console.error(`A job of ${tool} ended early: ${explained?.reason ?? reasonOf(error)}`);
      const why = explained?.text ?? (open && !(error instanceof CopyNotWritten) ? 'the connector failed before Microsoft was given the file.' : 'the audit log cannot be written.');
      stop = { why, isCertain: !(error instanceof Unsure) };
    }
    place.release();
    try {
      await open?.end();
    } catch (error) {
      console.error(`The audit row of a job was not completed: ${reasonOf(error)}`);
    }
    // Last, so that what is told as ended has ended.
    progress.stop = stop;
  }

  /** Both accounts as they are now. */
  #accounts(personId: string, { account, from = account }: Order): { account: LinkedAccount; from: LinkedAccount } {
    const [into, source] = [accountNow(this.#deps.accounts, personId, account, true), accountNow(this.#deps.accounts, personId, from, false)];
    if ('why' in into) throw new Refused(into.outcome, into.why);
    if ('why' in source) throw new Refused(source.outcome, source.why);
    return { account: into, from: source };
  }

  /** Fetches one file, looks at everything again, because that can take minutes, and then asks Microsoft once. */
  async #save(personId: string, order: Order, wanted: NewFile, place: TempPlace): Promise<{ id: ItemId; length: number }> {
    const { client, words } = this.#deps;
    const { from } = this.#accounts(personId, order);
    const file = await place.open(wanted.size);
    if (!file) throw new ToolFailure(words.noDisk.unusable, 'no temporary file: unusable');
    try {
      let length = 0;
      try {
        for await (const piece of wanted.fetch(from)) {
          await file.append(piece);
          length += piece.length;
        }
      } catch (error) {
        if (error instanceof ToolFailure) throw error;
        throw new ToolFailure('it could not be fetched whole.', reasonOf(error));
      }
      const now = this.#accounts(personId, order);
      let looked: Awaited<ReturnType<NewFile['look']>>;
      try {
        looked = await wanted.look(now.account, now.from);
      } catch (error) {
        if (error instanceof ToolFailure) throw error;
        throw new ToolFailure('Microsoft did not give what the connector has to look at first.', reasonOf(error));
      }
      if ('refused' in looked) throw new Refused('refused-input', looked.refused);
      this.#accounts(personId, order);
      const { pass, target } = looked;
      try {
        // Its true length, which for an attachment is less than Exchange said.
        const id = await client.save(pass, drivePath(target), wanted.name, { path: file.path, size: length });
        return { id: { drive: target.drive, id }, length };
      } catch (error) {
        const { why, isCertain } = whyNot(error);
        throw isCertain ? new ToolFailure(`${why}.`, reasonOf(error)) : new Unsure(UNSURE, reasonOf(error));
      }
    } finally {
      await file.remove();
    }
  }
}
