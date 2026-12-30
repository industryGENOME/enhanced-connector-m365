import { randomUUID } from 'node:crypto';
import { mkdirSync, readdirSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { write } from '../files.js';
import type { AuditCopy } from './audit-copy.js';

/** The firm's period for client communication. */
const DEFAULT_RETENTION_YEARS = 5;

export type Outcome =
  | 'done'
  | 'previewed'
  | 'refused-tool'
  | 'refused-alias'
  | 'refused-read-only'
  /** The account is for files alone, and the tool is not a file tool. */
  | 'refused-files-only'
  /** The confirm code, the answer to the box or the card's one-time value is not good for this action. */
  | 'refused-code'
  /** The person was asked in the box, on the full page or on a card. */
  | 'asked'
  | 'declined'
  /** The person called it off in the chat, before they answered on the page. */
  | 'withdrawn'
  /** No yes and no no: nothing was done. */
  | 'not-answered'
  /** Not answered, and the email is in Drafts. */
  | 'saved-as-draft'
  /** The tool does not take what it was given. */
  | 'refused-input'
  /** It did not finish. For a write, part of it may have been done. */
  | 'failed';

/**
 * What one tool call leaves behind, and all of it. An alias or tool name the connector does not
 * know is null, because what Claude sent in its place could hold anything.
 */
export interface AuditRow {
  tool: string | null;
  alias: string | null;
  /** The other account, for files that come from one: it is only read. */
  fromAlias?: string;
  /** Microsoft's IDs of the items, never their names. */
  itemIds: string[];
  outcome: Outcome;
  confirmCodeUsed: boolean;
  /** How the person approved the action, if at all. */
  approval: 'none' | 'code' | 'box' | 'page' | 'card';
}

/** One row while its call runs. */
export interface OpenRow {
  /** Writes the row again as more is known. It throws when it cannot, and the call must then go no further. */
  save(): Promise<void>;
  /**
   * Writes it for the last time, with what became of the call. It throws when the app's own disk takes nothing. A locked
   * copy that does not take its line is no failure: what was done was done, and the line is owed.
   */
  end(): Promise<void>;
}

const dayOf = (date: Date) => date.toISOString().slice(0, 10);

/**
 * The audit log: a folder per UTC day in the state folder, holding one small file per tool call. A file of
 * its own lets the row be there before the tool does anything and be replaced whole when it ends, so a
 * crash or a full disk leaves a row that says `failed`, never none.
 *
 * Old rows go a whole day at a time, once all of that day is past the retention, so a row is never removed
 * early. It goes on the first tool call after that.
 *
 * With a `copy` each time a row is written there is a line in the locked copy as well.
 */
export class AuditLog {
  readonly #folder: string;
  readonly #retentionYears: number;
  readonly #microsoftAccountOf: (user: string) => string | undefined;
  readonly #copy: AuditCopy | undefined;
  #cleanedOn: string | undefined;
  #rows = 0;

  /** `microsoftAccountOf` gives the Microsoft account ID that ties a row to a person. */
  constructor(
    stateDir: string,
    microsoftAccountOf: (user: string) => string | undefined,
    retentionYears = DEFAULT_RETENTION_YEARS,
    copy?: AuditCopy,
  ) {
    // A wrong setting must not quietly delete the log.
    if (!Number.isInteger(retentionYears) || retentionYears < 1) {
      throw new Error('The audit retention must be a whole number of years, 1 or more');
    }
    this.#folder = join(stateDir, 'audit');
    this.#retentionYears = retentionYears;
    this.#microsoftAccountOf = microsoftAccountOf;
    this.#copy = copy;
    mkdirSync(this.#folder, { recursive: true, mode: 0o700 });
  }

  /** Whether each row also goes to the locked copy, which can take seconds. */
  get hasCopy(): boolean {
    return this.#copy !== undefined;
  }

  /**
   * Writes the call's row and gives the way to write it again. It throws when the row cannot be written, or the locked
   * copy does not take its line, and the call must then go no further. That is waited for, so other calls run meanwhile:
   * whatever must happen in one step has to come after it, in one step of its own. `user` is the connector's own ID for
   * the person. Their Microsoft account ID is the one at the start of the call, also when it is unlinked meanwhile.
   */
  async begin(user: string, row: AuditRow): Promise<OpenRow> {
    await this.#copy?.settle();
    const now = new Date();
    const time = now.toISOString();
    const day = join(this.#folder, dayOf(now));
    mkdirSync(day, { recursive: true, mode: 0o700 });
    // No colon: the Azure file share the folder is on does not take one in a name.
    // The number keeps rows of the same millisecond in their order.
    const number = String(this.#rows++).padStart(9, '0');
    const id = randomUUID();
    const name = `${time.slice(11).replaceAll(':', '-')}-${number}-${id}.json`;
    const file = join(day, name);
    const microsoftAccount = this.#microsoftAccountOf(user) ?? null;
    const copied = this.#copy?.begin(`${dayOf(now)}T${name}`, id);
    const content = () => ({ time, user, microsoftAccount, ...row });
    const save = async () => {
      // First, so that a stop in between leaves a line too many and never one too few.
      copied?.keep(content());
      try {
        write(file, content());
      } catch (error) {
        copied?.drop();
        throw error;
      }
      await copied?.send();
    };
    await save();
    this.#removeOld(now);
    return {
      save,
      end: async () => {
        // Its line is kept on the disk by the time this comes back, as above, and is then on its way.
        const isCopied = copied?.end(content());
        try {
          write(file, content());
        } finally {
          await isCopied;
        }
      },
    };
  }

  #removeOld(now: Date): void {
    const today = dayOf(now);
    if (this.#cleanedOn === today) return;
    const cutoff = new Date(now);
    cutoff.setUTCFullYear(cutoff.getUTCFullYear() - this.#retentionYears);
    for (const name of readdirSync(this.#folder)) {
      if (/^\d{4}-\d\d-\d\d$/.test(name) && name < dayOf(cutoff)) {
        rmSync(join(this.#folder, name), { recursive: true, force: true });
      }
    }
    this.#cleanedOn = today;
  }
}
