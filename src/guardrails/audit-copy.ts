import { mkdirSync, readdirSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { read, write } from '../files.js';

/** The version of Azure's storage protocol that both requests are written for. */
const API_VERSION = '2023-11-03';
/** Azure takes 50,000 additions to one file. A restart adds one to a full file before it knows, so there is room left. */
const MOST_ADDITIONS = 49_000;
/** One line is tried this often. With the pauses in between that is less than 10 seconds in all. */
const TRIES = 3;
const TRY_MS = 3_000;
const PAUSES_MS = [100, 300];

/** Why the store took no line. Only the kind is ever logged, and never anything that the store said. */
class Failure extends Error {}
const LATE = 'it did not answer in time';
const NOT_KNOWN = 'it gave an answer that is not known';

const kindOf = (status: number) => (status === 401 || status === 403 ? 'it refused the app' : status >= 400 ? 'it answered with an error' : NOT_KNOWN);

/** The locked copy did not take a line, so whatever that line was for must not begin. */
export class CopyNotWritten extends Error {
  override name = 'CopyNotWritten';
}

export interface AuditStoreDeps {
  /** The address of one container and nothing else, which `readConfig` has checked. */
  container: string;
  /** The app's own pass for Azure's storage. It goes to that container and nowhere else, and no other pass goes there. */
  pass(): Promise<string>;
  fetch: typeof fetch;
}

/**
 * The store that can be locked. The app makes the file of the day where there is none and adds lines to it, and there is
 * no other request in here: none that writes over, reads or deletes. One addition at a time.
 */
export class AuditStore {
  readonly #deps: AuditStoreDeps;
  #day = '';
  /** A day goes on in a second file before the first is full. */
  #part = 1;
  /** Whether the file is known to be there. After a start that has to be found out. */
  #isThere = false;
  #additions = 0;

  constructor(deps: AuditStoreDeps) {
    this.#deps = deps;
  }

  /** Adds these lines in one piece, or says of which kind the failure was. They may be there all the same. */
  async add(lines: string): Promise<string | undefined> {
    let kind = LATE;
    for (let turn = 0; turn < TRIES; turn += 1) {
      const pause = PAUSES_MS[turn - 1];
      if (pause !== undefined) await new Promise<void>((resolve) => setTimeout(() => resolve(), pause));
      try {
        await this.#inTime((signal) => this.#try(lines, signal));
        return undefined;
      } catch (error) {
        kind = error instanceof Failure ? error.message : 'it could not be reached';
      }
    }
    return kind;
  }

  /** The time is for all of one try, the pass included, which cannot be called off. */
  async #inTime(work: (signal: AbortSignal) => Promise<void>): Promise<void> {
    const stopper = new AbortController();
    let end: NodeJS.Timeout | undefined;
    const late = new Promise<never>((_, reject) => {
      end = setTimeout(() => {
        reject(new Failure(LATE));
        stopper.abort();
      }, TRY_MS);
    });
    try {
      await Promise.race([work(stopper.signal), late]);
    } finally {
      clearTimeout(end);
    }
  }

  async #try(lines: string, signal: AbortSignal): Promise<void> {
    const day = new Date().toISOString().slice(0, 10);
    if (day !== this.#day) this.#goTo(day, 1);
    if (this.#additions >= MOST_ADDITIONS) this.#goTo(day, this.#part + 1);
    const file = `${this.#deps.container}/${day}${this.#part === 1 ? '' : `-${this.#part}`}.jsonl`;
    let pass: string;
    try {
      pass = await this.#deps.pass();
    } catch {
      throw new Failure('the app got no pass for it');
    }

    if (!this.#isThere) {
      const made = await this.#ask(file, pass, signal, { 'x-ms-blob-type': 'AppendBlob', 'if-none-match': '*' }, '');
      // The app may only add, so for a file that is there Azure answers 403 with this one code.
      const isThere = [409, 412].includes(made.status) || (made.status === 403 && made.headers.get('x-ms-error-code') === 'UnauthorizedBlobOverwrite');
      if (made.status !== 201 && !isThere) throw new Failure(kindOf(made.status));
      this.#isThere = true;
    }

    // Counted before the answer, which may get lost. Azure's own count is taken where it gives one.
    this.#additions += 1;
    const added = await this.#ask(`${file}?comp=appendblock`, pass, signal, {}, lines);
    if (added.status === 201) {
      const count = Number(added.headers.get('x-ms-blob-committed-block-count'));
      if (Number.isInteger(count) && count > 0) this.#additions = count;
      return;
    }
    // Full before the app knew it: the next try goes on in the next file.
    if (added.status === 409 && added.headers.get('x-ms-error-code') === 'BlockCountExceedsLimit') this.#additions = MOST_ADDITIONS;
    if (added.status === 404) this.#isThere = false;
    throw new Failure(kindOf(added.status));
  }

  #goTo(day: string, part: number): void {
    this.#day = day;
    this.#part = part;
    this.#isThere = false;
    this.#additions = 0;
  }

  async #ask(address: string, pass: string, signal: AbortSignal, headers: Record<string, string>, body: string): Promise<Response> {
    // A try whose time is up must neither ask any more nor change what the next one goes by.
    const stopIfLate = () => {
      if (signal.aborted) throw new Failure(LATE);
    };
    stopIfLate();
    const answer = await this.#deps.fetch(address, {
      method: 'PUT',
      headers: { authorization: `Bearer ${pass}`, 'x-ms-version': API_VERSION, ...headers },
      body,
      // The pass goes to this container and nowhere else.
      redirect: 'error',
      signal,
    });
    stopIfLate();
    // Nobody reads what it says.
    void answer.body?.cancel().catch(() => undefined);
    return answer;
  }
}

/** The lines of one row that the store has not surely taken, in a small file of their own until it has. */
interface Row {
  file: string;
  unsent: string[];
  /** Whether no other line of it follows. */
  hasEnded: boolean;
}

interface Waiting {
  row: Row;
  line: string;
  /** Told once whether the store took it. Nobody waits for one that is owed from before. */
  tell?: (isWritten: boolean) => void;
}

/** One row of the audit log, as the locked copy sees it. */
export interface CopiedRow {
  /** Puts the next line on the app's own disk. Without that it is not sent, so that a stop on the way loses none. */
  keep(content: object): void;
  /** Takes the line back that was kept last, because the row itself could not be written. */
  drop(): void;
  /** Sends the line that was kept last, after all that are owed. It throws when the store does not take it. */
  send(): Promise<void>;
  /** Keeps and sends the last line of the row. It never fails: a line that is not taken is owed. */
  end(content: object): Promise<void>;
}

/** Higher than the number of any other line of a row, for one whose own number is lost. */
const LAST_NUMBER = 1_000_000;

/** What is in this file, or undefined where it cannot be read or `isRight` does not hold for it. */
function readRight<T>(file: string, isRight: (content: unknown) => content is T): T | undefined {
  try {
    const content = read<unknown>(file);
    return isRight(content) ? content : undefined;
  } catch {
    return undefined;
  }
}

/** Whether these are lines of the row with this ID, whole and at least one. */
const areLinesOf = (id: string) => (content: unknown): content is string[] =>
  Array.isArray(content) &&
  content.length > 0 &&
  content.every((line: unknown) => {
    if (typeof line !== 'string' || line.indexOf('\n') !== line.length - 1) return false;
    try {
      return (JSON.parse(line) as { id?: unknown } | null)?.id === id;
    } catch {
      return false;
    }
  });

const isRow = (content: unknown): content is object => {
  const { time, outcome, itemIds } = (content ?? {}) as Record<string, unknown>;
  return typeof time === 'string' && typeof outcome === 'string' && Array.isArray(itemIds);
};

/**
 * What is owed for one row after a start, from the small file `name` in `folder`. Where that is damaged it is the row
 * itself, which the app's own disk has under the same day and name in `rows`. Where that cannot be read either, a line
 * says that it is missing. Undefined for a file that the app did not make.
 */
function owedIn(folder: string, name: string, rows: string): string[] | undefined {
  const [, day, rest, clock, id] = /^(\d{4}-\d\d-\d\d)T((\d\d-\d\d-\d\d\.\d{3}Z)-\d+-([\da-f-]{36})\.json)$/.exec(name) ?? [];
  if (!day || !rest || !clock || !id) return undefined;
  const lines = readRight(join(folder, name), areLinesOf(id));
  if (lines) return lines;
  const time = `${day}T${clock.replaceAll('-', ':')}`;
  const row = readRight(join(rows, day, rest), isRow) ?? { time, outcome: 'missing' };
  return [`${JSON.stringify({ ...row, id, number: LAST_NUMBER })}\n`];
}

/**
 * Everything on its way to the locked copy. Lines go there in the order in which they were written. Where the
 * store does not take them they are owed: they go first the next time, and until then no new call begins.
 */
export class AuditCopy {
  readonly #store: Pick<AuditStore, 'add'>;
  readonly #folder: string;
  /** Oldest first. Those at the front may be under way. */
  readonly #waiting: Waiting[] = [];
  #isOwing = false;
  /** The work under way. It never fails. */
  #working: Promise<void> | undefined;

  constructor(stateDir: string, store: Pick<AuditStore, 'add'>) {
    this.#store = store;
    this.#folder = join(stateDir, 'audit-owed');
    mkdirSync(this.#folder, { recursive: true, mode: 0o700 });
    // Their names begin with the time of the row. One that ends in .new was never whole, and its row was not begun.
    for (const name of readdirSync(this.#folder).filter((each) => each.endsWith('.json')).sort()) {
      const file = join(this.#folder, name);
      const unsent = owedIn(this.#folder, name, join(stateDir, 'audit'));
      if (!unsent) {
        console.error('A file among the lines that are owed to the locked copy of the audit log is not one of the app');
        continue;
      }
      const row: Row = { file, unsent, hasEnded: true };
      this.#waiting.push(...unsent.map((line) => ({ row, line })));
    }
    if (this.#waiting.length === 0) return;
    this.#isOwing = true;
    void this.#work();
  }

  /** Before a call begins: writes what is owed, and throws when it still is afterwards. */
  async settle(): Promise<void> {
    if (!this.#isOwing) return;
    await this.#work();
    if (this.#isOwing) throw new CopyNotWritten();
  }

  /** `name` is that of the row's own file, with its day. `id` is the row's ID, and its lines count up from 0. */
  begin(name: string, id: string): CopiedRow {
    const row: Row = { file: join(this.#folder, name), unsent: [], hasEnded: false };
    let number = 0;
    const lineOf = (content: object) => `${JSON.stringify({ id, number, ...content })}\n`;
    return {
      keep: (content) => {
        write(row.file, [...row.unsent, lineOf(content)]);
        row.unsent.push(lineOf(content));
        number += 1;
      },
      drop: () => {
        row.unsent.pop();
        number -= 1;
        if (row.unsent.length > 0) return;
        try {
          rmSync(row.file, { force: true });
        } catch {
          // Then the disk takes nothing at all, and what stays there is only written once more.
        }
      },
      send: async () => {
        const isWritten = await new Promise<boolean>((tell) => {
          this.#waiting.push({ row, line: row.unsent.at(-1) as string, tell });
          void this.#work();
        });
        if (isWritten) return;
        // What it was for does not begin, so nothing has to follow. A line that does all the same is kept anew.
        row.hasEnded = true;
        throw new CopyNotWritten();
      },
      end: async (content) => {
        row.hasEnded = true;
        const line = lineOf(content);
        row.unsent.push(line);
        try {
          write(row.file, row.unsent);
        } catch {
          // It is still sent, and owed for as long as the app runs.
          console.error('A line for the locked copy of the audit log could not be kept on the disk');
        }
        // Where something is owed the store was tried just now. This one goes with the rest at the next call.
        if (this.#isOwing) {
          this.#waiting.push({ row, line });
          return;
        }
        await new Promise<boolean>((tell) => {
          this.#waiting.push({ row, line, tell });
          void this.#work();
        });
      },
    };
  }

  #work(): Promise<void> {
    this.#working ??= this.#sendAll();
    return this.#working;
  }

  /** Sends whatever waits, together where there is more than one, until nothing waits or the store takes no more. */
  async #sendAll(): Promise<void> {
    // So that `#working` is set before any of this can end.
    await Promise.resolve();
    while (this.#waiting.length > 0) {
      const batch = [...this.#waiting];
      const failure = await this.#store.add(batch.map(({ line }) => line).join(''));
      if (failure !== undefined) {
        console.error(`The locked copy of the audit log was not written: ${failure}`);
        this.#isOwing = true;
        // Those that came meanwhile as well: nobody waits for longer than the tries of one line.
        for (const waiting of this.#waiting) {
          waiting.tell?.(false);
          waiting.tell = undefined;
        }
        break;
      }
      this.#waiting.splice(0, batch.length);
      this.#isOwing = false;
      for (const { row, line, tell } of batch) {
        this.#settled(row, line);
        tell?.(true);
      }
    }
    // In the same step as the last look at what waits, so that nothing can come in between and be left lying.
    this.#working = undefined;
  }

  /** The file goes once all of a row that has ended is there. Until then what it holds may be written twice, which does no harm. */
  #settled(row: Row, line: string): void {
    row.unsent.splice(row.unsent.indexOf(line), 1);
    if (!row.hasEnded || row.unsent.length > 0) return;
    try {
      rmSync(row.file, { force: true });
    } catch {
      console.error('A line that the locked copy of the audit log has is still kept as owed');
    }
  }
}
