import { randomInt } from 'node:crypto';
import { mkdirSync, readdirSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { fileFor, read, removeExpired, write } from '../files.js';

const CODE_MINUTES = 10;
/** No 0, 1, I, L or O, which are easy to misread. */
const LETTERS = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';

interface PendingCode {
  personId: string;
  code: string;
  /** Hash of the exact action the code was shown for. */
  action: string;
  expiresAt: number;
}

const plain = (text: string) => text.toUpperCase().replace(/[^A-Z0-9]/g, '');

/**
 * The first of the two locks: one-time codes, each for one person and one exact action. They are
 * small files in the state folder, because the lean copy may sleep within a code's 10 minutes. `use` is
 * synchronous, so one code cannot be used twice at once; that rests on the one-replica cap.
 */
export class ConfirmCodes {
  readonly #folder: string;

  constructor(stateDir: string) {
    this.#folder = join(stateDir, 'confirm');
    mkdirSync(this.#folder, { recursive: true, mode: 0o700 });
  }

  issue(personId: string, action: string): string {
    removeExpired(this.#folder);
    const letters = Array.from({ length: 6 }, () => LETTERS[randomInt(LETTERS.length)]).join('');
    const code = `${letters.slice(0, 4)}-${letters.slice(4)}`;
    const expiresAt = Date.now() + CODE_MINUTES * 60_000;
    write(this.#file(personId, code), { personId, code, action, expiresAt } satisfies PendingCode);
    return code;
  }

  /** True when the code was given for this action and still holds. Either way it is used up. */
  use(personId: string, code: unknown, action: string): boolean {
    if (typeof code !== 'string') return false;
    const file = this.#file(personId, code);
    const pending = read<PendingCode>(file);
    rmSync(file, { force: true });
    return pending !== undefined && pending.action === action && pending.expiresAt > Date.now();
  }

  /** Cancels any of the person's codes that appear in text from Microsoft: such a code is never accepted. */
  cancelThoseIn(personId: string, text: string): void {
    const seen = plain(text);
    for (const name of readdirSync(this.#folder)) {
      const file = join(this.#folder, name);
      const pending = read<PendingCode>(file);
      if (pending?.personId === personId && seen.includes(plain(pending.code))) rmSync(file, { force: true });
    }
  }

  #file(personId: string, code: string): string {
    return fileFor(this.#folder, `${personId} ${code}`);
  }
}
