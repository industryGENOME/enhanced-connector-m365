import { mkdirSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { fileFor, read, removeExpired, write } from '../files.js';

/** What a one-time code stands for. */
export interface CodeGrant {
  clientId: string;
  codeChallenge: string;
  subject: string;
  expiresAt: number;
}

/** How long the previous refresh token is still accepted, for when Claude never got the reply. */
const RETRY_SECONDS = 60;

/** One connection to Claude: the IDs of the refresh tokens that may still work, and times. */
interface Family {
  current: string;
  /** The ID just before `current`, and when they changed over. Absent before the first renewal and in older records. */
  previous?: string;
  changedAt?: number;
  expiresAt: number;
}

/**
 * One-time codes and refresh-token state, kept as small files. Files, not a database, because the
 * token endpoint may make no outbound call. They hold hashes and IDs, never a code or
 * token.
 *
 * Two things Phase D must provide: the folder is on a mounted volume, or Claude has
 * to sign in again each time the lean copy sleeps; and the copy runs one replica at most. Every step
 * here is synchronous, so two requests cannot both use one code or both replace one refresh token, but
 * only within one process.
 */
export class GrantStore {
  readonly #codes: string;
  readonly #families: string;

  constructor(folder: string) {
    this.#codes = join(folder, 'codes');
    this.#families = join(folder, 'families');
    for (const path of [this.#codes, this.#families]) {
      mkdirSync(path, { recursive: true, mode: 0o700 });
      removeExpired(path);
    }
  }

  saveCode(code: string, grant: CodeGrant): void {
    removeExpired(this.#codes);
    write(fileFor(this.#codes, code), grant);
  }

  /** Returns the grant and removes it, so a code works once whatever happens next. */
  takeCode(code: string): CodeGrant | undefined {
    const file = fileFor(this.#codes, code);
    const grant = read<CodeGrant>(file);
    rmSync(file, { force: true });
    return grant && grant.expiresAt > Date.now() ? grant : undefined;
  }

  startFamily(familyId: string, tokenId: string, expiresAt: number): void {
    removeExpired(this.#families);
    write(fileFor(this.#families, familyId), { current: tokenId, expiresAt } satisfies Family);
  }

  /**
   * Uses a refresh token and returns the token ID the reply must carry; undefined means refused.
   * - The current token makes way for `nextTokenId`.
   * - The previous one, within 60 seconds of the change-over, is a retry. It gets the current ID again and
   *   nothing is written, so a retry does not extend the 60 seconds.
   * - Any other token is a replay: the family is removed and none of its refresh tokens works again.
   */
  rotate(familyId: string, usedTokenId: string, nextTokenId: string, expiresAt: number): string | undefined {
    const file = fileFor(this.#families, familyId);
    const family = read<Family>(file);
    const now = Date.now();
    if (!family || family.expiresAt <= now) {
      rmSync(file, { force: true });
      return undefined;
    }
    if (usedTokenId === family.current) {
      write(file, { current: nextTokenId, previous: usedTokenId, changedAt: now, expiresAt } satisfies Family);
      return nextTokenId;
    }
    const sinceChange = family.changedAt === undefined ? undefined : (now - family.changedAt) / 1000;
    if (usedTokenId === family.previous && sinceChange !== undefined && sinceChange <= RETRY_SECONDS) {
      return family.current;
    }
    rmSync(file, { force: true });
    // No token, token ID, person or client in this line.
    const when = sinceChange === undefined ? '' : ` ${Math.round(sinceChange)} s after the change-over`;
    console.error(`A used refresh token was sent again${when}: that connection to Claude was ended`);
    return undefined;
  }
}
