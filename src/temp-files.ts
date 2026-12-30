import { randomUUID } from 'node:crypto';
import { mkdirSync, rmSync, writeFileSync } from 'node:fs';
import { open, rm } from 'node:fs/promises';
import { join } from 'node:path';

const MOST_IN_ALL = 500 * 1024 * 1024;
/** How long a copy stays at the most. */
export const LASTS = 60 * 60_000;

/** A copy that is on its way to Microsoft. Whoever opened it removes it, whatever became of it. */
export interface TempFile {
  readonly path: string;
  readonly size: number;
  /** Adds to its end. It throws when that would make it larger than was said, and once the copy is gone. */
  append(bytes: Uint8Array): Promise<void>;
  /** Deletes the copy. Never throws, and may be called again. */
  remove(): Promise<void>;
}

/** The one place of a person on the disk, for several copies one after the other. */
export interface TempPlace {
  /** A copy of at most the size that the place was taken for. Undefined when it cannot be made. */
  open(size: number): Promise<TempFile | undefined>;
  /** Gives the place back. May be called again. */
  release(): void;
}

/** Why there is no temporary file, for Claude, on a copy with all file tools. */
export const NO_DISK = {
  unusable: 'The connector has no temporary disk now. Replacing a file, saving one from Claude, saving attachments and copying from another account need it. Copying and moving within one account work without it.',
  busy: 'Another file of this person is on its way already, or a job with several. Try again when that is done: cec_file_job tells. An address that nobody uses ends after an hour.',
  full: 'The temporary disk of the connector is full now. Try again later.',
};

const nameOf = (error: unknown) => (error instanceof Error ? error.name : 'unknown');

/** Whether the folder is there, empty, and can be written. */
export function startEmpty(folder: string): boolean {
  try {
    rmSync(folder, { recursive: true, force: true });
    // Not recursive: a folder that somebody else put there meanwhile is not used.
    mkdirSync(folder, { mode: 0o700 });
    const trial = join(folder, 'trial');
    writeFileSync(trial, 'x');
    rmSync(trial);
    return true;
  } catch (error) {
    console.error(`The temporary folder cannot be written, so the tools that need it refuse: ${nameOf(error)}`);
    return false;
  }
}

/**
 * The app's temporary copies of files, in a folder of their own on its own disk, never in the state folder. One
 * for each person and 500 MB in all. Each is deleted when it is done with, after an hour at the latest, and when the app
 * starts. Its name is random, so nothing here tells what it is or whose.
 */
export class TempFiles {
  /** Tried once, at the start. */
  readonly isUsable: boolean;
  readonly #folder: string;
  /** By person, how many bytes were set aside. */
  readonly #sizes = new Map<string, number>();

  constructor(folder: string) {
    this.#folder = folder;
    this.isUsable = startEmpty(folder);
  }

  /**
   * Sets a person's place aside, for copies of at most this size, until it is released. `unusable`: nothing can be written,
   * now or since the start. `busy`: this person has a file on its way already. `full`: it would be more than 500 MB.
   */
  take(personId: string, size: number): TempPlace | 'unusable' | 'busy' | 'full' {
    if (!this.isUsable) return 'unusable';
    if (this.#sizes.has(personId)) return 'busy';
    if ([...this.#sizes.values()].reduce((sum, each) => sum + each, size) > MOST_IN_ALL) return 'full';
    // Set aside before anything is waited for, so that two calls at once cannot both have it.
    this.#sizes.set(personId, size);
    let isTaken = true;
    return {
      open: (each) => this.#make(each),
      release: () => {
        if (isTaken) this.#sizes.delete(personId);
        isTaken = false;
      },
    };
  }

  /** The same for one copy, which gives the place back when it is removed. */
  async open(personId: string, size: number): Promise<TempFile | 'unusable' | 'busy' | 'full'> {
    const place = this.take(personId, size);
    if (typeof place === 'string') return place;
    const file = await this.#make(size, place.release);
    if (file) return file;
    place.release();
    return 'unusable';
  }

  #make = (size: number, onRemoved?: () => void) => newTempFile(this.#folder, size, onRemoved);
}

/** A copy of this size in this folder. It deletes itself after an hour. Undefined when it cannot be made. */
export async function newTempFile(folder: string, size: number, onRemoved: () => void = () => undefined): Promise<TempFile | undefined> {
  const path = join(folder, randomUUID());
  const handle = await open(path, 'wx', 0o600).catch((error: unknown) => {
    console.error(`A temporary file could not be made: ${nameOf(error)}`);
  });
  if (!handle) return undefined;

  let length = 0;
  let removal: Promise<void> | undefined;
  const removeNow = async () => {
    clearTimeout(end);
    try {
      await handle.close();
    } catch (error) {
      console.error(`A temporary file could not be closed: ${nameOf(error)}`);
    }
    try {
      await rm(path, { force: true });
    } catch (error) {
      console.error(`A temporary file could not be deleted: ${nameOf(error)}`);
    }
    onRemoved();
  };
  const remove = () => (removal ??= removeNow());
  const end = setTimeout(() => void remove(), LASTS);
  end.unref();
  return {
    path,
    size,
    async append(bytes) {
      if (removal) throw new Error('The temporary file is gone');
      if (length + bytes.length > size) throw new Error('A temporary file would be larger than was said');
      length += bytes.length;
      await handle.appendFile(bytes);
    },
    remove,
  };
}
