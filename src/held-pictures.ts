import { createHash, randomBytes } from 'node:crypto';
import { createReadStream } from 'node:fs';
import { readFile } from 'node:fs/promises';
import { pictureOf, type Picture } from './accounts/signature.js';
import { LASTS, newTempFile, startEmpty, type TempFile } from './temp-files.js';

const MB = 1024 * 1024;
/** The most that one picture may be, and all of a person together. */
export const MAX_PICTURE_BYTES = 25 * MB;
/** The most that wait for all persons together, so that nobody fills the app's disk. */
const MAX_BYTES_IN_ALL = 100 * MB;
const MOST_WAITING = 10;
const MOST_PIXELS = 12_000;

export const NO_PICTURE = 'This is not a PNG or JPG picture. Nothing was kept.';
/** It says nothing of other persons. */
const NO_ROOM = 'The connector has no room for another picture now. Try again later. Nothing was kept.';
const NO_DISK = 'The connector has no temporary disk now, and pictures between the lines need it. Nothing was kept.';

/** Whose it is: it works for this person and this very Microsoft account alone. */
export interface Owner {
  personId: string;
  identity: string;
}

export interface HeldPicture extends Owner {
  /** What Claude calls it by. Never in a log, and it leads to no address. */
  readonly id: string;
  readonly size: number;
  sha256: string;
  readonly until: number;
  /** The file at Microsoft that it was fetched from, with its version. Undefined for one that was handed over. */
  readonly source?: string;
  file?: TempFile;
  /** What it is, by its own content. Undefined until all of it has arrived. */
  shape?: { type: Picture['type']; width: number; height: number };
}

/**
 * The pictures that wait for an email, on the app's own temporary disk alone. Each is there for an hour at the most,
 * and what is known of it is in memory, so a restart ends all of them. No content is held in memory here.
 */
export class HeldPictures {
  readonly #folder: string;
  readonly #isUsable: boolean;
  /** By ID, those that have not arrived yet as well. */
  readonly #all = new Map<string, HeldPicture>();

  constructor(folder: string) {
    this.#folder = folder;
    this.#isUsable = startEmpty(folder);
  }

  /** Why this person can have no other picture of this size waiting, or undefined. */
  problemWith(personId: string, size: number): string | undefined {
    if (!this.#isUsable) return NO_DISK;
    const waiting = [...this.#all.values()].filter((each) => each.personId === personId && each.until > Date.now());
    const withThese = (pictures: Iterable<HeldPicture>) => [...pictures].reduce((sum, each) => sum + each.size, size);
    if (waiting.length < MOST_WAITING && withThese(waiting) <= MAX_PICTURE_BYTES) {
      // Here one whose hour is over counts as well, until it is off the disk.
      return withThese(this.#all.values()) <= MAX_BYTES_IN_ALL ? undefined : NO_ROOM;
    }
    const ids = waiting.filter(({ source }) => source === undefined).map(({ id }) => id);
    const fetched = waiting.length - ids.length;
    return [
      `At most ${MOST_WAITING} pictures and 25 MB of them can wait for one person at a time, and ${waiting.length} ${waiting.length === 1 ? 'waits' : 'wait'} already.`,
      ...(ids.length > 0 ? [`Handed over: ${ids.join(', ')}.`] : []),
      ...(fetched > 0 ? [`From links and emails: ${fetched}.`] : []),
      'Each goes once its email was sent or saved as a draft, or an hour after it was asked for. Nothing was kept.',
    ].join(' ');
  }

  /** Sets a place aside for a picture of this size. Gives why not where there is none. */
  async add(owner: Owner, size: number, sha256: string, source?: string): Promise<(HeldPicture & { file: TempFile }) | string> {
    const problem = this.problemWith(owner.personId, size);
    if (problem !== undefined) return problem;
    const { personId, identity } = owner;
    // Before the file is made, so that nothing here outlasts it.
    const held: HeldPicture = { personId, identity, size, sha256, source, id: randomBytes(18).toString('base64url'), until: Date.now() + LASTS };
    // Set aside before anything is waited for, so that two calls at once do not both have the last place.
    this.#all.set(held.id, held);
    const file = await newTempFile(this.#folder, size, () => this.#all.delete(held.id));
    if (!file) {
      this.#all.delete(held.id);
      return NO_DISK;
    }
    return Object.assign(held, { file });
  }

  /** Looks at one that has arrived. False where it is no picture that can be taken. */
  async arrived(held: HeldPicture): Promise<boolean> {
    const bytes = await this.bytes(held);
    const shape = bytes && pictureOf(bytes);
    const isTaken = shape !== undefined && [shape.width, shape.height].every((pixels) => pixels >= 1 && pixels <= MOST_PIXELS);
    if (isTaken) {
      held.shape = shape;
      // To the end, so that `from` gives the one that arrived first: of two fetched at once the same one stays for both.
      if (this.#all.delete(held.id)) this.#all.set(held.id, held);
    }
    return isTaken;
  }

  /** The one with this ID, only for whom it was made for and in its hour. */
  of({ personId, identity }: Owner, id: unknown): HeldPicture | undefined {
    const held = typeof id === 'string' ? this.#all.get(id) : undefined;
    return held && held.personId === personId && held.identity === identity && held.until > Date.now() ? held : undefined;
  }

  /** The one that was fetched from this very file before. */
  from({ personId, identity }: Owner, source: string): HeldPicture | undefined {
    return [...this.#all.values()].find((held) => held.source === source && held.shape && held.personId === personId && held.identity === identity && held.until > Date.now());
  }

  /** Whether the disk still has exactly what arrived. It holds none of it in memory. */
  async isWhole({ file, sha256 }: HeldPicture): Promise<boolean> {
    if (!file) return false;
    const hash = createHash('sha256');
    try {
      for await (const piece of createReadStream(file.path)) hash.update(piece as Buffer);
      return hash.digest('hex') === sha256;
    } catch {
      return false;
    }
  }

  /** Its content, for the one request that needs it. Undefined where it is gone or is not what arrived. */
  async bytes({ file, sha256, until }: HeldPicture): Promise<Buffer<ArrayBuffer> | undefined> {
    if (!file || until <= Date.now()) return undefined;
    const bytes = await readFile(file.path).catch(() => undefined);
    return bytes && createHash('sha256').update(bytes).digest('hex') === sha256 ? bytes : undefined;
  }

  async remove(pictures: readonly HeldPicture[]): Promise<void> {
    for (const { file } of pictures) await file?.remove();
  }
}
