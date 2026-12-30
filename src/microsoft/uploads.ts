import { createHash, randomBytes, type Hash } from 'node:crypto';
import { Hono } from 'hono';
import type { TempFile } from '../temp-files.js';
import { reasonOf } from './graph.js';

/** Where the pieces of a file come in. What follows is all that lets one in, so it is never logged. */
export const UPLOADS = '/uploads/';
const MB = 1024 * 1024;
const PIECE = 10 * MB;

export const isChecksum = (value: unknown): value is string => typeof value === 'string' && /^[0-9a-f]{64}$/.test(value);
export const NOT_CHECKSUM = '"sha256" must be 64 lowercase hexadecimal digits.';

/** A file that is to come, and what becomes of it. */
export interface Expected {
  readonly size: number;
  readonly sha256: string;
  readonly file: TempFile;
  /** When its address ends. */
  readonly until: number;
  /** What is said where it ends before all of it was taken in. */
  readonly words: { late: string; otherContent: string; notKept: string };
  /** False once nothing may come in any more, whatever the time: the address is then as one that never was. */
  isWanted?(): boolean;
  /** Looks at the whole file before the last piece is answered. Gives why it is not taken, or undefined. */
  check?(): Promise<string | undefined>;
  /** After the last piece was taken in. It is not waited for, and must not throw. */
  onWhole?(): void;
  /** It ended before all of it was taken in, and the file is being deleted. */
  onDropped?(why: string): void;
}

/** One file on its way from Claude's workspace, at an address of its own. In memory alone: a restart ends it. */
export interface Upload extends Expected {
  readonly id: string;
  /** Where the next piece starts: everything before it is on the disk. */
  next: number;
  readonly hash: Hash;
  /** While a piece is being taken in, so that there is never more than one of a file in memory. */
  isBusy: boolean;
}

/**
 * The one way that the pieces of a file come in from Claude's workspace, for cec_save_file and cec_hand_over_picture.
 * Each file has an address of its own. The pieces come there in order and wait on the app's own disk.
 */
export class Uploads {
  readonly #origin: string;
  /** By what the address ends with. */
  readonly #all = new Map<string, Upload>();

  constructor(origin: string) {
    this.#origin = origin;
  }

  open(expected: Expected): Upload {
    const upload: Upload = { ...expected, id: randomBytes(32).toString('base64url'), next: 0, hash: createHash('sha256'), isBusy: false };
    this.#all.set(upload.id, upload);
    return upload;
  }

  /** The program that sends this file. `ask` is what it says at the end of what comes next. */
  programFor = ({ id, size }: Upload, ask: string) => sender(`${this.#origin}${UPLOADS}${id}`, size, ask);

  /** Ends the address alone. */
  forget = ({ id }: Upload) => void this.#all.delete(id);

  /** Ends one that has not arrived in whole, and deletes what there is of it. */
  async drop(upload: Upload, why: string): Promise<void> {
    this.forget(upload);
    upload.onDropped?.(why);
    await upload.file.remove();
  }

  /** Undefined for an address that was never given, has ended or was replaced: all are answered alike. */
  #at(id: string): Upload | undefined {
    const upload = this.#all.get(id);
    if (!upload) return undefined;
    const isInTime = upload.until > Date.now();
    if (isInTime && upload.isWanted?.() !== false) return upload;
    if (upload.next < upload.size) void this.drop(upload, upload.words.late);
    return undefined;
  }

  routes(): Hono {
    const app = new Hono();
    const stateOf = ({ next, size }: Upload) => ({ next, size, done: next === size });
    const NOT_FOUND = { error: 'not_found' };

    // Also once the file has arrived, for a program that missed the last answer.
    app.get(`${UPLOADS}:id`, (c) => {
      const upload = this.#at(c.req.param('id'));
      return upload ? c.json(stateOf(upload)) : c.json(NOT_FOUND, 404);
    });

    app.put(`${UPLOADS}:id`, async (c) => {
      const id = c.req.param('id');
      const upload = this.#at(id);
      if (!upload || upload.next === upload.size) return c.json(NOT_FOUND, 404);
      const { next, size, file, hash, words } = upload;
      if (upload.isBusy || c.req.query('from') !== String(next)) return c.json(stateOf(upload), 409);
      const length = Math.min(PIECE, size - next);
      const refuse = async (why: string) => {
        await this.drop(upload, why);
        return c.json({ error: why }, 422);
      };
      upload.isBusy = true;
      try {
        const piece = await wholePiece(c.req.raw, length);
        if (!piece) return c.json(stateOf(upload), 400);
        let problem: unknown;
        await file.append(piece).catch((error: unknown) => (problem = error));
        // A newer address, or the end of the hour, may have ended this one meanwhile.
        if (this.#at(id) !== upload) return c.json(NOT_FOUND, 404);
        if (problem !== undefined) {
          console.error(`A piece of a file from Claude could not be kept: ${reasonOf(problem)}`);
          return await refuse(words.notKept);
        }
        hash.update(piece);
        if (next + length === size) {
          if (hash.digest('hex') !== upload.sha256) return await refuse(words.otherContent);
          const why = upload.check && (await upload.check());
          if (upload.check && this.#at(id) !== upload) return c.json(NOT_FOUND, 404);
          if (why !== undefined) return await refuse(why);
        }
        upload.next += length;
      } finally {
        upload.isBusy = false;
      }
      // In the background, so that the sender does not wait for Microsoft.
      if (upload.next === size) upload.onWhole?.();
      return c.json(stateOf(upload));
    });
    return app;
  }
}

/** The program Claude runs in its workspace. It stops by itself before a command there would be cut off. */
const sender = (address: string, size: number, ask: string) => `import json, os, sys, time, urllib.error, urllib.request
ADDRESS = "${address}"
SIZE = ${size}
PIECE = ${PIECE}
ASK = ${JSON.stringify(ask)}

def ask(method, address, data=None):
    headers = {"Content-Type": "application/octet-stream"} if data is not None else {}
    request = urllib.request.Request(address, data=data, method=method, headers=headers)
    with urllib.request.urlopen(request, timeout=200) as answer:
        return json.load(answer)

if os.path.getsize(sys.argv[1]) != SIZE:
    sys.exit("Stopped: the size of this file is not the one that was given. Nothing was sent.")
started, failures = time.time(), 0
with open(sys.argv[1], "rb") as file:
    while True:
        try:
            state = ask("GET", ADDRESS)
            while not state["done"] and time.time() - started < 90:
                file.seek(state["next"])
                state = ask("PUT", ADDRESS + "?from=" + str(state["next"]), file.read(PIECE))
                failures = 0
            break
        except urllib.error.HTTPError as error:
            if error.code in (404, 422):
                sys.exit("Stopped: the connector answered " + str(error.code) + " " + error.read().decode() + " " + ASK)
            problem = "the answer was " + str(error.code)
        except OSError as error:
            problem = str(error)
        failures += 1
        print("Trying again:", problem)
        if failures == 5:
            sys.exit("Stopped after 5 failures in a row. Run the same command again to go on.")
        time.sleep(2)
print(json.dumps(state))
print("The whole file arrived. " + ASK if state["done"] else "Not finished: run the same command again.")
`;

/** The piece, or undefined unless it has exactly this length. It stops at the first byte too many. */
async function wholePiece(request: Request, length: number): Promise<Buffer | undefined> {
  const parts: Uint8Array[] = [];
  let taken = 0;
  const reader = request.body?.getReader();
  try {
    for (let part = await reader?.read(); part && !part.done; part = await reader?.read()) {
      taken += part.value.length;
      if (taken > length) {
        await reader?.cancel();
        return undefined;
      }
      parts.push(part.value);
    }
  } catch {
    // The sender left in the middle of it.
    return undefined;
  }
  return taken === length ? Buffer.concat(parts) : undefined;
}
