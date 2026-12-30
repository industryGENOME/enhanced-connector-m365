import { createHash } from 'node:crypto';
import { vi } from 'vitest';
import { GRAPH, type Harness, type HarnessOptions } from './helpers.js';
import { WORK_DRIVE, jobIn } from './sample-finding.js';
import { connectedSharing } from './sample-sharing.js';

export const shaOf = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

/** The address in the program that Claude is given. */
export const addressIn = (text: string) => /"(https:[^"]+\/uploads\/[\w-]{43})"/.exec(text)?.[1] ?? 'no-address';

export const sendPiece = async (h: Harness, address: string, from: number | string, piece: Uint8Array) =>
  h.app.request(`${address}?from=${from}`, { method: 'PUT', body: Uint8Array.from(piece) });

/** For saving from Claude, with the folders of `connectedSharing` on both accounts. */
export async function connectedSaving(options: HarnessOptions = {}) {
  const sharing = await connectedSharing(options);
  const { h, tool } = sharing;
  const save = (bytes: Uint8Array, args: Record<string, unknown> = {}) =>
    tool('cec_save_file', { alias: 'work', folder: `${WORK_DRIVE}/to`, name: 'new.bin', size: bytes.length, sha256: shaOf(bytes), ...args });
  /** An address for this file, and the job that tells what became of it. */
  const addressFor = async (bytes: Uint8Array, args: Record<string, unknown> = {}) => {
    const { text } = await save(bytes, args);
    return { text, address: addressIn(text), job: jobIn(text) };
  };
  const progress = (job: string, alias = 'work') => tool('cec_file_job', { alias, job });
  /** What became of it, once the saving in the background has ended. */
  const outcome = (job: string, alias = 'work') =>
    vi.waitFor(
      async () => {
        const { text } = await progress(job, alias);
        if (text.includes('being saved now')) throw new Error('It is still being saved');
        return text;
      },
      { timeout: 10_000, interval: 5 },
    );
  /** Every request that put something at Microsoft Graph. */
  const puts = () => h.calls.filter(({ method, url }) => method === 'PUT' && url.startsWith(GRAPH));
  /** The new file of this name in the folder `to`, and what is in it. */
  const saved = (name = 'new.bin') => {
    const id = String(sharing.stub.children.get('to')?.find((each) => each.name === name)?.id);
    return { id, content: Buffer.from(sharing.stub.contents.get(id) ?? []) };
  };
  return { ...sharing, save, addressFor, progress, outcome, puts, saved };
}
