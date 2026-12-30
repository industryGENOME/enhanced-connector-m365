import { createHash } from 'node:crypto';
import { readdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

// The small JSON files in the state folder. None of them ever holds a token.

export const fileFor = (folder: string, id: string) =>
  join(folder, `${createHash('sha256').update(id).digest('hex')}.json`);

/** undefined when the file is missing or damaged: what it stood for is then gone. */
export function read<T>(file: string): T | undefined {
  try {
    return JSON.parse(readFileSync(file, 'utf8')) as T;
  } catch (error) {
    if (error instanceof SyntaxError || (error as NodeJS.ErrnoException).code === 'ENOENT') return undefined;
    throw error;
  }
}

export function write(file: string, value: unknown): void {
  const draft = `${file}.new`;
  writeFileSync(draft, JSON.stringify(value), { mode: 0o600 });
  renameSync(draft, file);
}

/** Clears a folder of files that each carry `expiresAt`. */
export function removeExpired(folder: string): void {
  for (const name of readdirSync(folder)) {
    const file = join(folder, name);
    // A draft or damaged file can only be left over from a stop in the middle of a write.
    const entry = name.endsWith('.new') ? undefined : read<{ expiresAt: number }>(file);
    if (!entry || entry.expiresAt <= Date.now()) rmSync(file, { force: true });
  }
}
