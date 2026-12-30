import { mkdirSync, mkdtempSync, readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, expect, test, vi } from 'vitest';
import { TempFiles, type TempFile } from '../../src/temp-files.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const MB = 1024 * 1024;
const newFolder = () => join(mkdtempSync(join(tmpdir(), 'cec-temp-')), 'files');
const opened = async (files: TempFiles, person: string, size: number) => {
  const file = await files.open(person, size);
  if (typeof file === 'string') throw new Error(file);
  return file;
};

test('K3-4: at the start whatever was left is deleted, and the folder is for the app alone', () => {
  const folder = newFolder();
  mkdirSync(join(folder, 'more'), { recursive: true });
  for (const name of ['left', join('more', 'left')]) writeFileSync(join(folder, name), 'x');
  expect(new TempFiles(folder).isUsable).toBe(true);
  expect(readdirSync(folder)).toEqual([]);
  expect(statSync(folder).mode & 0o777).toBe(0o700);
});

test('K3-4: pieces are kept in order, more than was said is refused, and nothing stays after the file is removed', async () => {
  const folder = newFolder();
  const files = new TempFiles(folder);
  const file = await opened(files, 'person', 6);
  await file.append(Buffer.from('abc'));
  await file.append(Buffer.from('def'));
  await expect(file.append(Buffer.from('g'))).rejects.toThrow();
  expect(readFileSync(file.path, 'utf8')).toBe('abcdef');
  expect(statSync(file.path).mode & 0o777).toBe(0o600);
  // Its name says nothing of the person.
  expect(file.path).not.toContain('person');
  await Promise.all([file.remove(), file.remove()]);
  expect(readdirSync(folder)).toEqual([]);
  await expect(file.append(Buffer.from('a'))).rejects.toThrow();
});

test('K3-4: each person has one file at a time, and all together at most 500 MB', async () => {
  const files = new TempFiles(newFolder());
  const [first, again] = await Promise.all([files.open('first', 250 * MB), files.open('first', 1)]);
  expect(again).toBe('busy');
  const second = await opened(files, 'second', 250 * MB);
  expect(await files.open('third', 1)).toBe('full');
  await (first as TempFile).remove();
  // A late second call for the old one does not free the place of the new one.
  const next = await opened(files, 'first', 250 * MB);
  await (first as TempFile).remove();
  expect(await files.open('first', 1)).toBe('busy');
  expect(await files.open('third', 1)).toBe('full');
  await second.remove();
  await next.remove();
  await (await opened(files, 'third', 500 * MB)).remove();
});

test('K5-2: a place is held for several files, one after the other, until it is given back', async () => {
  const folder = newFolder();
  const files = new TempFiles(folder);
  const place = files.take('person', 10);
  if (typeof place === 'string') throw new Error(place);
  for (const size of [10, 3]) {
    const file = await place.open(size);
    await file?.append(Buffer.alloc(size));
    expect(readdirSync(folder)).toHaveLength(1);
    await file?.remove();
    expect(readdirSync(folder)).toEqual([]);
    expect(await files.open('person', 1)).toBe('busy');
    expect(files.take('person', 1)).toBe('busy');
  }
  expect(files.take('other', 500 * MB)).toBe('full');
  place.release();
  const next = await opened(files, 'person', 1);
  // A late second call does not free the place of the next one.
  place.release();
  expect(await files.open('person', 1)).toBe('busy');
  await next.remove();
});

test('K3-4: a file is deleted after an hour by itself', async () => {
  const folder = newFolder();
  const files = new TempFiles(folder);
  vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] });
  const file = await opened(files, 'person', 10);
  await file.append(Buffer.from('abc'));
  vi.advanceTimersByTime(59 * 60_000);
  expect(readdirSync(folder)).toHaveLength(1);
  vi.advanceTimersByTime(60_000);
  await file.remove();
  expect(readdirSync(folder)).toEqual([]);
  expect(typeof (await files.open('person', 10))).toBe('object');
});

test('K3-4: where nothing can be written it says so once and gives no file', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const blocked = newFolder();
  writeFileSync(blocked, 'x');
  const files = new TempFiles(join(blocked, 'files'));
  expect(files.isUsable).toBe(false);
  expect(errors).toHaveBeenCalledTimes(1);
  expect(await files.open('person', 1)).toBe('unusable');
});
