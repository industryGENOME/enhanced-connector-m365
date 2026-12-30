import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, expect, test, vi } from 'vitest';
import { HeldPictures } from '../../src/held-pictures.js';
import { callCard, keyOf, textOf } from '../sample-card.js';
import { quiet } from '../sample-hostile.js';
import { pathIn } from '../sample-page.js';
import { AROUND, askFor, CHART, connectedPictures, MB, photo } from '../sample-pictures.js';
import { ORIGINAL_ID } from '../sample-reply.js';
import { sendPiece, shaOf } from '../sample-saving.js';

// What the review of phase B2 found that no test would have noticed (A-149, B3-4).
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const HOUR = 60 * 60_000;
const newHeld = () => new HeldPictures(join(mkdtempSync(join(tmpdir(), 'cec-held-')), 'pictures'));
const owner = (personId: string) => ({ personId, identity: 'the same account' });
const isPlace = (each: unknown) => typeof each !== 'string';

test('T-D1: places that are asked for at the very same time never pass a limit of a person or of all', async () => {
  const all = newHeld();
  for (const person of ['a', 'b', 'c']) expect(isPlace(await all.add(owner(person), 25 * MB, 'x'))).toBe(true);
  const last = await Promise.all(['d', 'e'].map((person) => all.add(owner(person), 25 * MB, 'x')));
  expect(last.map(isPlace)).toEqual([true, false]);
  expect(last[1]).toBe('The connector has no room for another picture now. Try again later. Nothing was kept.');

  const many = newHeld();
  const eleven = await Promise.all(Array.from({ length: 11 }, () => many.add(owner('a'), 1, 'x')));
  expect(eleven.filter(isPlace)).toHaveLength(10);
  const large = newHeld();
  const two = await Promise.all([20, 6].map((size) => large.add(owner('a'), size * MB, 'x')));
  expect(two.map(isPlace)).toEqual([true, false]);
});

test('T-C2: pictures from links and emails count for the person too', async () => {
  const held = newHeld();
  await held.add(owner('a'), 1, 'x', 'a file at Microsoft');
  for (let count = 0; count < 9; count += 1) await held.add(owner('a'), 1, 'x');
  expect(held.problemWith('a', 1)).toContain('From links and emails: 1.');
  expect(held.problemWith('b', 1)).toBeUndefined();
});

test('T-C3: another person with the very same Microsoft account cannot use a picture', async () => {
  const held = newHeld();
  const picture = await held.add(owner('a'), CHART.length, shaOf(CHART), 'a file at Microsoft');
  if (typeof picture === 'string') throw new Error(picture);
  await picture.file.append(CHART);
  expect(await held.arrived(picture)).toBe(true);
  expect(held.of(owner('a'), picture.id)).toBe(picture);
  expect(held.from(owner('a'), 'a file at Microsoft')).toBe(picture);
  expect(held.of(owner('b'), picture.id)).toBeUndefined();
  expect(held.from(owner('b'), 'a file at Microsoft')).toBeUndefined();
});

test('T-C5: of the same picture fetched twice at once, the one that arrived first is found by both', async () => {
  const held = newHeld();
  const [first, second] = await Promise.all([1, 2].map(() => held.add(owner('a'), CHART.length, shaOf(CHART), 'the same')));
  if (typeof first !== 'object' || typeof second !== 'object') throw new Error('no place');
  for (const each of [second, first]) {
    await each.file.append(CHART);
    await held.arrived(each);
    expect(held.from(owner('a'), 'the same')).toBe(second);
  }
});

test('T-C3: a picture stays for its whole hour, and not longer', async () => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.now() });
  const picture = await newHeld().add(owner('a'), 10, 'x');
  if (typeof picture === 'string') throw new Error(picture);
  vi.advanceTimersByTime(HOUR - 1000);
  // The deletion marks the file at once, before it is off the disk, so this shows one that came too early.
  await picture.file.append(new Uint8Array(1));
  vi.advanceTimersByTime(1000);
  await expect(picture.file.append(new Uint8Array(1))).rejects.toThrow('gone');
});

test('T-C2: a piece out of order, again, too short or too long is refused, each for its own reason', async () => {
  quiet();
  const { h, token } = await connectedPictures();
  const large = photo(10 * MB + 7);
  const { address } = await askFor(h, token, large);
  const [one, two] = [large.subarray(0, 10 * MB), large.subarray(10 * MB)];
  const status = async (from: number, piece: Uint8Array) => (await sendPiece(h, address, from, piece)).status;
  // Whole pieces, so that only the place is wrong.
  expect(await status(7, one)).toBe(409);
  expect(await status(0, one)).toBe(200);
  expect(await status(0, two)).toBe(409);
  expect(await status(10 * MB, two.subarray(1))).toBe(400);
  expect(await status(10 * MB, new Uint8Array(8))).toBe(400);
  expect(await status(10 * MB, two)).toBe(200);
  expect(await status(10 * MB + 7, new Uint8Array(0))).toBe(404);

  const wrong = await askFor(h, token, CHART, { sha256: '1'.repeat(64) });
  expect(await (await sendPiece(h, wrong.address, 0, CHART)).text()).toContain('What arrived does not have the checksum that was given.');
});

test('T-C3: the pictures of a sent reply, reply to all and forward are deleted', async () => {
  quiet();
  const mail = await connectedPictures();
  const base = { alias: 'work', message_id: ORIGINAL_ID, text: AROUND, formatted: true };
  for (const [tool, args] of [
    ['cec_reply_mail', { all: false }],
    ['cec_reply_mail', { all: true }],
    ['cec_forward_mail', { to: ['new@sample.test'] }],
  ] as const) {
    const pictures = [{ picture: await mail.hand(CHART) }];
    mail.box.sent = false;
    await mail.press(keyOf(await callCard(mail.h, mail.token, tool, { ...base, ...args, pictures })), 'send');
    expect(mail.box.sent, tool).toBe(true);
    expect(mail.held(), tool).toEqual([]);
  }
});

test('T-C4: pictures that are more than 1 MB only together go to the page', async () => {
  quiet();
  const mail = await connectedPictures();
  const pictures = [{ picture: await mail.hand(photo(MB / 2)) }, { picture: await mail.hand(photo(MB / 2 + 1)) }];
  expect(keyOf(await mail.send({ body: '[picture 1]\n[picture 2]', pictures }))).toBe('no-key');
});

test('T-C5: the address of a picture gives nothing any more while its email is being sent', async () => {
  quiet();
  const mail = await connectedPictures();
  const path = pathIn({ text: textOf(await mail.send({ pictures: [{ picture: await mail.hand(CHART) }] }, {})) });
  expect((await mail.browser.get(`${path}/pictures/1`)).status).toBe(200);
  const seen: number[] = [];
  const look = async () => {
    seen.push((await mail.browser.get(`${path}/pictures/1`)).status);
    return new Response(null, { status: 202 });
  };
  // The stand-in waits for this answer, so the email is on its way for as long as the look takes.
  mail.drive.also = (_, at) => (at.endsWith('/send') ? (look() as unknown as Response) : undefined);
  await mail.browser.post(path, { answer: 'send' });
  expect(seen).toEqual([404]);
});
