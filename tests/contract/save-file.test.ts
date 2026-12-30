import { execFile } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { promisify } from 'node:util';
import { serve } from '@hono/node-server';
import { afterEach, expect, test, vi } from 'vitest';
import { connectClaude, openBrowser } from '../browser.js';
import { GRAPH, ORIGIN } from '../helpers.js';
import { newer } from '../sample-box.js';
import { keyOf, textOf } from '../sample-card.js';
import { WORK_DRIVE, jobIn, LIBRARY, opener, OTHER_DRIVE, owner, PERSONAL_DRIVE } from '../sample-finding.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { addressIn, connectedSaving, sendPiece, shaOf } from '../sample-saving.js';
import { auditRows, callTool } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const MB = 1024 * 1024;
const PIECE = 10 * MB;
const HOUR = 60 * 60_000;
const TOOL = 'cec_save_file';
const MADE_UP = `${ORIGIN}/uploads/${'x'.repeat(43)}`;
const quiet = () => (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) => vi.spyOn(console, level).mockImplementation(() => undefined));
const small = Buffer.from('sample content from Claude');
type Saving = Awaited<ReturnType<typeof connectedSaving>>;
const left = ({ h }: Pick<Saving, 'h'>) => readdirSync(h.tempDir);

/** All that somebody who tries an address is told. */
async function answersAt({ h }: Pick<Saving, 'h'>, address: string) {
  const answers = [await h.app.request(address), await sendPiece(h, address, 0, small)];
  return Promise.all(answers.map(async (answer) => [answer.status, await answer.text(), [...answer.headers]]));
}

// ---- T-K4 ----

test('T-K4: the address takes one file, once, and saves it as a new file for the person who asked', async () => {
  quiet();
  const saving = await connectedSaving();
  const { h, addressFor, outcome, puts, names, saved } = saving;
  for (const [alias, drive] of [['work', WORK_DRIVE], ['personal', PERSONAL_DRIVE]] as const) {
    saving.reset(alias);
    h.calls.length = 0;
    const { text, address, job } = await addressFor(small, { alias, folder: `${drive}/to`, name: 'my file #1.bin' });
    expect(address).toMatch(/^https:\/\/cec\.sample\.test\/uploads\/[\w-]{43}$/);
    // Nothing is asked of the person, and nothing is at Microsoft yet.
    expect(text).toContain('one hour');
    expect(puts()).toEqual([]);
    const taken = await sendPiece(h, address, 0, small);
    expect([taken.status, await taken.json()]).toEqual([200, { next: small.length, size: small.length, done: true }]);
    const told = await outcome(job, alias);
    expect(ownPart(told)).toContain('The file is saved');
    const { id, content } = saved('my file #1.bin');
    expect(wrapped(told)).toBe(`my file #1.bin · ID: ${drive}/${id}`);
    expect(names('to')).toEqual(['my file #1.bin']);
    expect(content).toEqual(small);
    expect(auditRows(h).filter(({ tool }) => tool === TOOL).at(-1)).toMatchObject({ alias, outcome: 'done', approval: 'none', itemIds: [id, 'to'] });
    // Used up. It only still says that all has arrived, for a sender that missed the last answer.
    expect((await sendPiece(h, address, 0, small)).status).toBe(404);
    expect((await sendPiece(h, address, small.length, small)).status).toBe(404);
    expect(await (await h.app.request(address)).json()).toMatchObject({ done: true });
    expect(puts()).toHaveLength(1);
    expect(left(saving)).toEqual([]);
  }
});

test('T-K4: an address ends with a new one, after a wrong checksum and after an hour, and then answers as one that never was', async () => {
  quiet();
  const saving = await connectedSaving();
  const { h, addressFor, progress, puts } = saving;
  const never = await answersAt(saving, MADE_UP);
  expect(never.map(([status]) => status)).toEqual([404, 404]);

  const replaced = await addressFor(small);
  const wrong = await addressFor(small, { sha256: '0'.repeat(64) });
  expect(await answersAt(saving, replaced.address)).toEqual(never);
  expect((await progress(replaced.job)).text).toMatch(/newer address.*Nothing was saved/s);
  expect((await sendPiece(h, wrong.address, 0, small)).status).toBe(422);
  expect(await answersAt(saving, wrong.address)).toEqual(never);

  vi.useFakeTimers({ toFake: ['Date'], now: Date.now() });
  const late = await addressFor(small);
  vi.setSystemTime(Date.now() + HOUR - 1000);
  expect((await h.app.request(late.address)).status).toBe(200);
  vi.setSystemTime(Date.now() + 1000);
  expect(await answersAt(saving, late.address)).toEqual(never);
  expect(puts()).toEqual([]);
});

test('T-K4: each person has an address of their own, and the job of one is not known to another', async () => {
  quiet();
  const saving = await connectedSaving();
  const { h, addressFor, outcome } = saving;
  const first = await addressFor(small);
  h.idToken.oid = '77777777-7777-4777-8777-777777777777';
  const browser = openBrowser(h);
  const token = await connectClaude(h, browser, 'work');
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'off' });
  const args = { alias: 'work', folder: `${WORK_DRIVE}/to`, name: 'second.bin', size: small.length, sha256: shaOf(small) };
  const { text } = await callTool(h, token, TOOL, args);
  expect(addressIn(text)).not.toBe(first.address);
  expect((await callTool(h, token, 'cec_file_job', { alias: 'work', job: first.job })).text).toContain('does not know');
  // The one of the first person still works.
  expect((await sendPiece(h, first.address, 0, small)).status).toBe(200);
  expect(await outcome(first.job)).toContain('The file is saved');
  expect((await h.app.request(addressIn(text))).status).toBe(200);
});

test('T-K4: only a signed-in person gets one, on an account that may be changed, for a new file in a private folder of its own OneDrive', async () => {
  const saving = await connectedSaving();
  const { h, save, stub, changes, setReadOnly, reset } = saving;
  const args = { alias: 'work', folder: 'top', name: 'x', size: 1, sha256: '0'.repeat(64) };
  expect((await newer(h, 'tools/call', { name: TOOL, arguments: args }, 'not-a-token')).status).toBe(401);
  const refused = async (more: Record<string, unknown>, why: RegExp) => {
    const { text, isError } = await save(small, more);
    expect(isError, JSON.stringify(more)).toBe(true);
    expect(text, JSON.stringify(more)).toMatch(why);
    expect(text).toMatch(/Nothing was done\.$|<\/untrusted_content>$/);
    expect(text).not.toContain('/uploads/');
    expect(left(saving)).toEqual([]);
  };
  h.calls.length = 0;
  for (const wrong of [
    { size: 0 },
    { size: 249_000_001 },
    { size: 1.5 },
    { size: '5' },
    { sha256: 'zzmark' },
    { sha256: undefined },
    { sha256: 'A'.repeat(64) },
    { folder: undefined },
    { folder: 'zzmark' },
    { folder: 'a/..' },
    { zzmark: 1 },
    ...[undefined, 7, '', ' ', '.', '..', 'zz/mark', 'zz\\mark', 'zz:mark', 'zz*mark', 'zz?mark', 'zz"mark', 'zz<mark', 'zz>mark', 'zz|mark', 'zzmark ', ' zzmark', 'zzmark.', 'zz\nmark', 'zz\u202Emark', 'zz\uD800mark', 'z'.repeat(256)].map((name) => ({ name })),
  ]) {
    await refused(wrong, /Nothing was done\.$/);
    expect((await save(small, wrong)).text).not.toContain('zz');
  }
  expect(h.calls).toEqual([]);

  await refused({ folder: `${WORK_DRIVE}/shared` }, /cec_share_files/);
  for (const drive of [LIBRARY, OTHER_DRIVE, PERSONAL_DRIVE]) await refused({ folder: `${drive}/lib-to` }, /own OneDrive.*cec_share_files/s);
  await refused({ folder: `${WORK_DRIVE}/a` }, /not a folder/);
  await refused({ folder: `${WORK_DRIVE}/missing` }, /not a folder/);
  await refused({ folder: `${WORK_DRIVE}/from`, name: 'A.PDF' }, /same name/);
  stub.instead = (_, path) => (path.endsWith('/permissions') ? new Response(null, { status: 500 }) : undefined);
  quiet();
  await refused({}, /cec_share_files/);
  reset();
  await setReadOnly('work', 'on');
  h.calls.length = 0;
  await refused({}, /read-only/);
  expect(h.calls).toEqual([]);
  expect(changes()).toEqual([]);

  await setReadOnly('work', 'off');
  expect(addressIn((await save(small, { size: 249_000_000 })).text)).not.toBe('no-address');
});

// ---- T-K5 ----

test('T-K5: missing, repeated, short, oversized and out-of-order pieces change nothing, and sending goes on after a break', async () => {
  quiet();
  const saving = await connectedSaving();
  const { h, addressFor, outcome, progress, puts, saved } = saving;
  const file = randomBytes(2 * PIECE + 5);
  const pieces = [0, PIECE, 2 * PIECE].map((from) => ({ from, bytes: file.subarray(from, from + PIECE) }));
  const [first, second, last] = pieces as [(typeof pieces)[0], (typeof pieces)[0], (typeof pieces)[0]];
  const { address, job } = await addressFor(file);
  const put = async (from: number | string, bytes: Uint8Array) => (await sendPiece(h, address, from, bytes)).status;
  const next = async () => ((await (await h.app.request(address)).json()) as { next: number }).next;
  const onDisk = () => readFileSync(join(h.tempDir, left(saving)[0] ?? 'none'));

  const same = async (expected: number) => {
    expect(await next()).toBe(expected);
    expect(onDisk().equals(file.subarray(0, expected))).toBe(true);
  };
  expect(await put(PIECE, second.bytes)).toBe(409);
  expect(await put('', first.bytes)).toBe(409);
  expect(await put('00', first.bytes)).toBe(409);
  expect(await put(0, first.bytes.subarray(1))).toBe(400);
  expect(await put(0, new Uint8Array())).toBe(400);
  expect(await put(0, file.subarray(0, PIECE + 1))).toBe(400);
  // The sender is gone half way.
  const broken = new ReadableStream<Uint8Array>({
    start(controller) {
      controller.enqueue(Uint8Array.from(first.bytes.subarray(0, 100)));
      controller.error(new Error('sample break'));
    },
  });
  const init: RequestInit & { duplex: 'half' } = { method: 'PUT', body: broken, duplex: 'half' };
  expect((await h.app.request(`${address}?from=0`, init)).status).toBe(400);
  await same(0);

  // The same piece twice at the same time: one is taken.
  const both = await Promise.all([put(0, first.bytes), put(0, first.bytes)]);
  expect(both.toSorted()).toEqual([200, 409]);
  await same(PIECE);
  expect(await put(0, first.bytes)).toBe(409);
  expect(await put(2 * PIECE, last.bytes)).toBe(409);
  await same(PIECE);
  expect((await progress(job)).text).toMatch(new RegExp(`${PIECE} of ${file.length} bytes.*Nothing was saved yet`, 's'));
  expect(await put(PIECE, second.bytes)).toBe(200);
  expect(await put(2 * PIECE, second.bytes)).toBe(400);
  await same(2 * PIECE);
  expect(puts()).toEqual([]);
  expect(await put(2 * PIECE, last.bytes)).toBe(200);
  expect(await outcome(job)).toContain('The file is saved');
  expect(saved().content.equals(file)).toBe(true);

  // In one request, with its length, and never over a file that is there.
  const [sent, ...others] = puts();
  expect(others).toEqual([]);
  expect(sent?.url).toBe(`${GRAPH}/drives/${encodeURIComponent(WORK_DRIVE)}/items/to:/new.bin:/content?@microsoft.graph.conflictBehavior=fail`);
  expect(sent).toMatchObject({ redirect: 'error', limited: true });
  expect(sent?.headers.get('content-length')).toBe(String(file.length));
  expect(sent?.headers.has('if-match')).toBe(false);
});

test('T-K5: a wrong checksum saves nothing', async () => {
  quiet();
  const saving = await connectedSaving();
  const { h, addressFor, outcome, changes } = saving;
  const { address, job } = await addressFor(small, { sha256: shaOf(Buffer.from('another')) });
  h.calls.length = 0;
  expect((await sendPiece(h, address, 0, small)).status).toBe(422);
  expect(await outcome(job)).toMatch(/checksum.*Nothing was saved/s);
  expect(h.calls).toEqual([]);
  expect(changes()).toEqual([]);
  expect(left(saving)).toEqual([]);
});

test('T-K5: after a restart nothing is saved, the address is gone, and the job says that it does not know', async () => {
  quiet();
  const before = await connectedSaving();
  const file = randomBytes(PIECE + 5);
  const { address, job } = await before.addressFor(file);
  expect((await sendPiece(before.h, address, 0, file.subarray(0, PIECE))).status).toBe(200);
  expect(left(before)).toHaveLength(1);
  const { stateDir, tempDir } = before.h;
  const after = await connectedSaving({ stateDir, tempDir });
  expect(left(after)).toEqual([]);
  expect((await sendPiece(after.h, address, PIECE, file.subarray(PIECE))).status).toBe(404);
  expect((await after.progress(job)).text).toMatch(/does not know.*the folder is the place to look/s);
  expect([...before.puts(), ...after.puts()]).toEqual([]);
});

test('T-K5: a name that comes into use before the file is saved is refused, on both accounts, and the old file is unchanged', async () => {
  quiet();
  const saving = await connectedSaving();
  const { h, stub, addressFor, outcome, puts, names, reset, itemOf } = saving;
  for (const [alias, drive] of [['work', WORK_DRIVE], ['personal', PERSONAL_DRIVE]] as const) {
    // Before the last look, and after it: then Microsoft itself refuses.
    for (const isLate of [false, true]) {
      reset(alias);
      h.calls.length = 0;
      const { address, job } = await addressFor(small, { alias, folder: `${drive}/to` });
      const old = { ...itemOf('a'), id: 'old', name: 'New.bin' };
      const appears = () => void (stub.afterLook = undefined, stub.children.set('to', [old]));
      if (isLate) stub.afterLook = appears;
      else appears();
      expect((await sendPiece(h, address, 0, small)).status).toBe(200);
      const told = await outcome(job, alias);
      expect(told, `${alias} ${isLate}`).toMatch(/name.*Nothing was saved/s);
      expect(names('to')).toEqual(['New.bin']);
      expect(stub.children.get('to')).toEqual([old]);
      expect(puts()).toHaveLength(isLate ? 1 : 0);
      expect(auditRows(h).filter(({ tool }) => tool === TOOL).at(-1)).toMatchObject({ alias, outcome: expect.stringMatching(/^(?:failed|refused-input)$/), itemIds: ['to'] });
      expect(left(saving)).toEqual([]);
    }
  }
});

test('T-K5: right before it is saved everything is looked at again: the account, the folder and who can open it', async () => {
  quiet();
  for (const [what, change, outcomeInRow, why] of [
    ['read-only', ({ setReadOnly }) => setReadOnly('work', 'on'), 'refused-read-only', /read-only/],
    ['unlinked', ({ browser }) => browser.post('/accounts/unlink', { alias: 'work' }), 'refused-alias', /linked/],
    ['shared', ({ stub }) => stub.access.set('to', [owner(WORK_DRIVE), opener('somebody', 'read')]), 'refused-input', /Others can open/],
    ['gone', ({ stub }) => (stub.known = []), 'refused-input', /not a folder/],
  ] as [string, (saving: Saving) => unknown, string, RegExp][]) {
    // Both before it starts and while it looks.
    for (const isLate of what === 'read-only' || what === 'unlinked' ? [false, true] : [false]) {
      const saving = await connectedSaving();
      const { h, stub, addressFor, puts } = saving;
      const { address, job } = await addressFor(small);
      if (isLate) {
        // The last thing that is looked at before the file goes. In the store itself, so that it is done by then.
        stub.afterLook = () => {
          const [name = ''] = readdirSync(join(h.stateDir, 'accounts'));
          const file = join(h.stateDir, 'accounts', name);
          const person = JSON.parse(readFileSync(file, 'utf8')) as { accounts: { alias: string; readOnly: boolean }[] };
          const accounts = what === 'unlinked' ? person.accounts.filter(({ alias }) => alias !== 'work') : person.accounts.map((each) => ({ ...each, readOnly: true }));
          writeFileSync(file, JSON.stringify({ ...person, accounts }));
        };
      } else {
        await change(saving);
      }
      expect((await sendPiece(h, address, 0, small)).status, what).toBe(200);
      const row = await vi.waitFor(() => {
        const rows = auditRows(h).filter(({ tool }) => tool === TOOL);
        expect(rows).toHaveLength(2);
        expect(rows[1]?.outcome, what).toBe(outcomeInRow);
        return rows[1];
      });
      expect(row).toMatchObject({ alias: 'work', itemIds: ['to'] });
      expect(puts(), what).toEqual([]);
      await vi.waitFor(() => expect(left(saving)).toEqual([]));
      if (what !== 'unlinked') expect((await saving.progress(job)).text, what).toMatch(why);
    }
  }
});

test('T-K5: what Microsoft does not take is told as it is, once, and nothing is tried again', async () => {
  quiet();
  const saving = await connectedSaving();
  const { h, stub, addressFor, outcome, puts, reset } = saving;
  for (const [status, words, isCertain] of [
    [403, /refused/, true],
    [503, /did not say/, false],
    [408, /did not say/, false],
  ] as const) {
    reset();
    h.calls.length = 0;
    const { address, job } = await addressFor(small);
    stub.instead = ({ method }) => (method === 'PUT' ? new Response('zzmicrosoft', { status }) : undefined);
    await sendPiece(h, address, 0, small);
    const told = await outcome(job);
    expect(told, String(status)).toMatch(words);
    expect(told.includes('Nothing was saved'), String(status)).toBe(isCertain);
    if (!isCertain) expect(told).toMatch(/Look in the folder/);
    expect(told).not.toContain('zzmicrosoft');
    expect(puts()).toHaveLength(1);
    expect(auditRows(h).filter(({ tool }) => tool === TOOL).at(-1)).toMatchObject({ outcome: 'failed', itemIds: ['to'] });
    expect(left(saving)).toEqual([]);
  }
});

test('K4-2: the last piece is answered before Microsoft has the file, and until then a new address is refused and ends nothing', async () => {
  quiet();
  const saving = await connectedSaving();
  const { h, stub, addressFor, outcome, progress, puts, save } = saving;
  const { address, job } = await addressFor(small);
  // Microsoft has all of the file, and the end of its answer comes only when the test says so.
  let finish = () => {};
  const answer = new ReadableStream<Uint8Array>({
    start(controller) {
      finish = () => {
        controller.enqueue(Buffer.from('{"id":"sample-late"}'));
        controller.close();
      };
    },
  });
  stub.instead = ({ method }) => (method === 'PUT' ? new Response(answer, { status: 201 }) : undefined);
  expect(await (await sendPiece(h, address, 0, small)).json()).toMatchObject({ done: true });
  await vi.waitFor(() => expect(puts()).toHaveLength(1));
  expect((await progress(job)).text).toContain('being saved now');

  const other = await save(small, { name: 'other.bin' });
  expect(other).toEqual({ isError: true, text: expect.stringMatching(/on its way.*Nothing was saved/s) });
  // The copy, the address and the job of the first one are as they were.
  expect(left(saving)).toHaveLength(1);
  expect((await h.app.request(address)).status).toBe(200);
  expect((await progress(job)).text).toContain('being saved now');
  finish();
  expect(await outcome(job)).toMatch(/The file is saved.*sample-late/s);
  expect(left(saving)).toEqual([]);
  expect(addressIn((await save(small, { name: 'other.bin' })).text)).not.toBe('no-address');
});

test('K4-1: an address that waits for its file holds the one place that a person has on the disk, until a new one ends it', async () => {
  quiet();
  const saving = await connectedSaving();
  const { h, addressFor, share, save, press } = saving;
  const waiting = await addressFor(small);
  const refused = await press(keyOf(await share({ action: 'replace', files: [`${WORK_DRIVE}/a`], replaces: `${LIBRARY}/lib-a` })), 'send');
  expect(textOf(refused)).toMatch(/on its way.*Nothing was changed/s);
  expect((await h.app.request(waiting.address)).status).toBe(200);
  expect(addressIn((await save(small)).text)).not.toBe('no-address');
  expect(left(saving)).toHaveLength(1);
});

// ---- T-K6 ----

test('T-K6: no address, file name, checksum or content is in the log, the audit log or the state folder, whatever became of it', async () => {
  const logs = quiet();
  const saving = await connectedSaving();
  const { h, stub, addressFor, outcome, reset } = saving;
  const content = Buffer.from('zzmark content');
  const kept: string[] = [shaOf(content)];
  for (const how of ['saved', 'refused', 'unsure', 'checksum', 'taken'] as const) {
    reset();
    const { address, job } = await addressFor(content, { name: `zzmark ${how}.bin`, ...(how === 'checksum' ? { sha256: '1'.repeat(64) } : {}) });
    expect(address, how).not.toBe('no-address');
    kept.push(address.split('/').at(-1) ?? '', job);
    if (how === 'refused' || how === 'unsure') {
      stub.instead = ({ method }) => (method === 'PUT' ? Response.json({ error: { message: 'zzmark' } }, { status: how === 'refused' ? 403 : 500 }) : undefined);
    }
    if (how === 'taken') stub.children.set('to', [{ ...saving.itemOf('a'), name: `zzmark ${how}.bin` }]);
    await sendPiece(h, address, 0, content);
    const told = await outcome(job);
    // The name is told to Claude, in the wrapper alone.
    expect(ownPart(told), how).not.toContain('zzmark');
    // After success and after failure.
    await vi.waitFor(() => expect(left(saving), how).toEqual([]));
  }
  const states = readdirSync(h.stateDir, { recursive: true, withFileTypes: true })
    .filter((entry) => entry.isFile())
    .map((entry) => `${entry.name}\n${readFileSync(join(entry.parentPath, entry.name), 'utf8')}`);
  const all = JSON.stringify([states, auditRows(h), logs.map((log) => log.mock.calls)]);
  expect(all).not.toMatch(/zzmark|uploads/i);
  for (const secret of kept) expect(all).not.toContain(secret);
});

test('T-K6: a copy that is not whole after an hour is deleted by itself, and its job says that nothing was saved', async () => {
  quiet();
  const saving = await connectedSaving();
  const { h, browser, addressFor, puts } = saving;
  const file = randomBytes(PIECE + 5);
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.now() });
  const { address, job } = await addressFor(file);
  expect((await sendPiece(h, address, 0, file.subarray(0, PIECE))).status).toBe(200);
  vi.advanceTimersByTime(HOUR - 1000);
  expect(left(saving)).toHaveLength(1);
  vi.advanceTimersByTime(1000);
  vi.useRealTimers();
  // Nobody has to ask for the address first.
  await vi.waitFor(() => expect(left(saving)).toEqual([]));
  vi.useFakeTimers({ toFake: ['Date'], now: Date.now() + HOUR });
  expect((await sendPiece(h, address, PIECE, file.subarray(PIECE))).status).toBe(404);
  // Claude's own pass has ended by now as well.
  const token = await connectClaude(h, browser, 'work');
  expect((await callTool(h, token, 'cec_file_job', { alias: 'work', job })).text).toMatch(/ended before.*Nothing was saved/s);
  expect(puts()).toEqual([]);
});

test('T-K6: without a disk that can be written only the tools that need it refuse, and one that fails later saves nothing', async () => {
  quiet();
  const blocked = join(mkdtempSync(join(tmpdir(), 'cec-temp-')), 'file');
  writeFileSync(blocked, 'x');
  const without = await connectedSaving({ tempDir: join(blocked, 'files') });
  const refused = await without.save(small);
  expect(refused).toEqual({ isError: true, text: expect.stringMatching(/temporary disk.*Nothing was done\.$/s) });
  expect((await without.find({ alias: 'work', words: 'offer' })).isError).toBe(false);
  for (const name of ['cec_copy_files', 'cec_move_files']) {
    expect((await without.tool(name, { alias: 'work', files: [`${WORK_DRIVE}/a`], folder: `${WORK_DRIVE}/to` })).isError, name).toBe(false);
  }

  const later = await connectedSaving();
  rmSync(later.h.tempDir, { recursive: true });
  expect(await later.save(small)).toEqual({ isError: true, text: expect.stringMatching(/temporary disk.*Nothing was saved/s) });
  // The file itself is gone before Microsoft is given any of it.
  const gone = await connectedSaving();
  const { address, job } = await gone.addressFor(small);
  rmSync(gone.h.tempDir, { recursive: true });
  expect((await sendPiece(gone.h, address, 0, small)).status).toBe(200);
  expect(await gone.outcome(job)).not.toContain('The file is saved');
  expect(gone.names('to')).toEqual([]);
});

test('every other address keeps its limit of 1 MB, and without the switch there is no address for files', async () => {
  const on = await connectedSaving();
  const off = await connectedSaving({ filesEnabled: false, sendEnabled: false });
  for (const { h } of [on, off]) {
    expect((await h.app.request(`${ORIGIN}/mcp`, { method: 'POST', body: new Uint8Array(MB + 1) })).status).toBe(413);
  }
  expect((await off.h.app.request(MADE_UP, { method: 'PUT', body: new Uint8Array(MB + 1) })).status).toBe(413);
  expect((await off.h.app.request(MADE_UP)).status).toBe(404);
});

test('K4-1: the program that Claude is given sends a whole file over a real connection, and says which job to ask about', async () => {
  quiet();
  const saving = await connectedSaving();
  const { h, addressFor, outcome, saved } = saving;
  const file = randomBytes(2 * PIECE + 7);
  const { text, job } = await addressFor(file);
  const server = serve({ fetch: h.app.fetch, port: 0, hostname: '127.0.0.1' });
  try {
    await new Promise((resolve) => server.once('listening', resolve));
    const bound = server.address();
    const port = bound !== null && typeof bound === 'object' ? bound.port : 0;
    const folder = mkdtempSync(join(tmpdir(), 'cec-send-'));
    writeFileSync(join(folder, 'file.bin'), file);
    writeFileSync(join(folder, 'other.bin'), file.subarray(1));
    writeFileSync(join(folder, 'send.py'), text.slice(text.indexOf('import json')).replace(ORIGIN, `http://127.0.0.1:${port}`));
    const send = (name: string) => promisify(execFile)('python3', [join(folder, 'send.py'), join(folder, name)], { env: { PATH: process.env.PATH } });
    // Another file is not sent at all.
    await expect(send('other.bin')).rejects.toMatchObject({ stderr: expect.stringContaining('size') });
    expect((await saving.progress(job)).text).toContain(`0 of ${file.length} bytes`);
    const { stdout } = await send('file.bin');
    expect(stdout).toContain('The whole file arrived');
    expect(jobIn(stdout)).toBe(job);
    expect(await outcome(job)).toContain('The file is saved');
    expect(saved().content.equals(file)).toBe(true);
  } finally {
    server.close();
  }
}, 30_000);

test('OI-66: when Microsoft does not take a file, the log has its size, the time and Microsoft\u2019s code, and none of its words', async () => {
  const logs = quiet();
  const { h, stub, addressFor, outcome } = await connectedSaving();
  for (const [body, code] of [
    [JSON.stringify({ error: { code: 'clientClosed', message: 'zzmicrosoft words' } }), 'clientClosed'],
    [JSON.stringify({ error: { code: 'zz words of Microsoft' } }), 'no code'],
    ['zzmicrosoft', 'no code'],
  ] as const) {
    stub.instead = ({ method }) => (method === 'PUT' ? new Response(body, { status: 499 }) : undefined);
    const { address, job } = await addressFor(small, { alias: 'work', folder: `${WORK_DRIVE}/to`, name: 'new.bin' });
    expect((await sendPiece(h, address, 0, small)).status).toBe(200);
    expect(ownPart(await outcome(job, 'work'))).not.toContain('The file is saved');
    const said = logs.flatMap((log) => log.mock.calls.flat()).map(String);
    expect(said.some((line) => line.startsWith(`A file from Claude was not saved: Microsoft Graph answered 499 (${code}) to a file of ${small.length} bytes after `))).toBe(true);
    expect(said.join()).not.toContain('zz');
  }
});
