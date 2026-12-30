import { execFileSync } from 'node:child_process';
import { chmodSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, expect, test, vi } from 'vitest';
import { harness, type Harness } from '../helpers.js';
import { holdTime, isAddition, NOT_WRITTEN, running, WITH_COPY } from '../sample-copy.js';
import { connectedRegulated } from '../sample-regulated.js';
import { quiet } from '../sample-hostile.js';
import { LockedStore, mend, STORE_ADDRESS, STORE_PASS, STORE_WORDS } from '../sample-store.js';
import { auditRows, callTool, connectedMailbox, SAMPLE_CONTENT, sampleMailbox } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const refused = () => new Response(STORE_WORDS, { status: 500 });
/** The store takes every line but one that says this. */
const refuses = ({ store }: Harness, words: string) => {
  store.instead = (call) => (isAddition(call) && call.body.includes(words) ? refused() : undefined);
};
const MOVE = { alias: 'work', ids: ['sample-item-1'], folder: 'CEC Test' };
const moved = ({ box }: Awaited<ReturnType<typeof connectedMailbox>>) => box.microsoft.filter((what) => what.includes('move'));
/** The app after a restart, on the same disk and with the same store. */
const again = (h: Harness) => harness({ ...WITH_COPY, tools: sampleMailbox().tools, stateDir: h.stateDir, store: h.store });
/** A line as the row that it is of. */
const rowOf = (line: object) => JSON.stringify(Object.fromEntries(Object.entries(line).filter(([name]) => name !== 'id' && name !== 'number')));
/** Each row on the disk has its last line in the store, with the same content, and no line is missing in between. */
function expectWhole(h: Harness): void {
  const lines = h.store.lines();
  expect(h.store.last().map(rowOf).toSorted()).toEqual(auditRows(h).map((row) => JSON.stringify(row)).toSorted());
  for (const { id, number } of h.store.last()) {
    const own = lines.filter((line) => line.id === id);
    expect([...new Set(own.map((line) => line.number))].toSorted((a, b) => a - b)).toEqual(Array.from({ length: number + 1 }, (_, index) => index));
    // The same ID and number are the same line, however often it was written.
    expect(new Set(own.map((line) => JSON.stringify(line))).size).toBe(number + 1);
  }
  expect(h.store.wrong).toEqual([]);
}

test('T-X6: an end line that fails leaves the answer true, no new call begins while it is owed, and it is written first when the store is back', async () => {
  quiet();
  const mailbox = await connectedMailbox(WITH_COPY);
  const { h, tool, box } = mailbox;
  refuses(h, '"outcome":"done"');
  holdTime();
  expect(await running(tool('cec_test_move', MOVE))).toEqual({ isError: false, text: expect.stringContaining('Moved 1 items.') });
  expect(moved(mailbox)).toHaveLength(1);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_test_move', outcome: 'done' });
  expect(h.store.last().at(-1)).toMatchObject({ tool: 'cec_test_move', outcome: 'failed' });

  const { length } = auditRows(h);
  const { length: written } = h.store.lines();
  const { length: asked } = box.microsoft;
  for (let turn = 0; turn < 2; turn += 1) {
    expect(await running(tool('cec_test_read', { alias: 'work' }))).toEqual({ isError: true, text: NOT_WRITTEN });
  }
  expect(box.microsoft).toHaveLength(asked);
  // They did nothing, so they leave no row and owe no line of their own.
  expect(auditRows(h)).toHaveLength(length);
  expect(h.store.lines()).toHaveLength(written);

  mend(h.store);
  expect((await running(tool('cec_test_read', { alias: 'work' }))).isError).toBe(false);
  expect(h.store.lines()[written]).toMatchObject({ tool: 'cec_test_move', outcome: 'done' });
  expect(h.store.lines()[written + 1]).toMatchObject({ number: 0, tool: null });
  expectWhole(h);
});

test('T-X6: the same after a restart in between: it is written at the start, before any call, and only once more', async () => {
  quiet();
  const { h, token, tool } = await connectedMailbox(WITH_COPY);
  refuses(h, '"outcome":"done"');
  holdTime();
  await running(tool('cec_test_move', MOVE));
  const { length } = h.store.lines();

  // Still in trouble: the app starts all the same, and no call begins.
  const still = await running(again(h));
  expect(await running(callTool(still, token, 'cec_list_accounts', {}))).toEqual({ isError: true, text: NOT_WRITTEN });
  expect(h.store.lines()).toHaveLength(length);

  mend(h.store);
  const next = await running(again(h));
  await running(vi.waitUntil(() => h.store.lines().length > length));
  expect(h.store.lines().slice(length)).toMatchObject([{ tool: 'cec_test_move', outcome: 'done' }]);
  expect((await running(callTool(next, token, 'cec_list_accounts', {}))).isError).toBe(false);
  expectWhole(next);
  // Nothing is owed any more, so another start writes nothing.
  const { length: all } = h.store.lines();
  await running(again(h));
  await running(new Promise((resolve) => setTimeout(resolve, 5_000)));
  expect(h.store.lines()).toHaveLength(all);
});

test('T-X6: a call that a stop cut off is in the store as it is on the disk, with the IDs it had by then', async () => {
  quiet();
  const { h, token, tool, box } = await connectedMailbox(WITH_COPY);
  let hang: ((what: string) => unknown) | undefined = (what) => what.includes('move') && new Promise(() => undefined);
  box.meanwhile = (what) => hang?.(what);
  void tool('cec_test_move', MOVE);
  await vi.waitUntil(() => box.microsoft.some((what) => what.includes('move')));
  hang = undefined;
  const next = await again(h);
  expect((await callTool(next, token, 'cec_list_accounts', {})).isError).toBe(false);
  expect(next.store.last().find((line) => line.tool === 'cec_test_move')).toMatchObject({ outcome: 'failed', itemIds: ['sample-item-1'] });
  expectWhole(next);
});

test('T-X6: a line that got no answer is written again with the same ID and number, whether it was taken or not', async () => {
  quiet();
  const { h, tool } = await connectedMailbox(WITH_COPY);
  holdTime();
  for (const isTaken of [true, false]) {
    let lost = 0;
    h.store.instead = (call, take) => {
      if (!isAddition(call) || ++lost % 3 !== 1) return undefined;
      if (isTaken) take();
      throw new TypeError('sample connection lost');
    };
    const before = h.store.lines().length;
    expect((await running(tool('cec_test_move', MOVE))).isError).toBe(false);
    const lines = h.store.lines().slice(before);
    expect(new Set(lines.map((line) => JSON.stringify(line))).size < lines.length).toBe(isTaken);
    expect(lines.at(-1)).toMatchObject({ outcome: 'done' });
    expectWhole(h);
  }
});

test('T-X6: with many calls at once and a store that comes and goes no line gets lost and no answer is untrue', async () => {
  quiet();
  const mailbox = await connectedMailbox(WITH_COPY);
  const { h, tool } = mailbox;
  holdTime();
  let additions = 0;
  // It takes five, refuses eight, and loses the answer to every seventh.
  h.store.instead = async (call, take) => {
    await new Promise((resolve) => setImmediate(resolve));
    if (!isAddition(call)) return undefined;
    additions += 1;
    if (additions % 13 > 5) return refused();
    if (additions % 7 === 0) {
      take();
      throw new TypeError('sample connection lost');
    }
    return undefined;
  };
  const answers = [];
  for (let round = 0; round < 8; round += 1) {
    answers.push(...(await running(Promise.all(Array.from({ length: 5 }, () => tool('cec_test_move', MOVE))))));
  }
  mend(h.store);
  expect((await running(tool('cec_test_read', { alias: 'work' }))).isError).toBe(false);
  expectWhole(h);
  const good = answers.filter(({ isError }) => !isError).length;
  expect(good).toBeGreaterThan(0);
  expect(good).toBeLessThan(answers.length);
  expect(moved(mailbox)).toHaveLength(good);
  expect(auditRows(h).filter(({ tool: name, outcome }) => name === 'cec_test_move' && outcome === 'done')).toHaveLength(good);
  for (const { text } of answers.filter(({ isError }) => isError)) expect(text).toContain(NOT_WRITTEN);
});

test('T-X6: once the waiting is over at the end of a call the store is not tried for longer than for one line', async () => {
  quiet();
  const { h, tool } = await connectedMailbox(WITH_COPY);
  // The line before the change fails: that one is tried three times, and the end line waits for the next call.
  refuses(h, 'sample-item-1');
  holdTime();
  const { passes } = h.store;
  const before = h.store.lines().length;
  expect(await running(tool('cec_test_move', MOVE))).toEqual({ isError: true, text: expect.stringContaining(NOT_WRITTEN) });
  expect(h.store.passes - passes - (h.store.lines().length - before)).toBe(3);
  mend(h.store);
  await running(tool('cec_test_read', { alias: 'work' }));
  expectWhole(h);
});

test('T-X7: only the two kinds of request go to the container of the setting, with the pass of the app, and nothing else goes there', async () => {
  quiet();
  const { h, tool } = await connectedMailbox(WITH_COPY);
  await tool('cec_test_read', { alias: 'work' });
  await tool('cec_test_move', MOVE);
  const day = new Date().toISOString().slice(0, 10);
  const { calls, wrong } = h.store;
  expect(wrong).toEqual([]);
  expect(calls.map(({ method, url }) => `${method} ${url}`)).toEqual([
    `PUT ${STORE_ADDRESS}/${day}.jsonl`,
    ...calls.slice(1).map(() => `PUT ${STORE_ADDRESS}/${day}.jsonl?comp=appendblock`),
  ]);
  for (const { redirect, limited, headers } of calls) {
    expect([redirect, limited]).toEqual(['error', true]);
    expect(headers.get('authorization')).toBe(`Bearer ${STORE_PASS}`);
  }
  expect(calls[0]?.headers.get('if-none-match')).toBe('*');
  for (const { headers, body, url } of h.calls) {
    expect(`${url} ${body} ${[...headers.values()].join()}`).not.toMatch(new RegExp(`${STORE_PASS}|samplecopy`));
  }
  // The audience of the store, and that alone, for that pass.
  expect(readFileSync('src/main.ts', 'utf8').match(/https:\/\/storage\.azure\.com[^'"]*/g)).toEqual(['https://storage.azure.com/.default']);
});

test('T-X7: a file is made only where there is none, and each way in which Azure says that it is there is taken as that', async () => {
  quiet();
  const { h, token } = await connectedMailbox(WITH_COPY);
  await callTool(h, token, 'cec_list_accounts', {});
  const text = () => [...h.store.files.values()].map((file) => file.text).join('');
  for (const there of [
    () => new Response(null, { status: 403, headers: { 'x-ms-error-code': 'UnauthorizedBlobOverwrite' } }),
    () => new Response(null, { status: 409, headers: { 'x-ms-error-code': 'BlobAlreadyExists' } }),
    () => new Response(null, { status: 412 }),
  ]) {
    h.store.there = there;
    const before = text();
    const next = await again(h);
    expect((await callTool(next, token, 'cec_list_accounts', {})).isError).toBe(false);
    expect(h.store.files.size).toBe(1);
    expect(text().startsWith(before) && text().length > before.length).toBe(true);
  }
  // Any other 403 is a failure, on making the file as well.
  holdTime();
  for (const code of ['AuthorizationPermissionMismatch', 'AuthorizationFailure', undefined]) {
    h.store.there = () => new Response(null, { status: 403, headers: code === undefined ? {} : { 'x-ms-error-code': code } });
    const before = text();
    const next = await running(again(h));
    expect(await running(callTool(next, token, 'cec_list_accounts', {}))).toEqual({ isError: true, text: NOT_WRITTEN });
    expect(text()).toBe(before);
  }
  expect(h.store.wrong).toEqual([]);
});

test('T-X7: each UTC day has a file of its own, and a full one goes on in the next before 50,000 additions, after a restart too', async () => {
  quiet();
  vi.useFakeTimers({ toFake: ['Date'], now: Date.parse('2026-12-28T23:59:00Z') });
  const { h, token } = await connectedMailbox(WITH_COPY);
  const list = (on = h) => callTool(on, token, 'cec_list_accounts', {});
  await list();
  vi.setSystemTime(Date.parse('2026-12-29T00:01:00Z'));
  await list();
  expect([...h.store.files.keys()]).toEqual(['2026-12-28.jsonl', '2026-12-29.jsonl']);
  const day = h.store.files.get('2026-12-29.jsonl') as { additions: number };
  day.additions = 49_990;
  await list();
  await list();
  expect([...h.store.files.keys()]).toEqual(['2026-12-28.jsonl', '2026-12-29.jsonl', '2026-12-29-2.jsonl']);
  expect(day.additions).toBeLessThan(50_000);
  const next = await again(h);
  await list(next);
  await list(next);
  expect([...h.store.files.keys()]).toHaveLength(3);
  expect(day.additions).toBeLessThan(50_000);
  expectWhole(h);

  // Where the store does not say how many there are, the one refused for it is written in the next file.
  const silent = await connectedMailbox(WITH_COPY);
  silent.h.store.countsAdditions = false;
  await silent.tool('cec_test_read', { alias: 'work' });
  for (const file of silent.h.store.files.values()) file.additions = 50_000;
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.now() });
  expect((await running(silent.tool('cec_test_read', { alias: 'work' }))).isError).toBe(false);
  expect([...silent.h.store.files.keys()]).toEqual(['2026-12-29.jsonl', '2026-12-29-2.jsonl']);
  expectWhole(silent.h);
});

test('T-X7: two calls at once keep whole lines, which hold the fields of the row, its ID and its number and nothing else, and none is in the log', async () => {
  const logs = quiet();
  const { h, tool } = await connectedMailbox(WITH_COPY);
  await Promise.all(Array.from({ length: 6 }, (_, index) => tool(index % 2 ? 'cec_test_read' : 'cec_test_move', { ...MOVE, folder: SAMPLE_CONTENT })));
  const lines = h.store.lines();
  expect(new Set(lines.map(({ id }) => id)).size).toBe(6);
  for (const line of lines) {
    expect(Object.keys(line)).toEqual(['id', 'number', ...Object.keys(auditRows(h)[0] ?? {})]);
    expect(Object.keys(line).toSorted()).toEqual(['alias', 'approval', 'confirmCodeUsed', 'id', 'itemIds', 'microsoftAccount', 'number', 'outcome', 'time', 'tool', 'user']);
  }
  expectWhole(h);
  const text = [...h.store.files.values()].map((file) => file.text).join('');
  for (const secret of [SAMPLE_CONTENT, 'sample work sign-in name']) expect(text).not.toContain(secret);
  const said = JSON.stringify(logs.map((log) => log.mock.calls));
  for (const { id, user } of lines) for (const secret of [id, String(user), 'sample-item-1']) expect(said).not.toContain(secret);
});

test('T-X7: without the setting nothing is sent to any store, and nothing about it is kept on the disk', async () => {
  const { h, tool } = await connectedMailbox();
  await tool('cec_test_move', MOVE);
  expect([h.store.calls, h.store.passes]).toEqual([[], 0]);
  // The regulated copy without its card starts without the setting, as before.
  const regulated = await connectedRegulated([]);
  await callTool(regulated.h, regulated.token, 'cec_list_accounts', {});
  expect(regulated.h.store).toMatchObject({ calls: [], passes: 0 });
  expect(new LockedStore().lines()).toEqual([]);
});

test('T-X6: a disk that takes nothing more at the end of a call loses no line, and what is owed on it is written after the next start', async () => {
  quiet();
  const { h, tool, box } = await connectedMailbox(WITH_COPY);
  const owed = join(h.stateDir, 'audit-owed');
  const day = join(h.stateDir, 'audit', new Date().toISOString().slice(0, 10));
  for (const [folder, told] of [[owed, { isError: false, text: expect.stringContaining('Moved 1 items.') }], [day, { isError: true, text: expect.stringContaining('The tool failed.') }]] as const) {
    if (folder === day) await tool('cec_test_read', { alias: 'work' });
    box.meanwhile = (what) => what.includes('move') && chmodSync(folder, 0o500);
    try {
      expect(await tool('cec_test_move', MOVE)).toEqual(told);
    } finally {
      chmodSync(folder, 0o700);
    }
    box.meanwhile = undefined;
    // What was done was done, and the store says so in both cases.
    expect(h.store.last().at(-1)).toMatchObject({ tool: 'cec_test_move', outcome: 'done' });
  }
  // Nothing is begun where the line cannot even be kept.
  chmodSync(owed, 0o500);
  try {
    const { length } = box.microsoft;
    expect(await tool('cec_test_move', MOVE)).toEqual({ isError: true, text: NOT_WRITTEN });
    expect(box.microsoft).toHaveLength(length);
  } finally {
    chmodSync(owed, 0o700);
  }
  expect((await tool('cec_test_read', { alias: 'work' })).isError).toBe(false);
  expect(h.store.wrong).toEqual([]);
});

/** Ways in which the small file of an owed line can be damaged. */
const DAMAGED: Record<string, (file: string) => void> = {
  'cut off': (file) => writeFileSync(file, readFileSync(file, 'utf8').slice(0, 20)),
  empty: (file) => writeFileSync(file, ''),
  'of another form': (file) => writeFileSync(file, '{"zz":1}'),
  'without a line': (file) => writeFileSync(file, '[]'),
  'with a line that is none': (file) => writeFileSync(file, '["zz not a line\\n"]'),
  'with a line of another row': (file) => writeFileSync(file, JSON.stringify([`${JSON.stringify({ id: 'zz', number: 0 })}\n`])),
  'not a file': (file) => {
    rmSync(file);
    mkdirSync(file);
    writeFileSync(join(file, 'zz'), '');
  },
};

test.each(Object.keys(DAMAGED))('T-X19: an owed line whose file is damaged (%s) comes from the app\'s own disk, or is told as missing where that is damaged too', async (how) => {
  const logs = quiet();
  for (const isRowThere of [true, false]) {
    const { h, token, tool } = await connectedMailbox(WITH_COPY);
    refuses(h, '"outcome":"done"');
    holdTime();
    await running(tool('cec_test_move', MOVE));
    const folder = join(h.stateDir, 'audit-owed');
    const [name = ''] = readdirSync(folder);
    const row = join(h.stateDir, 'audit', name.slice(0, 10), name.slice(11));
    const id = h.store.last().at(-1)?.id;
    expect(name).toContain(id);
    const content = JSON.parse(readFileSync(row, 'utf8')) as Record<string, unknown>;
    DAMAGED[how]?.(join(folder, name));
    if (!isRowThere) writeFileSync(row, '{"time":');
    mend(h.store);
    const { length } = h.store.lines();

    const next = await running(again(h));
    await running(vi.waitUntil(() => h.store.lines().length > length));
    expect(h.store.lines()).toHaveLength(length + 1);
    const line = h.store.last().find((each) => each.id === id);
    expect(line).toEqual(h.store.lines().at(-1));
    if (isRowThere) expect(JSON.parse(rowOf(line ?? {}))).toEqual({ ...content, outcome: 'done' });
    else expect(line).toEqual({ id, number: expect.any(Number), time: content.time, outcome: 'missing' });

    // The connector works on, and another start works too.
    for (const app of [next, await running(again(h))]) expect((await running(callTool(app, token, 'cec_list_accounts', {}))).isError).toBe(false);
    if (how !== 'not a file') expect(readdirSync(folder)).toEqual([]);
    expect(h.store.wrong).toEqual([]);
    expect(JSON.stringify([logs.map((log) => log.mock.calls), h.store.lines()])).not.toContain('zz');
    expect(JSON.stringify(logs.map((log) => log.mock.calls))).not.toContain(id);
    vi.useRealTimers();
  }
});

test('T-X19: while the store is away a damaged line stays owed, and what it was is still there after another restart', async () => {
  quiet();
  const { h, token, tool } = await connectedMailbox(WITH_COPY);
  refuses(h, '"outcome":"done"');
  holdTime();
  await running(tool('cec_test_move', MOVE));
  const folder = join(h.stateDir, 'audit-owed');
  const [name = ''] = readdirSync(folder);
  writeFileSync(join(folder, name), 'zz');
  const still = await running(again(h));
  expect(await running(callTool(still, token, 'cec_list_accounts', {}))).toEqual({ isError: true, text: NOT_WRITTEN });
  mend(h.store);
  const next = await running(again(h));
  expect((await running(callTool(next, token, 'cec_list_accounts', {}))).isError).toBe(false);
  expect(h.store.last().find((line) => line.tool === 'cec_test_move')).toMatchObject({ outcome: 'done' });
});

test('X2-7: the script of the runbook gives the last line of each row, oldest first, whatever the order in the files', async () => {
  quiet();
  const { h, tool } = await connectedMailbox(WITH_COPY);
  for (let turn = 0; turn < 3; turn += 1) await tool('cec_test_move', MOVE);
  const folder = mkdtempSync(join(tmpdir(), 'cec-copy-'));
  const lines = h.store.lines().map((line) => JSON.stringify(line));
  writeFileSync(join(folder, '2026-12-28.jsonl'), `${lines.toReversed().join('\n')}\n`);
  writeFileSync(join(folder, '2026-12-28-2.jsonl'), `${lines.slice(0, 2).join('\n')}\n`);
  const script = /### Read the copy.*?node -e '\n([^']+)'/s.exec(readFileSync('docs/runbook.md', 'utf8'))?.[1] ?? '';
  expect(execFileSync(process.execPath, ['-e', script], { cwd: folder, encoding: 'utf8' })).toBe('3 rows\n');
  expect(readFileSync(join(folder, 'rows.jsonl'), 'utf8').split('\n').filter(Boolean).map((line) => rowOf(JSON.parse(line) as object))).toEqual(auditRows(h).map((row) => JSON.stringify(row)));
  expect(readdirSync(join(h.stateDir, 'audit-owed'))).toEqual([]);
});
