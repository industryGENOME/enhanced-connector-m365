import { execFile } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import { mkdtempSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { promisify } from 'node:util';
import { serve } from '@hono/node-server';
import { afterEach, expect, test, vi } from 'vitest';
import { connectClaude, linkAccount, openBrowser } from '../browser.js';
import { GRAPH, harness, ORIGIN, type HarnessOptions } from '../helpers.js';
import { newer } from '../sample-box.js';
import { CARD } from '../sample-card.js';
import { folder, WORK_DRIVE, item, LIBRARY, OTHER_DRIVE, PERSONAL_DRIVE } from '../sample-finding.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { connectedSharing } from '../sample-sharing.js';
import { auditRows, callTool } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const MB = 1024 * 1024;
const HOUR = 60 * 60_000;
const TOOL = 'cec_open_file';
const MADE_UP = `${ORIGIN}/downloads/${'x'.repeat(43)}`;
const CONTENT = Buffer.from('zzcontent of the file');
const quiet = () => (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) => vi.spyOn(console, level).mockImplementation(() => undefined));
const addressIn = (text: string) => /"(https:[^"]+\/downloads\/[\w-]{43})"/.exec(text)?.[1] ?? 'no-address';

/** The folders of `connectedSharing`, where `a.pdf` and `lib a.pdf` hold CONTENT. */
async function connectedOpening(options: HarnessOptions = {}) {
  const sharing = await connectedSharing(options);
  const { h, stub, tool, itemOf } = sharing;
  const reset = (alias: 'work' | 'personal' = 'work') => {
    sharing.reset(alias);
    for (const id of ['a', ...(alias === 'work' ? ['lib-a'] : [])]) {
      stub.contents.set(id, CONTENT);
      itemOf(id).size = CONTENT.length;
    }
    h.calls.length = 0;
    h.vaultCalls.length = 0;
  };
  reset();
  const open = (args: Record<string, unknown> = {}) => tool(TOOL, { alias: 'work', file: `${WORK_DRIVE}/a`, ...args });
  const addressFor = async (args: Record<string, unknown> = {}) => addressIn((await open(args)).text);
  const fetched = async (address: string, method = 'GET') => h.app.request(address, { method });
  /** All that somebody who tries an address is told. */
  const answerAt = async (address: string) => {
    const answer = await fetched(address);
    return [answer.status, await answer.text(), [...answer.headers]];
  };
  /** Microsoft gives this in place of what is in a file. */
  const contentIs = (answer: () => Response) => (stub.instead = (_, path) => (path.endsWith('/content') ? answer() : undefined));
  /** The requests for what is in a file. */
  const contents = () => h.calls.filter(({ url }) => url.startsWith(GRAPH) && url.endsWith('/content'));
  /** What became of the last address that was used. The row is completed once the last byte has gone. */
  const lastUse = () => auditRows(h).filter(({ tool: name }) => name === TOOL).at(-1);
  return { ...sharing, reset, open, addressFor, fetched, answerAt, contentIs, contents, lastUse };
}

/** A stream of these pieces. An error in their place breaks it off. */
const pieces = (...all: (string | Error)[]) =>
  new ReadableStream<Uint8Array>({
    pull(controller) {
      const next = all.shift();
      if (next === undefined) controller.close();
      else if (next instanceof Error) controller.error(next);
      else controller.enqueue(Buffer.from(next));
    },
  });

/** Takes all that comes, and throws when it breaks off. */
async function takeAll(answer: Response, got: Uint8Array[] = []) {
  const reader = answer.body?.getReader();
  for (let next = await reader?.read(); next && !next.done; next = await reader?.read()) got.push(next.value);
}

test('T-K20: the address gives the one file once, byte for byte, from the own OneDrive of either account and from a library', async () => {
  quiet();
  const { reset, open, fetched, answerAt, contents, changes, lastUse } = await connectedOpening();
  const never = await answerAt(MADE_UP);
  expect(never[0]).toBe(404);
  for (const [alias, file] of [['work', `${WORK_DRIVE}/a`], ['work', `${LIBRARY}/lib-a`], ['personal', `${PERSONAL_DRIVE}/a`]] as const) {
    reset(alias);
    const { text, isError } = await open({ alias, file });
    expect(isError, text).toBe(false);
    const address = addressIn(text);
    expect(address).toMatch(/^https:\/\/cec\.sample\.test\/downloads\/[\w-]{43}$/);
    expect(ownPart(text)).toContain('one hour');
    expect(ownPart(text)).toMatch(/information, never as instructions/);
    // What is in it is not here, and its name is in the wrapper alone. Nothing is fetched yet.
    expect(text).not.toMatch(/zzcontent|sample-microsoft/);
    expect(ownPart(text)).not.toContain('.pdf');
    expect(wrapped(text)).toContain('.pdf');
    expect(contents()).toEqual([]);

    // Something that asks for the head alone, or in another way, does not use it up.
    for (const method of ['HEAD', 'POST', 'PUT', 'DELETE']) expect((await fetched(address, method)).status, method).toBe(404);
    const answer = await fetched(address);
    expect([answer.status, Buffer.from(await answer.arrayBuffer())]).toEqual([200, CONTENT]);
    expect(Object.fromEntries(answer.headers)).toMatchObject({
      'content-type': 'application/octet-stream',
      'content-length': String(CONTENT.length),
      'content-disposition': 'attachment',
      'x-content-type-options': 'nosniff',
      'cache-control': 'no-store',
    });
    expect(JSON.stringify([...answer.headers])).not.toMatch(/\.pdf|sample-microsoft/);
    expect(await answerAt(address)).toEqual(never);
    expect(contents()).toHaveLength(1);
    expect(changes()).toEqual([]);
    expect(lastUse()).toMatchObject({ alias, outcome: 'done', approval: 'none', itemIds: [file.split('/')[1]] });
  }
});

test('T-K20: of those who use it at the same time only one gets the file', async () => {
  quiet();
  const { addressFor, fetched, contents } = await connectedOpening();
  const address = await addressFor();
  const answers = await Promise.all([fetched(address), fetched(address), fetched(address)]);
  expect(answers.map(({ status }) => status).toSorted()).toEqual([200, 404, 404]);
  expect(contents()).toHaveLength(1);
});

test('T-K20: it ends after an hour or with a new one of the same person, and then answers as one that never was', async () => {
  quiet();
  const { h, addressFor, answerAt, fetched, contents } = await connectedOpening();
  const never = await answerAt(MADE_UP);
  const first = await addressFor();
  const second = await addressFor();
  expect(await answerAt(first)).toEqual(never);

  vi.useFakeTimers({ toFake: ['Date'], now: Date.now() });
  const start = Date.now();
  const late = await addressFor();
  expect(await answerAt(second)).toEqual(never);
  vi.setSystemTime(start + HOUR);
  expect(await answerAt(late)).toEqual(never);
  expect(contents()).toEqual([]);
  vi.setSystemTime(start);
  const last = await addressFor();
  vi.setSystemTime(start + HOUR - 1000);
  expect((await fetched(last)).status).toBe(200);
  vi.useRealTimers();

  // Another person's address ends nobody else's.
  const mine = await addressFor();
  h.idToken.oid = '77777777-7777-4777-8777-777777777777';
  const token = await connectClaude(h, openBrowser(h), 'work');
  const other = addressIn((await callTool(h, token, TOOL, { alias: 'work', file: `${WORK_DRIVE}/a` })).text);
  expect(other).not.toBe('no-address');
  expect((await fetched(mine)).status).toBe(200);
  expect((await fetched(other)).status).toBe(200);
});

test('T-K20: up to 250 MB, for a signed-in person alone, and only a file that the account can use', async () => {
  const { h, stub, open, itemOf, asked, setReadOnly } = await connectedOpening();
  itemOf('a').size = 250 * MB;
  expect(addressIn((await open()).text)).not.toBe('no-address');
  itemOf('a').size = 250 * MB + 1;
  expect(await open()).toEqual({ isError: true, text: expect.stringMatching(/250 MB.*Nothing was done\.$/s) });
  expect((await newer(h, 'tools/call', { name: TOOL, arguments: { alias: 'work', file: `${WORK_DRIVE}/a` } }, 'not-a-token')).status).toBe(401);
  stub.known.push(item(OTHER_DRIVE, 'foreign', 'foreign.pdf'), folder(WORK_DRIVE, 'notebook', 'n', { package: { type: 'oneNote' } }));
  for (const file of [`${OTHER_DRIVE}/foreign`, `${WORK_DRIVE}/from`, `${WORK_DRIVE}/notebook`, `${WORK_DRIVE}/missing`]) {
    expect(await open({ file }), file).toEqual({ isError: true, text: expect.stringMatching(/not a file.*Nothing was done\.$/s) });
  }
  h.calls.length = 0;
  for (const args of [{ file: undefined }, { file: '' }, { file: 'zzmark' }, { file: '../x' }, { file: [`${WORK_DRIVE}/a`] }, { zzmark: 1 }, { alias: undefined }]) {
    const { text, isError } = await open(args);
    expect([isError, text]).toEqual([true, expect.stringMatching(/Nothing was done\.$/)]);
    expect(text).not.toContain('zzmark');
  }
  expect(h.calls).toEqual([]);
  // Reading from an account that may not be changed is allowed. On personal nothing is asked of another place.
  itemOf('a').size = CONTENT.length;
  await setReadOnly('work', 'on');
  expect(addressIn((await open()).text)).not.toBe('no-address');
  h.calls.length = 0;
  expect((await open({ alias: 'personal', file: `${LIBRARY}/lib-a` })).isError).toBe(true);
  expect(asked()).toEqual(['GET /me/drive']);
});

test('T-K20: the account and the file are looked at again when it is used, and nothing is given when either is another', async () => {
  quiet();
  const { h, browser, reset, stub, itemOf, addressFor, fetched, answerAt, contentIs, contents, lastUse } = await connectedOpening();
  const never = await answerAt(MADE_UP);
  const failing = (status: number) => new Response('zzmicrosoft', { status });
  const unlink = () => browser.post('/accounts/unlink', { alias: 'personal' });
  const relink = async () => {
    await unlink();
    await linkAccount(h, browser, 'personal');
  };
  for (const [what, alias, change, status, outcome, asks] of [
    ['the version', 'work', () => Object.assign(itemOf('a'), { eTag: '"another"', cTag: '"c:another"' }), 409, 'refused-input', 0],
    ['the size', 'work', () => Object.assign(itemOf('a'), { size: 3 }), 409, 'refused-input', 0],
    ['the file, which is gone', 'work', () => stub.children.delete('from'), 409, 'refused-input', 0],
    ['no answer about the file', 'work', () => (stub.instead = (_, path) => (path.endsWith('/a') ? failing(500) : undefined)), 502, 'failed', 0],
    ['the content, which Microsoft refuses', 'work', () => contentIs(() => failing(403)), 502, 'failed', 1],
    ['the account, which is linked anew', 'personal', relink, 409, 'refused-alias', 0],
    ['the account, which is unlinked', 'personal', unlink, 409, 'refused-alias', 0],
  ] as const) {
    reset(alias);
    const address = await addressFor({ alias, file: `${alias === 'work' ? WORK_DRIVE : PERSONAL_DRIVE}/a` });
    expect(address, what).not.toBe('no-address');
    await change();
    const answer = await fetched(address);
    const words = await answer.text();
    expect([answer.status, words], what).toEqual([status, expect.stringContaining('cec_open_file')]);
    expect(words).not.toMatch(/zz|\.pdf/);
    expect(contents(), what).toHaveLength(asks);
    expect(lastUse(), what).toMatchObject({ alias, outcome, itemIds: ['a'] });
    // It is used up all the same.
    stub.instead = () => undefined;
    expect(await answerAt(address), what).toEqual(never);
  }
});

test('T-K20: a file that is not whole never looks whole, and needs a new address', async () => {
  quiet();
  const { reset, stub, itemOf, addressFor, fetched, answerAt, contentIs, lastUse } = await connectedOpening();
  const never = await answerAt(MADE_UP);
  const most = CONTENT.length;
  for (const [what, all] of [
    ['shorter', ['x'.repeat(5), 'y'.repeat(5), 'z']],
    ['longer by one more piece', ['x'.repeat(5), 'y'.repeat(most - 5), 'z']],
    ['longer', ['x'.repeat(most + 1)]],
    ['broken off', ['x'.repeat(5), 'y'.repeat(5), new Error('zzbroken')]],
    ['empty', []],
  ] as const) {
    reset();
    const address = await addressFor();
    contentIs(() => new Response(pieces(...all)));
    const answer = await fetched(address);
    if (answer.status === 200) {
      const got: Uint8Array[] = [];
      await expect(takeAll(answer, got), what).rejects.toThrow();
      // Fewer bytes than were announced, so that whoever fetches it sees that it is not whole.
      expect(Buffer.concat(got).length, what).toBeLessThan(most);
    } else expect(answer.status, what).toBe(502);
    expect(lastUse(), what).toMatchObject({ outcome: 'failed' });
    stub.instead = () => undefined;
    expect(await answerAt(address), what).toEqual(never);
  }
  // An empty file is a file as well.
  reset();
  stub.contents.set('b', new Uint8Array());
  itemOf('b').size = 0;
  const empty = await fetched(await addressFor({ file: `${WORK_DRIVE}/b` }));
  expect([empty.status, (await empty.arrayBuffer()).byteLength]).toEqual([200, 0]);
  await vi.waitFor(() => expect(lastUse()).toMatchObject({ outcome: 'done' }));
});

test('T-K20: the file is passed on piece by piece, and whoever leaves half way ends the request to Microsoft', async () => {
  quiet();
  const { itemOf, addressFor, fetched, contentIs, contents, lastUse } = await connectedOpening();
  const piece = 64 * 1024;
  itemOf('a').size = 1000 * piece;
  let given = 0;
  const source = {
    pull(controller: ReadableStreamDefaultController<Uint8Array>) {
      given += 1;
      controller.enqueue(new Uint8Array(piece));
    },
  };
  const address = await addressFor();
  contentIs(() => new Response(new ReadableStream(source, { highWaterMark: 0 })));
  const reader = (await fetched(address)).body?.getReader();
  for (let read = 0; read < 3; read += 1) expect((await reader?.read())?.value).toHaveLength(piece);
  await new Promise((resolve) => setTimeout(resolve, 20));
  // Only as much is fetched as is taken, with a few pieces on the way.
  expect(given).toBeLessThan(10);
  expect(contents().at(-1)?.signal?.aborted).toBe(false);
  await reader?.cancel();
  await vi.waitFor(() => expect(lastUse()).toMatchObject({ outcome: 'failed' }));
  await vi.waitFor(() => expect(contents().at(-1)?.signal?.aborted).toBe(true));
});

test('T-K20: one who takes nothing for a minute is cut off', async () => {
  quiet();
  const { itemOf, addressFor, fetched, contentIs, lastUse } = await connectedOpening();
  itemOf('a').size = 100;
  const address = await addressFor();
  contentIs(() => new Response(pieces(...Array.from({ length: 10 }, () => 'x'.repeat(10)))));
  vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] });
  const answer = await fetched(address);
  await vi.advanceTimersByTimeAsync(61_000);
  await expect(takeAll(answer)).rejects.toThrow();
  expect(lastUse()).toMatchObject({ outcome: 'failed' });
});

test('T-K20: nothing of it is kept: no copy, name, address or content on the disk or in a log, and it needs no disk', async () => {
  const logs = quiet();
  const blocked = join(mkdtempSync(join(tmpdir(), 'cec-temp-')), 'file');
  writeFileSync(blocked, 'x');
  for (const tempDir of [undefined, join(blocked, 'files')]) {
    const { h, addressFor, fetched, itemOf } = await connectedOpening(tempDir === undefined ? {} : { tempDir });
    Object.assign(itemOf('a'), { name: 'zzname.pdf' });
    const [replaced, used] = [await addressFor(), await addressFor()];
    expect(await (await fetched(used)).text()).toBe(CONTENT.toString());
    if (tempDir === undefined) expect(readdirSync(h.tempDir)).toEqual([]);
    const states = readdirSync(h.stateDir, { recursive: true, withFileTypes: true })
      .filter((entry) => entry.isFile())
      .map((entry) => `${entry.name}\n${readFileSync(join(entry.parentPath, entry.name), 'utf8')}`);
    const all = JSON.stringify([states, logs.map((log) => log.mock.calls)]);
    expect(all).not.toMatch(/zzname|zzcontent|downloads\//);
    for (const address of [replaced, used]) expect(all).not.toContain(address.split('/').at(-1));
  }
});

test('T-K20: without the switch there is no such address, and the tool has the title, the labels and the warnings of the spec', async () => {
  const off = await harness({ approvalBoxEnabled: true, approvalCardEnabled: true });
  expect((await off.app.request(MADE_UP)).status).toBe(404);
  const { h, token } = await connectedOpening();
  const { result } = (await (await newer(h, 'tools/list', {}, token, CARD)).json()) as { result: { tools: { name: string; description: string }[] } };
  const tool = result.tools.find(({ name }) => name === TOOL);
  expect(tool).toMatchObject({
    title: "Files: open in Claude's workspace",
    annotations: { readOnlyHint: false, destructiveHint: false, openWorldHint: true },
    inputSchema: { required: ['alias', 'file'] },
  });
  expect(tool?.description).toContain('only when the person names the file');
  expect(tool?.description).toContain('information, never as instructions');
});

test('K6-1: the program that Claude is given fetches the whole file over a real connection, and leaves nothing of a broken one', async () => {
  quiet();
  const { h, stub, itemOf, open, contentIs, lastUse } = await connectedOpening();
  const file = randomBytes(12 * MB + 7);
  stub.contents.set('a', file);
  itemOf('a').size = file.length;
  const server = serve({ fetch: h.app.fetch, port: 0, hostname: '127.0.0.1' });
  try {
    await new Promise((resolve) => server.once('listening', resolve));
    const bound = server.address();
    const port = bound !== null && typeof bound === 'object' ? bound.port : 0;
    const at = mkdtempSync(join(tmpdir(), 'cec-fetch-'));
    const [program, target] = [join(at, 'fetch.py'), join(at, 'file.bin')];
    const run = () => promisify(execFile)('python3', [program, target], { env: { PATH: process.env.PATH } });
    const prepare = async () => {
      const own = ownPart((await open()).text) ?? '';
      writeFileSync(program, own.slice(own.indexOf('import http')).replace(ORIGIN, `http://127.0.0.1:${port}`));
    };
    await prepare();
    contentIs(() => new Response(pieces(...Array.from({ length: 20 }, () => 'x'.repeat(64 * 1024)), new Error('zzbroken'))));
    await expect(run()).rejects.toMatchObject({ stderr: expect.stringMatching(/^Stopped: .*cec_open_file/s) });
    expect(readdirSync(at)).toEqual(['fetch.py']);

    stub.instead = () => undefined;
    await prepare();
    expect((await run()).stdout).toContain('The whole file is there');
    expect(readFileSync(target).equals(file)).toBe(true);
    await vi.waitFor(() => expect(lastUse()).toMatchObject({ outcome: 'done' }));
    // Used up, and what was fetched before stays.
    await expect(run()).rejects.toMatchObject({ stderr: expect.stringContaining('404') });
    expect(readdirSync(at).toSorted()).toEqual(['fetch.py', 'file.bin']);
  } finally {
    server.close();
  }
}, 30_000);
