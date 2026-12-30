import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { createServer, type IncomingHttpHeaders } from 'node:http';
import type { AddressInfo } from 'node:net';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, expect, test, vi } from 'vitest';
import { createFileClient } from '../../src/microsoft/file-client.js';
import { Outbox } from '../../src/microsoft/graph.js';
import { GRAPH } from '../helpers.js';
import { keyOf, textOf } from '../sample-card.js';
import { connectedFinding, WORK_DRIVE, LIBRARY, LIBRARY_2, PERSONAL_DRIVE } from '../sample-finding.js';
import { connectedSharing } from '../sample-sharing.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const quiet = () => vi.spyOn(console, 'error').mockImplementation(() => undefined);
const MB = 1024 * 1024;
const REPLACE = { action: 'replace', files: [`${WORK_DRIVE}/a`], replaces: `${LIBRARY}/lib-a` };
const PUT = `PUT /drives/${LIBRARY}/items/lib-a/content`;

test('T-K18: the new content goes into the same file, at the version that the card showed, and its source stays', async () => {
  const { h, stub, share, press, changes, itemOf, names } = await connectedSharing();
  for (const [replaces, id] of [[`${LIBRARY}/lib-a`, 'lib-a'], [`${WORK_DRIVE}/b`, 'b']] as const) {
    h.calls.length = 0;
    const words = Buffer.from(`new content for ${id}`);
    stub.contents.set('a', words);
    itemOf('a').size = words.length;
    const { eTag, name } = itemOf(id);
    const answer = await press(keyOf(await share({ ...REPLACE, replaces })), 'send');
    expect(answer.structuredContent?.card).toMatchObject({ title: 'Replaced', buttons: [] });
    const [put, ...others] = h.calls.filter(({ method, url }) => method !== 'GET' && url.startsWith(GRAPH));
    expect(others).toEqual([]);
    expect(put).toMatchObject({ method: 'PUT', redirect: 'error', limited: true });
    expect(decodeURIComponent(put?.url ?? '')).toBe(`${GRAPH}/drives/${replaces.replace('/', '/items/')}/content`);
    expect(put?.headers.get('if-match')).toBe(eTag);
    expect(put?.headers.get('content-length')).toBe(String(words.length));
    expect(Buffer.from(put?.bytes ?? [])).toEqual(words);
    expect(itemOf(id)).toMatchObject({ id, name, size: words.length });
    expect(names('from')).toEqual(['a.pdf', 'b.pdf']);
    expect(changes().filter((change) => !change.startsWith('PUT'))).toEqual([]);
    expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_card_press', alias: 'work', outcome: 'done', approval: 'card', itemIds: [id, 'a'] });
    expect(readdirSync(h.tempDir)).toEqual([]);
  }
});

test('T-K18: a version that changes after the press, before or while Microsoft is asked, is not replaced', async () => {
  quiet();
  const { h, stub, share, press, show, changes, itemOf, reset } = await connectedSharing();
  const change = (id: string) => Object.assign(itemOf(id), { eTag: '"another"' });
  // While the new content is fetched, of either file.
  for (const id of ['lib-a', 'a']) {
    reset();
    h.calls.length = 0;
    const key = keyOf(await share(REPLACE));
    stub.instead = (_, path) => {
      if (path.endsWith('/items/a/content')) change(id);
      return undefined;
    };
    const answer = await press(key, 'send');
    expect(answer.structuredContent?.card, id).toMatchObject({ title: 'Not replaced', detail: expect.stringMatching(/changed.*Nothing was changed/s) });
    expect(changes(), id).toEqual([]);
    expect(readdirSync(h.tempDir)).toEqual([]);
  }
  // Microsoft itself sees another version, or somebody has it open.
  for (const [status, title, words] of [
    [412, 'Not replaced', /changed/],
    [423, 'Not replaced', /open/],
    [403, 'Not replaced', /refused/],
    [503, 'Not finished', /did not say/],
  ] as const) {
    reset();
    h.calls.length = 0;
    stub.instead = ({ method }) => (method === 'PUT' ? new Response('zzmicrosoft', { status }) : undefined);
    const key = keyOf(await share(REPLACE));
    const answer = await press(key, 'send');
    expect(answer.structuredContent?.card, String(status)).toMatchObject({ title, detail: expect.stringMatching(words) });
    expect((await press(key, 'send')).isError).toBe(true);
    expect((await show(key)).structuredContent?.card).toMatchObject({ title });
    // Once, and never again by itself.
    expect(changes()).toEqual([PUT]);
    expect(readdirSync(h.tempDir)).toEqual([]);
  }
});

test('T-K18: it is only on work, only from its own OneDrive, only file for file and up to 249,000,000 bytes', async () => {
  const { h, share, itemOf, reset, changes } = await connectedSharing();
  reset('personal');
  const personal = await share({ alias: 'personal', action: 'replace', files: [`${PERSONAL_DRIVE}/a`], replaces: `${PERSONAL_DRIVE}/b` });
  expect(personal.isError).toBe(true);
  expect(textOf(personal)).toMatch(/personal OneDrive.*another name.*Nothing was done\.$/s);
  expect(h.calls).toEqual([]);

  reset();
  for (const wrong of [
    { files: [`${LIBRARY}/lib-b`] },
    { files: [`${PERSONAL_DRIVE}/a`] },
    { files: [`${WORK_DRIVE}/from`] },
    { files: [`${WORK_DRIVE}/missing`] },
    { replaces: `${LIBRARY}/lib-to` },
    { replaces: `${LIBRARY_2}/missing` },
    { replaces: `${PERSONAL_DRIVE}/a` },
  ]) {
    const refused = await share({ ...REPLACE, ...wrong });
    expect(refused, JSON.stringify(wrong)).toMatchObject({ isError: true });
    expect(keyOf(refused)).toBe('no-key');
  }
  itemOf('a').size = 249_000_001;
  expect(textOf(await share(REPLACE))).toContain('237 MB (249,000,000 bytes)');
  itemOf('a').size = 249_000_000;
  expect(keyOf(await share(REPLACE))).not.toBe('no-key');
  expect(changes()).toEqual([]);
});

test('T-K18: no copy request ever asks Microsoft to replace, in what is sent or in the code', async () => {
  const { h, share, press, tool, reset } = await connectedSharing();
  for (const [alias, drive] of [['work', WORK_DRIVE], ['personal', PERSONAL_DRIVE]] as const) {
    reset(alias);
    await tool('cec_copy_files', { alias, files: [`${drive}/a`], folder: `${drive}/to` });
    for (const args of [
      { action: 'copy', files: [`${drive}/b`], folder: `${drive}/shared` },
      ...(alias === 'work' ? [{ action: 'move', files: [`${drive}/a`], folder: `${LIBRARY}/lib-to` }, REPLACE] : []),
    ]) {
      expect((await press(keyOf(await share({ alias, ...args })), 'send')).isError, JSON.stringify(args)).toBeUndefined();
    }
  }
  const copies = h.calls.filter(({ url }) => /\/copy(?:\?|$)/.test(url)).map(({ url, headers, body }) => [headers.get('authorization')?.split('-').at(-1), new URL(url).search, body]);
  expect(copies).toHaveLength(5);
  // Microsoft does not take the wish for a personal OneDrive.
  for (const [alias, query, body] of copies) {
    expect(query).toBe(alias === 'work' ? '?@microsoft.graph.conflictBehavior=fail' : '');
    expect(body).not.toMatch(/conflict|replace/i);
  }
  const sources = readdirSync('src', { recursive: true, encoding: 'utf8' }).filter((name) => name.endsWith('.ts'));
  expect(sources.length).toBeGreaterThan(40);
  for (const name of sources) expect(readFileSync(join('src', name), 'utf8'), name).not.toMatch(/conflictBehavior\W{1,6}(?:replace|rename)|CONFLICT\]?\W{1,6}(?:replace|rename)/);
});

test('K3-5: new content that is not whole changes nothing, and leaves nothing on the disk', async () => {
  quiet();
  const { h, stub, share, press, changes } = await connectedSharing();
  for (const size of [2047, 2049]) {
    stub.contents.set('a', Buffer.alloc(size, 'x'));
    const answer = await press(keyOf(await share(REPLACE)), 'send');
    expect(answer.structuredContent?.card).toMatchObject({ title: 'Not replaced', detail: expect.stringContaining('Nothing was changed') });
    expect(readdirSync(h.tempDir)).toEqual([]);
  }
  expect(changes()).toEqual([]);
});

test('K3-4: without a disk that can be written replacing is refused, and copying goes on', async () => {
  const errors = quiet();
  // A file where the folder would be.
  const blocked = join(mkdtempSync(join(tmpdir(), 'cec-temp-')), 'file');
  writeFileSync(blocked, 'x');
  const { share, press } = await connectedSharing({ tempDir: join(blocked, 'files') });
  expect(JSON.stringify(errors.mock.calls)).toContain('temporary');
  const refused = await share(REPLACE);
  expect(refused.isError).toBe(true);
  expect(textOf(refused)).toMatch(/temporary.*Nothing was done\.$/s);
  const copied = await press(keyOf(await share({ action: 'copy', files: [`${WORK_DRIVE}/a`], folder: `${LIBRARY}/lib-to` })), 'send');
  expect(copied.isError).toBeUndefined();
});

test('K3-4: a disk that fails after the start is not taken for an uncertain change', async () => {
  const errors = quiet();
  const { h, share, press, changes } = await connectedSharing();
  const key = keyOf(await share(REPLACE));
  rmSync(h.tempDir, { recursive: true });
  const answer = await press(key, 'send');
  expect(answer.structuredContent?.card).toMatchObject({ title: 'Not replaced', detail: expect.stringMatching(/temporary disk.*Nothing was changed/s) });
  expect(changes()).toEqual([]);
  expect(JSON.stringify(errors.mock.calls)).not.toContain(h.tempDir);
});

test('K3-4: without the switch for the file tools there is no folder on the disk', async () => {
  const [off, on] = [await connectedFinding({ filesEnabled: false }), await connectedFinding()];
  expect([existsSync(off.h.tempDir), existsSync(on.h.tempDir)]).toEqual([false, true]);
});

test('K3-5: over a real connection the content goes with its length, whole, and an answer that refuses is heard', async () => {
  const seen: { headers: IncomingHttpHeaders; method?: string; url?: string; length: number }[] = [];
  let status = 200;
  const server = createServer((request, response) => {
    let length = 0;
    request.on('data', (piece: Buffer) => (length += piece.length));
    request.on('end', () => {
      seen.push({ headers: request.headers, method: request.method, url: request.url, length });
      response.writeHead(status, { 'content-type': 'application/json' }).end('{}');
    });
  });
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
  try {
    const { port } = server.address() as AddressInfo;
    const client = createFileClient((input, init) => fetch(String(input).replace('https://graph.microsoft.com', `http://127.0.0.1:${port}`), init), new Outbox());
    const path = join(mkdtempSync(join(tmpdir(), 'cec-temp-')), 'content');
    writeFileSync(path, Buffer.alloc(30 * MB, 'y'));
    await client.replace('sample-pass', '/drives/d/items/i', '"version"', { path, size: 30 * MB });
    expect(seen).toEqual([{ headers: expect.objectContaining({ 'content-length': String(30 * MB), 'if-match': '"version"' }), method: 'PUT', url: '/v1.0/drives/d/items/i/content', length: 30 * MB }]);
    expect(seen[0]?.headers['transfer-encoding']).toBeUndefined();
    status = 412;
    await expect(client.replace('sample-pass', '/drives/d/items/i', '"version"', { path, size: 30 * MB })).rejects.toMatchObject({ status: 412 });
  } finally {
    server.closeAllConnections();
    server.close();
  }
});
