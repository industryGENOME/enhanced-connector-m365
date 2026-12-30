import { afterEach, expect, test, vi } from 'vitest';
import { createFileClient } from '../../src/microsoft/file-client.js';
import { Outbox } from '../../src/microsoft/graph.js';
import { GRAPH } from '../helpers.js';
import { connectedFiles, downloadOf, manyBytes, MB } from '../sample-files.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const PASS = 'sample-pass';
const PATH = '/drives/sample-drive/items/sample-item';
const ADDRESS = 'https://sample-my.sharepoint.com/_layouts/15/download.aspx?file=1';
const sentOn = (location = ADDRESS) => new Response(null, { status: 302, headers: { location } });

/** A file client whose answers are these, in order, and what it asked for. */
function clientOf(...answers: ((init: RequestInit) => Response | Promise<Response>)[]) {
  const asked: { url: string; init: RequestInit }[] = [];
  const client = createFileClient(async (input, init = {}) => {
    asked.push({ url: String(input), init });
    const answer = answers[asked.length - 1];
    if (!answer) throw new Error('one request too many');
    return answer(init);
  }, new Outbox());
  return { client, asked };
}

/** An answer in small pieces, without its length in advance. It ends with `then`, which may never do so. */
const inPieces = (pieces: Uint8Array[], signal?: AbortSignal | null, isEndless = false) =>
  new Response(
    new ReadableStream<Uint8Array<ArrayBuffer>>({
      start(controller) {
        for (const piece of pieces) controller.enqueue(Uint8Array.from(piece));
        if (!isEndless) controller.close();
        // As the real `fetch` does with its body.
        else signal?.addEventListener('abort', () => controller.error(signal.reason));
      },
    }),
  );

test('T-K9: a file comes with the same bytes by a redirect and by a direct answer, and our pass goes to Microsoft Graph alone', async () => {
  const bytes = manyBytes(3 * MB + 5);
  const pieces = [bytes.subarray(0, 10), bytes.subarray(10, 2 * MB), bytes.subarray(2 * MB)];
  const byRedirect = clientOf(() => sentOn(), () => inPieces(pieces));
  expect(Buffer.compare(await byRedirect.client.download(PASS, PATH, bytes.length), bytes)).toBe(0);
  const direct = clientOf(() => inPieces(pieces));
  expect(Buffer.compare(await direct.client.download(PASS, PATH, bytes.length), bytes)).toBe(0);

  for (const { asked } of [byRedirect, direct]) {
    expect(asked[0]?.url).toBe(`${GRAPH}${PATH}/content`);
    expect(asked[0]?.init).toMatchObject({ method: 'GET', redirect: 'manual', headers: { authorization: `Bearer ${PASS}` } });
    for (const { init } of asked) expect(init.signal).toBeInstanceOf(AbortSignal);
  }
  expect(direct.asked).toHaveLength(1);
  expect(byRedirect.asked).toHaveLength(2);
  const second = byRedirect.asked[1];
  expect(second?.url).toBe(ADDRESS);
  expect(second?.init.redirect).toBe('error');
  expect(JSON.stringify([...new Headers(second?.init.headers)]) + second?.url).not.toMatch(/authorization|cookie|sample-pass/i);
  // An empty file is a file as well.
  expect(await clientOf(() => new Response(null)).client.download(PASS, PATH, 0)).toHaveLength(0);
});

test('T-K9: another host, no address, a second redirect and any other answer are refused, with no further request', async () => {
  for (const location of [
    'https://files.sample.test/zzpath',
    'https://x.sharepoint.com.sample.test/zzpath',
    'https://x.sharepoint.com@sample.test/zzpath',
    'https://x.sharepoint.com:8443/zzpath',
    'http://x.sharepoint.com/zzpath',
    'https://graph.microsoft.com/v1.0/zzpath',
    '/zzpath',
    '',
  ]) {
    const { client, asked } = clientOf(() => sentOn(location));
    const failure = await client.download(PASS, PATH, 1).catch((error: Error) => error);
    expect(failure, location).toBeInstanceOf(Error);
    // At most the name of the host, which may be logged.
    expect(String(failure)).not.toMatch(/zzpath|https?:|sample-pass/);
    expect(asked, location).toHaveLength(1);
  }
  const twice = clientOf(() => sentOn(), () => sentOn());
  await expect(twice.client.download(PASS, PATH, 1)).rejects.toThrow('302');
  expect(twice.asked).toHaveLength(2);
  for (const status of [201, 204, 206, 301, 303, 307, 308, 401, 404, 500]) {
    const answer = () => new Response(null, { status, headers: { location: ADDRESS } });
    const first = clientOf(answer);
    await expect(first.client.download(PASS, PATH, 0), String(status)).rejects.toThrow(String(status));
    expect(first.asked).toHaveLength(1);
    await expect(clientOf(() => sentOn(), answer).client.download(PASS, PATH, 0), String(status)).rejects.toThrow(String(status));
  }
});

test('T-K9: a file that is shorter or longer than Microsoft said is refused, and none over 25 MB is taken into memory', async () => {
  const bytes = manyBytes(100);
  for (const size of [99, 101, 0]) {
    for (const answers of [[() => inPieces([bytes])], [() => sentOn(), () => inPieces([bytes.subarray(0, 60), bytes.subarray(60)])]]) {
      await expect(clientOf(...answers).client.download(PASS, PATH, size), String(size)).rejects.toThrow(/larger|smaller/);
    }
  }
  const large = clientOf();
  await expect(large.client.download(PASS, PATH, 25 * MB + 1)).rejects.toThrow('memory');
  expect(large.asked).toEqual([]);
});

test('T-K9: a larger file comes in pieces, and no byte over the size is given on', async () => {
  const piece = manyBytes(MB);
  const stream = async (count: number, size: number) => {
    let sent = 0;
    const body = new ReadableStream<Uint8Array<ArrayBuffer>>({
      pull(controller) {
        if (sent === count) controller.close();
        else controller.enqueue(piece);
        sent += 1;
      },
    });
    let given = 0;
    const { client } = clientOf(() => sentOn(), () => new Response(body));
    const failure = await (async () => {
      for await (const part of client.stream(PASS, PATH, size)) given += part.length;
    })().catch((error: Error) => error);
    return { given, failure };
  };
  expect(await stream(30, 30 * MB)).toEqual({ given: 30 * MB, failure: undefined });
  const longer = await stream(31, 30 * MB);
  expect(longer).toEqual({ given: 30 * MB, failure: expect.any(Error) });
  expect(await stream(29, 30 * MB)).toEqual({ given: 29 * MB, failure: expect.any(Error) });
});

test('T-K9: a transfer ends after 60 seconds without a byte, or after 10 minutes', async () => {
  vi.useFakeTimers();
  const settled = (work: Promise<unknown>) => {
    const state = { end: undefined as unknown };
    work.catch((error: Error) => (state.end = error.message));
    return state;
  };
  // Nothing comes at all, first from Microsoft Graph and then after the first bytes.
  const never = (init: RequestInit) => new Promise<Response>((_, reject) => init.signal?.addEventListener('abort', () => reject(init.signal?.reason as Error)));
  for (const answers of [[never], [() => sentOn(), never], [(init: RequestInit) => inPieces([manyBytes(5)], init.signal, true)]]) {
    const state = settled(clientOf(...answers).client.download(PASS, PATH, 10));
    await vi.advanceTimersByTimeAsync(59_000);
    expect(state.end).toBeUndefined();
    await vi.advanceTimersByTimeAsync(2_000);
    expect(state.end).toContain('too long');
  }

  // A byte every 50 seconds goes on, until the 10 minutes are over.
  const slow = clientOf((init) => {
    const body = new ReadableStream<Uint8Array<ArrayBuffer>>({
      start(controller) {
        const beat = setInterval(() => controller.enqueue(new Uint8Array(1)), 50_000);
        init.signal?.addEventListener('abort', () => {
          clearInterval(beat);
          controller.error(init.signal?.reason);
        });
      },
    });
    return new Response(body);
  });
  const state = settled(slow.client.download(PASS, PATH, 1000));
  await vi.advanceTimersByTimeAsync(599_000);
  expect(state.end).toBeUndefined();
  await vi.advanceTimersByTimeAsync(2_000);
  expect(state.end).toContain('too long');
  expect(vi.getTimerCount()).toBe(0);
});

test('T-K9: attaching to an email works by a direct answer as by a redirect, also when Microsoft names no address with the file', async () => {
  for (const isDirect of [true, false]) {
    const mail = await connectedFiles();
    mail.drive.items = mail.drive.items.map((item) => ({ ...item, '@microsoft.graph.downloadUrl': undefined }));
    mail.drive.atContent = (id) => {
      const item = mail.drive.items.find((each) => each.id === id);
      return isDirect ? new Response(item?.content as Uint8Array<ArrayBuffer>) : sentOn(downloadOf(id));
    };
    const { sent } = await mail.sendAfterYes([{ work_area: 'offer.pdf' }]);
    expect(sent.isError).toBe(false);
    expect(mail.box.sent).toBe(true);
    expect(mail.box.draft?.attachments).toMatchObject([
      { name: 'offer.pdf', contentBytes: Buffer.from('content of offer.pdf').toString('base64') },
    ]);
    expect(mail.outside().map(({ url }) => url)).toEqual(isDirect ? [] : [downloadOf('id-of-offer.pdf')]);
    for (const { headers } of mail.outside()) expect(headers.has('authorization')).toBe(false);
  }
});
