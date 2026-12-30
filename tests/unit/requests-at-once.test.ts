import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import type { LinkedAccount } from '../../src/accounts/store.js';
import { inOneCall, waitInCall } from '../../src/busy.js';
import { createFileClient } from '../../src/microsoft/file-client.js';
import { FileJobs } from '../../src/microsoft/file-jobs.js';
import { createGraphClient, Outbox, type GraphDeps } from '../../src/microsoft/graph.js';
import { SavingJobs, type NewFile, type SavingJobsDeps } from '../../src/microsoft/saving-jobs.js';
import { savingWords } from '../../src/microsoft/saving-words.js';
import { GRAPH } from '../helpers.js';
import { callNewer } from '../sample-box.js';
import { keyOf } from '../sample-card.js';
import { quiet } from '../sample-hostile.js';
import { connectedBoxes, idsOf, mails, REPLY_ON, TURN_ON } from '../sample-mailbox.js';
import { connectedOwn, ownMeeting, theirMeeting } from '../sample-own.js';
import { connectedPage, PAGE_KINDS, pathIn } from '../sample-page.js';

const NOW = Date.parse('2027-01-15T15:00:00Z');
beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: NOW });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

/** Lets everything run that needs no time. */
const settle = () => vi.advanceTimersByTimeAsync(0);
const busy = (after?: string) => new Response('zzwords', { status: 429, headers: after === undefined ? {} : { 'retry-after': after } });
const PASS_WORK = 'Bearer sample-microsoft-mail-pass-work';

interface Asked {
  method: string;
  path: string;
  at: number;
  pass: string | null;
  answer(response: Response): void;
  fail(error: Error): void;
}

/** A client of Microsoft Graph whose requests stay under way until the test answers them. Each pass is another one. */
function heldGraph(expiresIn?: number) {
  const asked: Asked[] = [];
  let passes = 0;
  const fetchStub: typeof fetch = (url, init) =>
    new Promise((resolve, reject) => {
      const pass = new Headers(init?.headers).get('authorization');
      asked.push({ method: init?.method ?? '', path: String(url).slice(GRAPH.length), at: Date.now() - NOW, pass, answer: resolve, fail: reject });
    });
  const outbox = new Outbox();
  const graph = createGraphClient({
    configured: [{ alias: 'work' }, { alias: 'other' }],
    accounts: { renewSignIn: async (_: string, __: LinkedAccount, renew: (token: string) => Promise<{ accessToken: string }>) => (await renew('x')).accessToken },
    microsoft: { renew: async () => ({ accessToken: `pass-${(passes += 1)}`, refreshToken: 'x', expiresIn }) },
    fetch: fetchStub,
    outbox,
  } as unknown as GraphDeps);
  const passOf = (alias = 'work') => graph.passFor('person', { alias, identity: `identity-of-${alias}` } as LinkedAccount, [], '');
  return { asked, graph, passOf, files: createFileClient(fetchStub, outbox) };
}
const ofAll = (work: Promise<unknown>[]) => Promise.allSettled(work);

test('T-N2: 50 emails on the card are never looked at with more than 3 requests at once, and neither are they after the press', async () => {
  const { h, fileMany, open, changes } = await connectedBoxes({ messages: mails(50) });
  const card = await open(await fileMany());
  expect([...h.limit.most.values()]).toEqual([3]);
  h.limit.most.clear();
  await card.press('Move');
  expect(card.text()).toMatch(/^50 emails moved, /);
  expect([...h.limit.most.values()]).toEqual([3]);
  expect(changes()).toHaveLength(50);
});

test('T-N2: two calls at the same time have 3 requests at once between them, and so has a call with a pass of its own', async () => {
  let passes = 0;
  const renewal = () =>
    Response.json({ access_token: `sample-microsoft-mail-pass-${(passes += 1)}`, refresh_token: 'sample-refresh', expires_in: 3599 });
  const { h, file, box } = await connectedBoxes({ messages: mails(20) }, { renewal });
  const ids = idsOf(box.messages);
  // Counted over all passes, as each of the two calls has another one.
  let now = 0;
  let most = 0;
  const { take } = h.limit;
  h.limit.take = async (call, answer) => {
    now += 1;
    most = Math.max(most, now);
    return take.call(h.limit, call, answer).finally(() => (now -= 1));
  };
  const both = await Promise.all([file({ message_ids: ids.slice(0, 10) }), file({ message_ids: ids.slice(10) })]);
  expect(both.map(({ isError }) => isError)).toEqual([false, false]);
  expect(h.limit.most.size).toBe(2);
  expect(most).toBe(3);
});

test('T-N2: a fourth request waits for its turn, in the order they came, and its time limit starts when it is sent', async () => {
  const limits = vi.spyOn(AbortSignal, 'timeout');
  const { asked, graph, passOf } = heldGraph();
  const [one, two] = [await passOf(), await passOf()];
  expect(one).not.toBe(two);
  const work = ofAll(['a', 'b', 'c', 'd', 'e'].map((name, index) => graph.request(index % 2 ? one : two, 'GET', `/me/messages/${name}`)));
  await settle();
  expect(asked.map(({ path }) => path.at(-1))).toEqual(['a', 'b', 'c']);
  expect(limits).toHaveBeenCalledTimes(3);
  await vi.advanceTimersByTimeAsync(60_000);
  expect(limits).toHaveBeenCalledTimes(3);
  asked[1]?.answer(Response.json({}));
  await settle();
  expect(asked.map(({ path }) => path.at(-1))).toEqual(['a', 'b', 'c', 'd']);
  expect(limits).toHaveBeenCalledTimes(4);
  for (const each of asked) each.answer(Response.json({}));
  await settle();
  asked[4]?.answer(Response.json({}));
  expect((await work).map(({ status }) => status)).toEqual(Array(5).fill('fulfilled'));
});

test('T-N2: two mailboxes do not wait for each other, and files take no turn', async () => {
  const { asked, graph, passOf } = heldGraph();
  const [work, other] = [await passOf('work'), await passOf('other')];
  for (let i = 0; i < 5; i += 1) void graph.request(work, 'GET', '/me/events/x');
  for (let i = 0; i < 5; i += 1) void graph.request(other, 'GET', '/me/events/y');
  await settle();
  expect(asked.filter(({ path }) => path.endsWith('x'))).toHaveLength(3);
  expect(asked.filter(({ path }) => path.endsWith('y'))).toHaveLength(3);
  asked.length = 0;
  for (const path of ['/me/drive/items/a', '/me/drive', '/drives/d/items/a', '/sites/s?$select=id', '/shares/u!x/driveItem']) void graph.request(work, 'GET', path);
  await settle();
  expect(asked).toHaveLength(5);
  // What only begins like one of those is no file.
  void graph.request(work, 'GET', '/me/drives-like');
  await settle();
  expect(asked).toHaveLength(5);
});

test('T-N2: a turn comes back after an answer, a refusal, a time-out and a broken connection, also where the answer breaks off', async () => {
  const { asked, graph, files, passOf } = heldGraph();
  const pass = await passOf();
  const broken = () => new Response(new ReadableStream({ start: (controller) => controller.error(new TypeError('terminated')) }));
  const ends: ((each: Asked | undefined) => void)[] = [
    (each) => each?.answer(Response.json({})),
    (each) => each?.answer(new Response(null, { status: 204 })),
    (each) => each?.answer(new Response('no', { status: 403 })),
    (each) => each?.answer(new Response('no', { status: 503 })),
    (each) => each?.fail(new DOMException('zz', 'TimeoutError')),
    (each) => each?.fail(new TypeError('fetch failed')),
    (each) => each?.answer(broken()),
  ];
  for (const end of ends) {
    for (const method of ['GET', 'POST'] as const) {
      asked.length = 0;
      const work = ofAll(Array.from({ length: 9 }, () => graph.request(pass, method, '/me/messages')));
      for (let done = 0; done < 9; done += 1) {
        await settle();
        expect(asked).toHaveLength(Math.min(9, done + 3));
        end(asked[done]);
      }
      await work;
    }
  }
  // The content of a file in an email holds its turn until all of it is there, or its reader leaves.
  const read = async (leaves: boolean) => {
    for await (const piece of files.attachment(pass, '/me/messages/m/attachments/a', 100)) if (leaves && piece) return;
  };
  const inTwo = () => new Response(new ReadableStream({ start: (controller) => (controller.enqueue(new Uint8Array(3)), controller.enqueue(new Uint8Array(3)), controller.close()) }));
  for (const [leaves, end] of [
    [false, (each: Asked | undefined) => each?.answer(inTwo())],
    [true, (each: Asked | undefined) => each?.answer(inTwo())],
    ...ends.slice(1).map((each) => [false, each] as const),
  ] as const) {
    asked.length = 0;
    const work = ofAll(Array.from({ length: 5 }, () => read(leaves)));
    for (let done = 0; done < 5; done += 1) {
      await settle();
      expect(asked).toHaveLength(Math.min(5, done + 3));
      end(asked[done]);
    }
    await work;
  }
});

test('T-N2: the limit holds for the look-up of people, at most 3 of them at once', async () => {
  const { h, ask } = await connectedPage('chat message');
  h.limit.most.clear();
  await ask({ to: Array.from({ length: 9 }, (_, i) => `nobody.${i}@sample.test`) });
  expect([...h.limit.most.values()]).toEqual([3]);
});

test('T-N2: nothing of a pass is kept longer than it can be used', async () => {
  const { passOf } = heldGraph(600);
  await passOf();
  await passOf('other');
  expect(vi.getTimerCount()).toBe(2);
  await vi.advanceTimersByTimeAsync(600_000);
  expect(vi.getTimerCount()).toBe(0);
});

test('T-N3: a read and the move of an email are sent once more after a 429, as late as Microsoft says, and hold no turn meanwhile', async () => {
  const inFive = new Date(NOW + 5000).toUTCString();
  for (const [method, path] of [['GET', '/me/messages/a'], ['GET', '/drives/d/items/i'], ['POST', '/me/messages/a%2Fb/move']] as const) {
    for (const [after, waited] of [
      ['7', 7000],
      ['0', 0],
      [inFive, 5000],
      [new Date(NOW - 5000).toUTCString(), 0],
      [undefined, 2000],
      ['', 2000],
      ['soon', 2000],
      ['-3', 2000],
      ['1.5', 2000],
    ] as const) {
      vi.setSystemTime(NOW);
      const { asked, graph, passOf } = heldGraph();
      const pass = await passOf();
      const work = graph.request(pass, method, path, method === 'POST' ? { destinationId: 'x' } : undefined);
      const [second, third] = [graph.request(pass, 'POST', '/me/messages'), graph.request(pass, 'POST', '/me/messages')];
      await settle();
      asked[0]?.answer(busy(after));
      const fourth = graph.request(pass, 'POST', '/me/messages');
      await settle();
      const isMailbox = path.startsWith('/me/');
      // Its turn went to the next one while it waits.
      if (waited > 0) expect(asked).toHaveLength(4);
      for (const each of asked.slice(1, 4)) if (each.path === '/me/messages') each.answer(Response.json({}));
      if (waited > 0) {
        await vi.advanceTimersByTimeAsync(waited - 1);
        expect(asked.filter((each) => each.path === path), String(after)).toHaveLength(1);
        await vi.advanceTimersByTimeAsync(1);
      }
      await settle();
      for (const each of asked) if (each.path === '/me/messages') each.answer(Response.json({}));
      await settle();
      const tries = asked.filter((each) => each.path === path);
      expect(tries.map(({ at }) => at), `${path} ${String(after)}`).toEqual([0, waited]);
      expect(tries.map(({ method: used }) => used)).toEqual([method, method]);
      tries[1]?.answer(Response.json({ id: 'a' }));
      expect(await (await work).json(), String(isMailbox)).toEqual({ id: 'a' });
      await Promise.all([second, third, fourth]);
    }
  }
});

test('T-N3: there is no third try, and no second one after any other end', async () => {
  const { asked, graph, passOf } = heldGraph();
  const pass = await passOf();
  for (const [method, path] of [['GET', '/me/messages/a'], ['POST', '/me/messages/a/move']] as const) {
    asked.length = 0;
    const twice = expect(graph.request(pass, method, path)).rejects.toMatchObject({ status: 429, message: 'Microsoft Graph answered 429' });
    await settle();
    asked[0]?.answer(busy('1'));
    await vi.advanceTimersByTimeAsync(1000);
    asked[1]?.answer(busy('1'));
    await twice;
    await vi.advanceTimersByTimeAsync(60_000);
    expect(asked).toHaveLength(2);
    for (const end of [
      ...[400, 401, 403, 404, 408, 409, 412, 500, 502, 503, 504].map((status) => (each?: Asked) => each?.answer(new Response(null, { status, headers: { 'retry-after': '1' } }))),
      (each?: Asked) => each?.fail(new DOMException('zz', 'TimeoutError')),
      (each?: Asked) => each?.fail(new TypeError('fetch failed')),
    ]) {
      asked.length = 0;
      const once = expect(graph.request(pass, method, path)).rejects.toThrow();
      await settle();
      end(asked[0]);
      await once;
      await vi.advanceTimersByTimeAsync(60_000);
      expect(asked).toHaveLength(1);
    }
  }
});

test('T-N3: one call waits at most 20 seconds in all, and ends at once where Microsoft asks for more', async () => {
  const { asked, graph, passOf } = heldGraph();
  const pass = await passOf();
  const get = (name: string) => graph.request(pass, 'GET', `/me/messages/${name}`);
  await inOneCall(async () => {
    const tooLong = expect(get('a')).rejects.toMatchObject({ status: 429 });
    await settle();
    asked[0]?.answer(busy('21'));
    await tooLong;
    expect(Date.now()).toBe(NOW);
    // Two that wait at the same time wait once.
    const both = Promise.all([get('b'), get('c')]);
    await settle();
    asked[1]?.answer(busy('15'));
    asked[2]?.answer(busy('15'));
    await vi.advanceTimersByTimeAsync(15_000);
    asked[3]?.answer(Response.json({}));
    asked[4]?.answer(Response.json({}));
    await both;
    // 5 of the 20 seconds are left.
    const over = expect(get('d')).rejects.toMatchObject({ status: 429 });
    await settle();
    asked[5]?.answer(busy('6'));
    await over;
    const last = get('e');
    await settle();
    asked[6]?.answer(busy('5'));
    await vi.advanceTimersByTimeAsync(5000);
    asked[7]?.answer(Response.json({}));
    await last;
  });
  expect(asked).toHaveLength(8);
  // The next call has its own.
  const next = inOneCall(() => get('f'));
  await settle();
  asked[8]?.answer(busy('20'));
  await vi.advanceTimersByTimeAsync(20_000);
  asked[9]?.answer(Response.json({}));
  await next;
});

test('T-N3: a job that goes on after its call was answered has 20 seconds of its own', async () => {
  const account = { alias: 'work', secretName: 'sample' } as LinkedAccount;
  const place = { open: async () => ({ path: 'sample', append: async () => {}, remove: async () => {} }), release: () => {} };
  const saved: string[] = [];
  const jobs = new SavingJobs({
    client: { save: async (_: string, __: string, name: string) => saved.push(name) && name },
    jobs: new FileJobs(),
    temp: { take: () => place },
    accounts: { list: () => [account] },
    audit: { begin: () => () => {} },
    words: savingWords(true),
  } as unknown as SavingJobsDeps);
  const waits: boolean[] = [];
  const file: NewFile = {
    name: 'a.txt',
    size: 1,
    async *fetch() {
      waits.push(await waitInCall(20_000), await waitInCall(1));
      yield new Uint8Array(1);
    },
    look: async () => ({ pass: 'sample', target: { drive: 'd', folder: 'f' } }) as never,
  };
  const call = inOneCall(async () => {
    expect(await waitInCall(15_000)).toBe(true);
    jobs.begin('person', { tool: 'cec_sample', account, approval: 'none', folderId: 'f', files: [file] } as unknown as Parameters<SavingJobs['begin']>[1]);
  });
  await vi.advanceTimersByTimeAsync(15_000);
  await call;
  await vi.advanceTimersByTimeAsync(20_000);
  expect(waits).toEqual([true, false]);
  expect(saved).toEqual(['a.txt']);
});

test('T-N3: filing goes on after a 429 on a look and on a move, each once more', async () => {
  const seen = new Map<string, number>();
  const graph = ({ method, url }: { method: string; url: string }) => {
    const key = `${method} ${url}`;
    seen.set(key, (seen.get(key) ?? 0) + 1);
    return /m-2(\?|\/move)/.test(url) && seen.get(key) === 1 ? busy('3') : undefined;
  };
  const { file, changes } = await connectedBoxes({}, { graph });
  let answer: Awaited<ReturnType<typeof file>> | undefined;
  void file().then((given) => (answer = given));
  await vi.waitFor(async () => {
    await vi.advanceTimersByTimeAsync(1000);
    expect(answer).toBeDefined();
  });
  expect(answer?.isError, answer?.text).toBe(false);
  expect(changes().map(({ what }) => what)).toEqual(['m-1', 'm-2', 'm-2', 'm-3'].map((id) => `POST /me/messages/${id}/move`));
  expect(Date.now() - NOW).toBeGreaterThanOrEqual(6000);
});

test('T-N4: after a 429 nothing that sends, saves, changes or cancels is sent a second time', async () => {
  const { asked, graph, files, passOf } = heldGraph();
  const pass = await passOf();
  for (const [method, path] of [
    ['POST', '/me/messages'],
    ['POST', '/me/messages/a/send'],
    ['POST', '/me/messages/a/createReply'],
    ['PATCH', '/me/messages/a'],
    ['POST', '/me/messages/a/attachments'],
    ['POST', '/me/messages/a/attachments/createUploadSession'],
    ['POST', '/me/events'],
    ['PATCH', '/me/events/a'],
    ['POST', '/me/events/a/cancel'],
    ['POST', '/me/events/a/accept'],
    ['POST', '/me/events/a/decline'],
    ['POST', '/chats'],
    ['POST', '/chats/a/messages'],
    ['POST', '/teams/t/channels/c/messages'],
    ['POST', '/teams/t/channels/c/messages/1/replies'],
    ['PATCH', '/me/mailboxSettings'],
    ['POST', '/drives/d/items/i/copy'],
    ['PATCH', '/drives/d/items/i'],
    ['POST', '/drives/d/items/i/createLink'],
    ['POST', '/shares/u!x/permission/grant'],
    // Not the move of one email, though it ends alike.
    ['POST', '/me/mailFolders/a/move'],
    ['POST', '/me/messages/a/b/move'],
    ['POST', '/me/messages/a/send?x=/move'],
    ['PATCH', '/me/messages/a/move'],
  ] as const) {
    asked.length = 0;
    const once = expect(graph.request(pass, method, path, {})).rejects.toMatchObject({ status: 429 });
    await settle();
    asked[0]?.answer(busy('1'));
    await once;
    await vi.advanceTimersByTimeAsync(60_000);
    expect(asked, `${method} ${path}`).toHaveLength(1);
  }
  const ended = expect(graph.endPermission(pass, '/drives/d/items/i/permissions/p')).rejects.toMatchObject({ status: 429 });
  asked[1]?.answer(busy('1'));
  await ended;
  const replaced = expect(files.replace(pass, '/drives/d/items/i', 'v', { path: 'package.json', size: 1 })).rejects.toMatchObject({ status: 429 });
  await settle();
  asked[2]?.answer(busy('1'));
  await replaced;
  await vi.advanceTimersByTimeAsync(60_000);
  expect(asked.map(({ method }) => method)).toEqual(['PATCH', 'DELETE', 'PUT']);
});

test('T-N4: each tool that sends or changes asks for it once where Microsoft answers 429, also at its second step', async () => {
  quiet();
  const changesOf = (calls: { method: string; url: string }[]) =>
    calls.filter(({ method, url }) => method !== 'GET' && url.startsWith(GRAPH)).map(({ method, url }) => `${method} ${url}`);
  for (const { kind, sent } of PAGE_KINDS) {
    for (let at = 1; at <= sent; at += 1) {
      const { h, ask, press } = await connectedPage(kind);
      const path = pathIn(await ask());
      let step = 0;
      const { take } = h.limit;
      h.limit.take = async (call, answer) => (call.method !== 'GET' && (step += 1) === at ? busy('1') : take.call(h.limit, call, answer));
      h.calls.length = 0;
      await press(path);
      await vi.advanceTimersByTimeAsync(60_000);
      const made = changesOf(h.calls);
      expect(made, `${kind}, step ${at}`).toHaveLength(at);
      expect(new Set(made).size).toBe(at);
    }
  }
  const graph = ({ method }: { method: string }) => (method === 'GET' ? undefined : busy('1'));
  const office = await connectedBoxes({ reply: { ...REPLY_ON } }, { graph });
  const own = await connectedOwn([ownMeeting()], { graph });
  const invited = await connectedOwn([theirMeeting()], { graph });
  for (const [what, { h, press }, prepare] of [
    ['on', office, () => office.office(TURN_ON)],
    ['off', office, () => office.office({ action: 'off' })],
    ['change', own, () => own.change({ subject: 'x' })],
    ['cancel', own, () => own.cancel()],
    ['answer', invited, () => invited.answer({ answer: 'accept' })],
  ] as const) {
    const key = keyOf(await prepare());
    h.calls.length = 0;
    expect((await press(key, 'send')).isError, what).toBe(true);
    await vi.advanceTimersByTimeAsync(60_000);
    expect(changesOf(h.calls), what).toHaveLength(1);
  }
  // A draft, without any question.
  const page = await connectedPage('email', { graph });
  page.h.calls.length = 0;
  await callNewer(page.h, page.token, 'cec_draft_mail', { ...page.args, kind: 'new' }, { capabilities: {} });
  await vi.advanceTimersByTimeAsync(60_000);
  expect(changesOf(page.h.calls)).toHaveLength(1);
  expect(page.h.calls.some(({ headers }) => headers.get('authorization') === PASS_WORK)).toBe(true);
});
