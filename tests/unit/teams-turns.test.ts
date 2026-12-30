import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import type { LinkedAccount } from '../../src/accounts/store.js';
import { createGraphClient, Outbox, type GraphDeps } from '../../src/microsoft/graph.js';
import { GRAPH } from '../helpers.js';
import { MicrosoftLimit } from '../sample-limit.js';

const NOW = Date.parse('2027-01-15T15:00:00Z');
beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: NOW });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const settle = () => vi.advanceTimersByTimeAsync(0);
const busy = () => new Response('zzwords', { status: 429, headers: { 'retry-after': '3' } });
const TEAMS_SEARCH = { requests: [{ entityTypes: ['chatMessage'], query: { queryString: 'x' } }] };
const FILE_SEARCH = { requests: [{ entityTypes: ['driveItem'], query: { queryString: 'x' } }] };

interface Asked {
  path: string;
  at: number;
  answer(response: Response): void;
  fail(error: Error): void;
}

function graphWith(fetchStub: typeof fetch) {
  let passes = 0;
  const graph = createGraphClient({
    configured: [{ alias: 'work' }, { alias: 'other' }],
    accounts: { renewSignIn: async (_: string, __: LinkedAccount, renew: (token: string) => Promise<{ accessToken: string }>) => (await renew('x')).accessToken },
    microsoft: { renew: async () => ({ accessToken: `pass-${(passes += 1)}`, refreshToken: 'x' }) },
    fetch: fetchStub,
    outbox: new Outbox(),
  } as unknown as GraphDeps);
  const passOf = (alias = 'work') => graph.passFor('person', { alias, identity: `identity-of-${alias}` } as LinkedAccount, [], '');
  return { graph, passOf };
}

/** Requests stay under way until the test answers them. */
function held() {
  const asked: Asked[] = [];
  const made = graphWith(
    (url) =>
      new Promise((resolve, reject) => {
        asked.push({ path: String(url).slice(GRAPH.length), at: Date.now() - NOW, answer: resolve, fail: reject });
      }),
  );
  return { asked, ...made };
}

test('P1-2: the stand-in answers 429 to a second request at once in Teams or Planner, and to one that comes within a second', async () => {
  const limit = new MicrosoftLimit();
  const headers = new Headers({ authorization: 'Bearer x' });
  const ask = (path: string) => limit.take({ method: 'GET', url: `${GRAPH}${path}`, body: '', headers, limited: true }, () => Response.json({}));
  const statuses = async (...work: Promise<Response>[]) => (await Promise.all(work)).map(({ status }) => status);
  expect(await statuses(ask('/chats/a'), ask('/chats/b'))).toEqual([200, 429]);
  expect(await statuses(ask('/planner/tasks/a'), ask('/me/planner/tasks'))).toEqual([200, 429]);
  vi.setSystemTime(NOW + 5000);
  for (const path of ['/chats/a/messages', '/me/chats?$top=5', '/teams/t/channels/c/messages']) {
    expect(await statuses(ask(path)), path).toEqual([200]);
    vi.setSystemTime(Date.now() + 999);
    expect(await statuses(ask(path)), path).toEqual([429]);
    vi.setSystemTime(Date.now() + 1000);
    expect(await statuses(ask(path)), path).toEqual([200]);
  }
  expect(limit.refused).toBe(5);
});

test('P1-2: many requests at the same time keep every limit of Teams, Planner and the mailbox', async () => {
  const limit = new MicrosoftLimit();
  const { graph, passOf } = graphWith((url, init) =>
    limit.take({ method: init?.method ?? 'GET', url: String(url), body: String(init?.body ?? ''), headers: new Headers(init?.headers), limited: true }, () => Response.json({})),
  );
  const pass = await passOf();
  const paths = [
    ...['/me/chats?$top=50', '/chats/19%3Aa%40thread.v2/messages', "/chats('19:a@thread.v2')/messages?$skiptoken=x", '/chats/19%3Ab%40thread.v2'],
    ...['/me/joinedTeams', '/me/teamwork/associatedTeams', '/teams/t/incomingChannels', '/teams/t/channels', '/teams/t/channels/c/messages', '/planner/tasks/a', '/me/planner/tasks', '/planner/plans/p/buckets'],
    ...['/me/contacts', '/me/todo/lists', '/me/events/a', '/me/messages/a'],
  ];
  const work = [
    ...[...paths, ...paths, ...paths].map((path) => graph.request(pass, 'GET', path)),
    ...[1, 2, 3].map(() => graph.request(pass, 'POST', '/search/query', TEAMS_SEARCH)),
  ];
  vi.setTimerTickMode('nextTimerAsync');
  await Promise.all(work);
  expect(limit.refused).toBe(0);
  expect([limit.most, limit.mostOfTeams, limit.mostOfPlanner].map((most) => [...most.values()])).toEqual([[3], [1], [1]]);
});

test('P1-2: Teams and Planner take no turn of the mailbox and none of each other, and two people do not wait for each other', async () => {
  const { asked, graph, passOf } = held();
  const [work, igAgain, other] = [await passOf(), await passOf(), await passOf('other')];
  const sent = async (...work: (readonly [pass: string, path: string])[]) => {
    asked.length = 0;
    for (const [pass, path] of work) void graph.request(pass, 'GET', path);
    await settle();
    return asked.map(({ path }) => path);
  };
  // Contacts and To Do count as the mailbox.
  expect(await sent([work, '/me/todo/lists'], [work, '/me/contacts'], [igAgain, '/me/todo/lists/l'], [work, '/me/contacts/c'])).toHaveLength(3);
  expect(await sent([work, '/me/joinedTeams'], [igAgain, '/chats/a'], [work, '/me/teamwork/associatedTeams'])).toEqual(['/me/joinedTeams']);
  expect(await sent([work, '/planner/tasks/a'], [igAgain, '/me/planner/tasks'])).toEqual(['/planner/tasks/a']);
  expect(await sent([other, '/me/joinedTeams'], [other, '/planner/tasks/b'], [other, '/me/contacts'])).toHaveLength(3);
  // What only begins like one of those counts as the mailbox, whose turns are all taken.
  expect(await sent([work, '/me/chats-like'], [work, '/me/plannerish'], [work, '/teamsters'])).toEqual([]);
});

test('P1-2: a second passes between the end of one request and the next for the same chat, whoever asks and however its ID is written', async () => {
  const { asked, graph, passOf } = held();
  const [work, other] = [await passOf(), await passOf('other')];
  const limits = vi.spyOn(AbortSignal, 'timeout');
  void graph.request(work, 'GET', '/chats/19%3Aa%40thread.v2/members');
  await settle();
  await vi.advanceTimersByTimeAsync(400);
  asked[0]?.answer(Response.json({}));
  await settle();
  void graph.request(work, 'GET', "/chats('19:a@thread.v2')/messages");
  void graph.request(other, 'GET', '/me/chats/19:a@thread.v2/messages');
  await vi.advanceTimersByTimeAsync(999);
  expect(asked).toHaveLength(1);
  // The time that a request may take does not run while it waits.
  expect(limits).toHaveBeenCalledTimes(1);
  await vi.advanceTimersByTimeAsync(1);
  expect(asked.map(({ at }) => at)).toEqual([0, 1400]);
  asked[1]?.answer(Response.json({}));
  await vi.advanceTimersByTimeAsync(1000);
  expect(asked.map(({ at }) => at)).toEqual([0, 1400, 2400]);
});

test('P1-2: while a request for a chat is under way nobody else asks for it, and its ID is forgotten a second after the last one', async () => {
  const { asked, graph, passOf } = held();
  const [work, other] = [await passOf(), await passOf('other')];
  const passes = vi.getTimerCount();
  void graph.request(work, 'GET', '/chats/a/messages');
  await settle();
  void graph.request(other, 'GET', '/chats/a/messages');
  await vi.advanceTimersByTimeAsync(5000);
  expect(asked).toHaveLength(1);
  asked[0]?.answer(Response.json({}));
  await vi.advanceTimersByTimeAsync(999);
  expect(asked).toHaveLength(1);
  await vi.advanceTimersByTimeAsync(1);
  expect(asked.map(({ at }) => at)).toEqual([0, 6000]);
  asked[1]?.answer(Response.json({}));
  await vi.advanceTimersByTimeAsync(1000);
  expect(vi.getTimerCount()).toBe(passes);
});

test('P1-2: a next page of the list of chats waits its second too, also where Microsoft names the person in it', async () => {
  const { asked, graph, passOf } = held();
  const pass = await passOf();
  void graph.request(pass, 'GET', '/me/chats?$top=50');
  await settle();
  asked[0]?.answer(Response.json({}));
  void graph.request(pass, 'GET', '/users/x/chats?$skiptoken=y');
  await vi.advanceTimersByTimeAsync(999);
  expect(asked).toHaveLength(1);
  await vi.advanceTimersByTimeAsync(1);
  expect(asked).toHaveLength(2);
});

test('P1-2: the list of chats of one person does not wait for that of another, and making a chat waits for neither', async () => {
  const { asked, graph, passOf } = held();
  const [work, other] = [await passOf(), await passOf('other')];
  void graph.request(work, 'GET', '/me/chats?$top=50');
  void graph.request(other, 'GET', '/me/chats?$top=50');
  await settle();
  expect(asked).toHaveLength(2);
  asked[0]?.answer(Response.json({}));
  await settle();
  void graph.request(work, 'POST', '/chats', {});
  await settle();
  expect(asked.map(({ path, at }) => [path, at]).at(-1)).toEqual(['/chats', 0]);
});

test('P1-2: a turn comes back after an answer, a refusal, a time-out, a broken connection and an answer that breaks off', async () => {
  const broken = () => new Response(new ReadableStream({ start: (controller) => controller.error(new TypeError('terminated')) }));
  const ends: ((each?: Asked) => void)[] = [
    (each) => each?.answer(Response.json({})),
    (each) => each?.answer(new Response('no', { status: 403 })),
    (each) => each?.answer(new Response('no', { status: 503 })),
    (each) => each?.fail(new DOMException('zz', 'TimeoutError')),
    (each) => each?.fail(new TypeError('fetch failed')),
    (each) => each?.answer(broken()),
  ];
  for (const path of ['/chats/a/messages', '/planner/tasks/a']) {
    const { asked, graph, passOf } = held();
    const pass = await passOf();
    for (const end of ends) {
      asked.length = 0;
      const work = Promise.allSettled([1, 2, 3].map(() => graph.request(pass, 'GET', path)));
      for (let done = 0; done < 3; done += 1) {
        await vi.advanceTimersByTimeAsync(1000);
        expect(asked).toHaveLength(done + 1);
        end(asked[done]);
      }
      await work;
    }
  }
});

test('P1-2: after a 429 a read and the search of Teams messages are sent once more, and nothing else is, the search of files included', async () => {
  for (const [method, path, content, tries] of [
    ['GET', '/chats/a/messages', undefined, 2],
    ['GET', '/planner/tasks/a', undefined, 2],
    ['POST', '/search/query', TEAMS_SEARCH, 2],
    ['POST', '/search/query', FILE_SEARCH, 1],
    ['POST', '/search/query', { requests: [...TEAMS_SEARCH.requests, ...FILE_SEARCH.requests] }, 1],
    ['POST', '/search/query', { requests: [] }, 1],
    ['POST', '/search/query', undefined, 1],
    ['POST', '/search/query/more', TEAMS_SEARCH, 1],
    ['PATCH', '/search/query', TEAMS_SEARCH, 1],
    ['POST', '/chats/a/messages', TEAMS_SEARCH, 1],
    ['POST', '/teams/t/channels/c/messages/m/replies', {}, 1],
    ['POST', '/me/contacts', {}, 1],
    ['PATCH', '/me/contacts/a', {}, 1],
    ['POST', '/me/todo/lists/l/tasks', {}, 1],
    ['PATCH', '/planner/tasks/a', {}, 1],
    ['POST', '/planner/tasks', {}, 1],
  ] as const) {
    const { asked, graph, passOf } = held();
    const work = expect(graph.request(await passOf(), method, path, content)).rejects.toMatchObject({ status: 429 });
    await settle();
    asked[0]?.answer(busy());
    await vi.advanceTimersByTimeAsync(60_000);
    asked[1]?.answer(busy());
    await work;
    await vi.advanceTimersByTimeAsync(60_000);
    expect(asked, `${method} ${path}`).toHaveLength(tries);
  }
});

test('P1-2: a clock that is set back makes nobody wait longer than a second', async () => {
  const { asked, graph, passOf } = held();
  const pass = await passOf();
  void graph.request(pass, 'GET', '/chats/a');
  await settle();
  asked[0]?.answer(Response.json({}));
  await settle();
  vi.setSystemTime(NOW - 3_600_000);
  void graph.request(pass, 'GET', '/chats/a');
  await vi.advanceTimersByTimeAsync(1000);
  expect(asked).toHaveLength(2);
});
