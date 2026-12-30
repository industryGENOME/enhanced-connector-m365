import { readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { decodeJwt } from 'jose';
import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { connectedClient, harness, refresh, type Harness, type TokenBody } from '../helpers.js';

/** Everything the app writes to its log during a test. */
let logged: string[];

beforeEach(() => {
  logged = [];
  for (const method of ['log', 'info', 'warn', 'error', 'debug'] as const) {
    vi.spyOn(console, method).mockImplementation((...parts: unknown[]) => void logged.push(parts.join(' ')));
  }
});

afterEach(() => {
  vi.restoreAllMocks();
  vi.useRealTimers();
});

/** Stops the clock; the function it returns sets it to that many seconds after this moment. */
const stopClock = () => {
  const start = Date.now();
  vi.useFakeTimers({ toFake: ['Date'], now: start });
  return (seconds: number) => void vi.setSystemTime(start + seconds * 1000);
};

const idOf = (token: string) => decodeJwt(token).jti;

const renew = async (h: Harness, clientId: string, token: string) => {
  const response = await refresh(h, clientId, token);
  expect(response.status).toBe(200);
  return ((await response.json()) as TokenBody).refresh_token;
};

const expectRefused = async (h: Harness, clientId: string, token: string) => {
  const response = await refresh(h, clientId, token);
  expect(response.status).toBe(400);
  expect(await response.json()).toMatchObject({ error: 'invalid_grant' });
};

/** A connection renewed once, with the clock stopped at the change-over. */
const renewedOnce = async () => {
  const h = await harness();
  const { clientId, tokens } = await connectedClient(h);
  const setClock = stopClock();
  const previous = tokens.refresh_token;
  return { h, clientId, setClock, previous, current: await renew(h, clientId, previous) };
};

/** The one connection's record in the state folder. */
const recordFile = (h: Harness) => {
  const folder = join(h.stateDir, 'families');
  const names = readdirSync(folder);
  expect(names).toHaveLength(1);
  return join(folder, names[0] as string);
};

const readRecord = (h: Harness) => JSON.parse(readFileSync(recordFile(h), 'utf8')) as Record<string, unknown>;

test('T-F1: the previous token works at 59 seconds, and its reply carries the same token ID as the first reply', async () => {
  const { h, clientId, setClock, previous, current } = await renewedOnce();
  setClock(59);
  const retried = await renew(h, clientId, previous);
  expect(idOf(retried)).toBe(idOf(current));
  expect(idOf(retried)).not.toBe(idOf(previous));
  // Freshly signed at the retry. The connection's own 30 days still run from the first reply.
  expect(decodeJwt(retried).iat).toBe((decodeJwt(current).iat as number) + 59);
  expect(logged).toEqual([]);
});

test.each(['first reply', "retry's reply"])('T-F2: the %s can be used for the next renewal', async (which) => {
  const { h, clientId, setClock, previous, current } = await renewedOnce();
  setClock(5);
  const retried = await renew(h, clientId, previous);
  const [used, other] = which === 'first reply' ? [current, retried] : [retried, current];
  setClock(3600);
  const next = await renew(h, clientId, used);
  expect(idOf(next)).not.toBe(idOf(used));
  // The two replies count as one token, so the other one is now the previous token.
  expect(idOf(await renew(h, clientId, other))).toBe(idOf(next));
});

test('T-F3: at 61 seconds the previous token gets invalid_grant and the current one stops working too', async () => {
  const { h, clientId, setClock, previous, current } = await renewedOnce();
  // A retry does not extend the 60 seconds.
  setClock(59);
  const retried = await renew(h, clientId, previous);
  setClock(61);
  for (const token of [previous, current, retried]) await expectRefused(h, clientId, token);
});

test('T-F4: a token two steps back ends the connection, even inside 60 seconds', async () => {
  const { h, clientId, setClock, previous: oldest, current: previous } = await renewedOnce();
  setClock(1);
  const current = await renew(h, clientId, previous);
  setClock(2);
  for (const token of [oldest, previous, current]) await expectRefused(h, clientId, token);
  expect(logged).toEqual([expect.stringContaining(' 1 s after the change-over')]);
});

test('T-F5: two renewals at the same moment both succeed with the same token ID', async () => {
  const h = await harness();
  const { clientId, tokens } = await connectedClient(h);
  const [one, two] = await Promise.all([1, 2].map(() => renew(h, clientId, tokens.refresh_token)));
  expect(idOf(one as string)).toBe(idOf(two as string));
  expect(idOf(one as string)).not.toBe(idOf(tokens.refresh_token));
});

test('T-F6: the retry works after the app has slept and woken, and the 60 seconds still end', async () => {
  const { h, clientId, setClock, previous, current } = await renewedOnce();
  const wake = () => harness({ stateDir: h.stateDir });
  setClock(59);
  expect(idOf(await renew(await wake(), clientId, previous))).toBe(idOf(current));
  setClock(61);
  await expectRefused(await wake(), clientId, previous);
  await expectRefused(await wake(), clientId, current);
});

test('T-F7: a replay writes one log line with no token, token ID, person or client', async () => {
  const { h, clientId, setClock, previous, current } = await renewedOnce();
  setClock(75);
  // Only the first of these ends the connection; after that it is unknown.
  for (const token of [previous, previous, current]) await expectRefused(h, clientId, token);
  expect(logged).toEqual([
    'A used refresh token was sent again 75 s after the change-over: that connection to Claude was ended',
  ]);
  const { sub, family } = decodeJwt(previous);
  for (const secret of [previous, current, idOf(previous), idOf(current), sub, family, clientId]) {
    expect(secret).toBeTruthy();
    expect(logged.join('\n')).not.toContain(secret);
  }
});

test('T-F7: an expired or unknown connection, another client and an expired token write no replay line', async () => {
  const expired = await renewedOnce();
  expired.setClock(61);
  writeFileSync(recordFile(expired.h), JSON.stringify({ ...readRecord(expired.h), expiresAt: Date.now() - 1 }));
  await expectRefused(expired.h, expired.clientId, expired.previous);
  vi.useRealTimers();

  const unknown = await renewedOnce();
  unknown.setClock(61);
  rmSync(recordFile(unknown.h));
  await expectRefused(unknown.h, unknown.clientId, unknown.previous);
  vi.useRealTimers();

  // Refused without ending the connection, so there is nothing to report either.
  const { h, clientId, setClock, previous, current } = await renewedOnce();
  setClock(61);
  await expectRefused(h, 'other-client', previous);
  expect(idOf(await renew(h, clientId, current))).toBeTruthy();
  setClock(31 * 24 * 3600);
  await expectRefused(h, clientId, previous);
  expect(logged).toEqual([]);
});

test('T-F8: no token is in the state folder after a renewal and a retry, only IDs and times', async () => {
  const { h, clientId, setClock, previous, current } = await renewedOnce();
  setClock(5);
  const retried = await renew(h, clientId, previous);
  expect(Object.keys(readRecord(h)).sort()).toEqual(['changedAt', 'current', 'expiresAt', 'previous']);
  const files = readdirSync(h.stateDir, { recursive: true, withFileTypes: true }).filter((f) => f.isFile());
  const written = files.map((f) => readFileSync(join(f.parentPath, f.name), 'utf8')).join('\n');
  for (const token of [previous, current, retried]) expect(written).not.toContain(token);
});

test("T-F8: a record in today's format still renews, and its next retry is accepted", async () => {
  const h = await harness();
  const { clientId, tokens } = await connectedClient(h);
  const today = { current: idOf(tokens.refresh_token), expiresAt: Date.now() + 1000 * 3600 };
  writeFileSync(recordFile(h), JSON.stringify(today));
  const current = await renew(h, clientId, tokens.refresh_token);
  expect(idOf(await renew(h, clientId, tokens.refresh_token))).toBe(idOf(current));
});

test("T-F7: a replay against a record in today's format is logged without a number of seconds", async () => {
  const { h, clientId, previous, current } = await renewedOnce();
  writeFileSync(recordFile(h), JSON.stringify({ current: idOf(current), expiresAt: Date.now() + 1000 * 3600 }));
  await expectRefused(h, clientId, previous);
  await expectRefused(h, clientId, current);
  expect(logged).toEqual(['A used refresh token was sent again: that connection to Claude was ended']);
});
