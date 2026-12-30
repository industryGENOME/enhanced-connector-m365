import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { decodeJwt } from 'jose';
import { afterEach, expect, test, vi } from 'vitest';
import { connectedClient, harness, initializeParams, mcp, ORIGIN, refresh, type TokenBody } from '../helpers.js';

afterEach(() => {
  vi.useRealTimers();
});

const later = (seconds: number) => {
  vi.useFakeTimers({ toFake: ['Date'] });
  vi.setSystemTime(Date.now() + seconds * 1000);
};

test('T-A5: a used refresh token is rejected with invalid_grant and the new one works', async () => {
  const h = await harness();
  const { clientId, tokens } = await connectedClient(h);

  const first = await refresh(h, clientId, tokens.refresh_token);
  expect(first.status).toBe(200);
  const rotated = (await first.json()) as TokenBody;
  expect(rotated.refresh_token).not.toBe(tokens.refresh_token);

  // The new token is proved before any replay, because a replay ends the whole grant.
  const second = await refresh(h, clientId, rotated.refresh_token);
  expect(second.status).toBe(200);
  const latest = (await second.json()) as TokenBody;
  expect((await mcp(h, 'initialize', initializeParams, latest.access_token)).status).toBe(200);

  for (const dead of [tokens.refresh_token, latest.refresh_token]) {
    const response = await refresh(h, clientId, dead);
    expect(response.status).toBe(400);
    expect(await response.json()).toMatchObject({ error: 'invalid_grant' });
  }
});

test('A4: a replay after the 60 seconds for a retry ends its own grant only', async () => {
  const h = await harness();
  const replayed = await connectedClient(h);
  const other = await connectedClient(h, replayed.clientId);
  expect((await refresh(h, replayed.clientId, replayed.tokens.refresh_token)).status).toBe(200);
  later(61);
  expect((await refresh(h, replayed.clientId, replayed.tokens.refresh_token)).status).toBe(400);
  expect((await refresh(h, other.clientId, other.tokens.refresh_token)).status).toBe(200);
});

test('A4: two refreshes at once with one token both succeed, and the grant goes on', async () => {
  const h = await harness();
  const { clientId, tokens } = await connectedClient(h);
  const both = await Promise.all([1, 2].map(() => refresh(h, clientId, tokens.refresh_token)));
  expect(both.map((r) => r.status)).toEqual([200, 200]);
  for (const response of both) {
    const { refresh_token } = (await response.json()) as TokenBody;
    expect((await refresh(h, clientId, refresh_token)).status).toBe(200);
  }
});

test('A4: rotation and revocation survive the app going to sleep', async () => {
  const h = await harness();
  const wake = () => harness({ stateDir: h.stateDir });
  const { clientId, tokens } = await connectedClient(h);
  const first = await refresh(h, clientId, tokens.refresh_token);
  expect(first.status).toBe(200);
  const rotated = (await first.json()) as TokenBody;
  const second = await refresh(await wake(), clientId, rotated.refresh_token);
  expect(second.status).toBe(200);
  const latest = (await second.json()) as TokenBody;
  expect((await refresh(await wake(), clientId, tokens.refresh_token)).status).toBe(400);
  expect((await refresh(await wake(), clientId, latest.refresh_token)).status).toBe(400);
});

test('A4: a refresh token is refused for another client, when made up, and once expired', async () => {
  const h = await harness();
  const { clientId, tokens } = await connectedClient(h);
  for (const [client, token] of [
    ['other-client', tokens.refresh_token],
    [clientId, 'made-up'],
    [clientId, tokens.access_token],
  ] as const) {
    const response = await refresh(h, client, token);
    expect(response.status).toBe(400);
    expect(await response.json()).toMatchObject({ error: 'invalid_grant' });
  }
  later(366 * 24 * 3600);
  expect(await (await refresh(h, clientId, tokens.refresh_token)).json()).toMatchObject({ error: 'invalid_grant' });
});

test('A4: access tokens last 1 hour, are bound to the MCP address, and stop working after it', async () => {
  const h = await harness();
  const { tokens } = await connectedClient(h);
  expect(tokens).toMatchObject({ token_type: 'Bearer', expires_in: 3600 });
  const claims = decodeJwt(tokens.access_token);
  expect(claims.aud).toBe(`${ORIGIN}/mcp`);
  expect(claims.iss).toBe(ORIGIN);
  expect((claims.exp as number) - (claims.iat as number)).toBe(3600);

  expect((await mcp(h, 'initialize', initializeParams, tokens.access_token)).status).toBe(200);
  expect((await mcp(h, 'initialize', initializeParams, tokens.refresh_token)).status).toBe(401);
  later(3601);
  expect((await mcp(h, 'initialize', initializeParams, tokens.access_token)).status).toBe(401);
});

test('A4: no token is written to the state folder', async () => {
  const h = await harness();
  const { tokens } = await connectedClient(h);
  const files = readdirSync(h.stateDir, { recursive: true, withFileTypes: true }).filter((f) => f.isFile());
  expect(files.length).toBeGreaterThan(0);
  const written = files.map((f) => readFileSync(join(f.parentPath, f.name), 'utf8')).join('\n');
  for (const secret of [tokens.access_token, tokens.refresh_token, 'sample-microsoft']) {
    expect(written).not.toContain(secret);
  }
});
