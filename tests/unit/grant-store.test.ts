import { mkdtempSync, readdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, expect, test, vi } from 'vitest';
import { GrantStore } from '../../src/oauth/grant-store.js';
import { harness, redeem, refresh, connectedClient, registeredClientId, signIn } from '../helpers.js';

afterEach(() => {
  vi.useRealTimers();
});

const later = (seconds: number) => {
  vi.useFakeTimers({ toFake: ['Date'] });
  vi.setSystemTime(Date.now() + seconds * 1000);
};

test('A4: files left half-written by a stop do not keep the app from starting, and are cleared', () => {
  const folder = mkdtempSync(join(tmpdir(), 'cec-state-'));
  new GrantStore(folder);
  for (const kind of ['codes', 'families']) {
    writeFileSync(join(folder, kind, 'left-over.json.new'), '');
    writeFileSync(join(folder, kind, 'damaged.json'), '{"expi');
  }
  expect(() => new GrantStore(folder)).not.toThrow();
  for (const kind of ['codes', 'families']) expect(readdirSync(join(folder, kind))).toEqual([]);
});

test('A4: a damaged refresh-token record gives invalid_grant, not a server error', async () => {
  const h = await harness();
  const { clientId, tokens } = await connectedClient(h);
  const families = join(h.stateDir, 'families');
  for (const name of readdirSync(families)) writeFileSync(join(families, name), '');
  const response = await refresh(h, clientId, tokens.refresh_token);
  expect(response.status).toBe(400);
  expect(await response.json()).toMatchObject({ error: 'invalid_grant' });
});

test('A4: a code stops working after a minute', async () => {
  const h = await harness();
  const client = await registeredClientId(h);
  const { code, verifier } = await signIn(h, client);
  expect(code).not.toBe('');
  later(61);
  const response = await redeem(h, client, code, verifier);
  expect(response.status).toBe(400);
  expect(await response.json()).toMatchObject({ error: 'invalid_grant' });
});

test('A4: records past their time are cleared', () => {
  const folder = mkdtempSync(join(tmpdir(), 'cec-state-'));
  const store = new GrantStore(folder);
  store.startFamily('old', 'token', Date.now() + 1000);
  later(2);
  store.startFamily('new', 'token', Date.now() + 1000);
  expect(readdirSync(join(folder, 'families'))).toHaveLength(1);
});
