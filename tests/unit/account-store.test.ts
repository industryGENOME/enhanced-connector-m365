import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, expect, test, vi } from 'vitest';
import { keyVaultSecrets } from '../../src/accounts/key-vault.js';
import { AccountStore, type LinkedAccount } from '../../src/accounts/store.js';

afterEach(() => {
  vi.restoreAllMocks();
});

type Client = Parameters<typeof keyVaultSecrets>[0];
const failure = (statusCode: number) => Object.assign(new Error('sample vault failure'), { statusCode });

function client(errors: { delete?: Error; purge?: Error; empty?: boolean } = {}) {
  const calls: string[] = [];
  const stub = {
    getSecret: async (name: string) => {
      calls.push(`get ${name}`);
      return { value: errors.empty ? undefined : 'stored value' };
    },
    setSecret: async (name: string, value: string) => void calls.push(`set ${name} ${value}`),
    beginDeleteSecret: async (name: string) => {
      calls.push(`delete ${name}`);
      if (errors.delete) throw errors.delete;
      return { pollUntilDone: async () => void calls.push(`deleted ${name}`) };
    },
    purgeDeletedSecret: async (name: string) => {
      calls.push(`purge ${name}`);
      if (errors.purge) throw errors.purge;
    },
  };
  return { calls, secrets: keyVaultSecrets(stub as unknown as Client) };
}

test('B1: a secret is set by name, and deleting also purges the recoverable copy Key Vault keeps', async () => {
  const { calls, secrets } = client();
  await secrets.set('sample', 'value');
  await secrets.delete('sample');
  expect(calls).toEqual(['set sample value', 'delete sample', 'deleted sample', 'purge sample']);
});

test('F2: a secret is read by name, and one without a value is an error', async () => {
  const { calls, secrets } = client();
  expect(await secrets.get('sample')).toBe('stored value');
  expect(calls).toEqual(['get sample']);
  await expect(client({ empty: true }).secrets.get('sample')).rejects.toThrow();
});

test('B1: deleting a secret that is already gone succeeds', async () => {
  await client({ delete: failure(404), purge: failure(404) }).secrets.delete('sample');
});

test('B1: a refused purge is reported but the delete stands; a refused delete fails', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  await client({ purge: failure(403) }).secrets.delete('sample');
  expect(errors).toHaveBeenCalledTimes(1);
  await expect(client({ delete: failure(403) }).secrets.delete('sample')).rejects.toThrow();
});

const signedIn = {
  alias: 'work',
  type: 'work',
  identity: 'sample-identity',
  signInName: 'sample sign-in name',
  refreshToken: 'sample-refresh-token',
} as const;

function slowStore() {
  const vault = new Map<string, string>();
  const pause = () => new Promise((resolve) => setTimeout(resolve, 5));
  const store = new AccountStore(mkdtempSync(join(tmpdir(), 'cec-accounts-')), {
    get: async (name) => {
      await pause();
      return vault.get(name) ?? '';
    },
    set: async (name, value) => {
      await pause();
      vault.set(name, value);
    },
    delete: async (name) => {
      await pause();
      vault.delete(name);
    },
  });
  return { store, vault };
}

test('B1: linking one account twice at once gives one person and one secret', async () => {
  const { store, vault } = slowStore();
  const owners = await Promise.all([store.link(undefined, signedIn, true), store.link(undefined, signedIn, true)]);
  expect(new Set(owners).size).toBe(1);
  expect(vault.size).toBe(1);
});

test('B1: unlinking while signing in again never leaves a record without its secret', async () => {
  const { store, vault } = slowStore();
  const owner = (await store.link(undefined, signedIn, true)) as string;
  await Promise.all([store.unlink(owner, 'work'), store.link(owner, signedIn, false)]);
  expect(store.list(owner).map((account) => account.secretName)).toEqual([...vault.keys()]);
  expect(vault.size).toBe(1);
});

const renewed = { accessToken: 'sample-pass', refreshToken: 'sample-refresh-token-2' };

test('T-F21: a renewal and an unlink take turns, so an unlinked sign-in is never written back', async () => {
  const { store, vault } = slowStore();
  const link = async () => {
    const owner = (await store.link(undefined, signedIn, true)) as string;
    return { owner, account: store.list(owner)[0] as LinkedAccount };
  };

  // The renewal first: the unlink waits for it, then deletes what it stored.
  const first = await link();
  const [pass] = await Promise.all([
    store.renewSignIn(first.owner, first.account, async (stored) => {
      expect(stored).toBe('sample-refresh-token');
      return renewed;
    }),
    store.unlink(first.owner, 'work'),
  ]);
  expect(pass).toBe('sample-pass');
  expect(vault.size).toBe(0);

  // The unlink first: nothing goes to Microsoft and nothing is stored.
  const second = await link();
  const renew = vi.fn(async () => renewed);
  const unlinking = store.unlink(second.owner, 'work');
  await expect(store.renewSignIn(second.owner, second.account, renew)).rejects.toThrow();
  await unlinking;
  expect(renew).not.toHaveBeenCalled();
  expect(vault.size).toBe(0);
});

test('F2: a sign-in is not renewed for an account that was made read-only in the meantime', async () => {
  const { store, vault } = slowStore();
  const owner = (await store.link(undefined, signedIn, true)) as string;
  await store.setReadOnly(owner, 'work', false);
  const account = store.list(owner)[0] as LinkedAccount;
  const renew = vi.fn(async () => renewed);
  const switching = store.setReadOnly(owner, 'work', true);
  await expect(store.renewSignIn(owner, account, renew)).rejects.toThrow();
  await switching;
  expect(renew).not.toHaveBeenCalled();
  expect([...vault.values()]).toEqual(['sample-refresh-token']);
});
