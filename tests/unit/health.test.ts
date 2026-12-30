import { expect, test } from 'vitest';
import { get, harness } from '../helpers.js';

test('T-E1: /health answers 200 with a fixed text, without a sign-in or any outbound call', async () => {
  const vaultCalls: string[] = [];
  const h = await harness({
    secrets: {
      get: async (name) => {
        vaultCalls.push(name);
        return '';
      },
      set: async (name) => void vaultCalls.push(name),
      delete: async (name) => void vaultCalls.push(name),
    },
  });
  const response = await get(h, '/health');
  expect(response.status).toBe(200);
  expect(response.headers.get('content-type')).toMatch(/^text\/plain/);
  expect(await response.text()).toBe('ok');
  expect(response.headers.get('set-cookie')).toBeNull();
  expect(h.calls).toEqual([]);
  expect(vaultCalls).toEqual([]);
});
