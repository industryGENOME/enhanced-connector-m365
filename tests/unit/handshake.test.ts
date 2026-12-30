import { expect, test } from 'vitest';
import { get, harness, initializeParams, mcp, ORIGIN, postForm } from '../helpers.js';

test('T-A1: an MCP request with no token gets 401 with a resource_metadata pointer whose resource matches the MCP address', async () => {
  const h = await harness();
  const response = await mcp(h, 'initialize', initializeParams);
  expect(response.status).toBe(401);
  const pointer = /^Bearer .*resource_metadata="([^"]+)"/.exec(response.headers.get('www-authenticate') ?? '')?.[1];
  expect(pointer).toBeDefined();
  const metadata = await get(h, pointer as string);
  expect(metadata.status).toBe(200);
  expect(await metadata.json()).toMatchObject({ resource: `${ORIGIN}/mcp`, authorization_servers: [ORIGIN] });
});

test('A1: a made-up token gets the same 401, marked invalid_token', async () => {
  const h = await harness();
  const response = await mcp(h, 'initialize', initializeParams, 'not-a-token');
  expect(response.status).toBe(401);
  expect(response.headers.get('www-authenticate')).toContain('error="invalid_token"');
  expect(response.headers.get('www-authenticate')).toContain('resource_metadata=');
});

test('A1: an oversized request is refused as too large', async () => {
  const h = await harness();
  const response = await postForm(h, '/oauth/token', { grant_type: 'x'.repeat(1_100_000) });
  expect(response.status).toBe(413);
});

test('A1: the 401 covers every method on the MCP address', async () => {
  const h = await harness();
  for (const method of ['GET', 'DELETE']) {
    expect((await h.app.request(`${ORIGIN}/mcp`, { method })).status).toBe(401);
  }
});
