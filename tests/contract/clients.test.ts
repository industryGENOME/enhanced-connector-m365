import { Socket } from 'node:net';
import { afterEach, expect, test, vi } from 'vitest';
import { CLAUDE_CALLBACK } from '../../src/config.js';
import {
  authorizePath,
  CIMD_URL,
  claudeMetadata,
  connectedClient,
  get,
  harness,
  initializeParams,
  mcp,
  ORIGIN,
  pkce,
  redeem,
  refresh,
  register,
  registeredClientId,
  signIn,
} from '../helpers.js';

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

test('T-A2: Claude’s Client ID Metadata Document yields a working client', async () => {
  const h = await harness();
  const { status, tokens } = await connectedClient(h, CIMD_URL);
  expect(status).toBe(200);
  expect((await mcp(h, 'initialize', initializeParams, tokens.access_token)).status).toBe(200);
});

test('T-A2: a Dynamic Client Registration request yields a working client', async () => {
  const h = await harness();
  const response = await register(h);
  expect(response.status).toBe(201);
  const client = (await response.json()) as Record<string, unknown>;
  expect(client).toMatchObject({ redirect_uris: [CLAUDE_CALLBACK], token_endpoint_auth_method: 'none' });
  expect(client).not.toHaveProperty('client_secret');
  const { status, tokens } = await connectedClient(h, client.client_id as string);
  expect(status).toBe(200);
  expect((await mcp(h, 'initialize', initializeParams, tokens.access_token)).status).toBe(200);
});

test('A2: a metadata document that is not Claude’s, or does not match, is refused', async () => {
  const code_challenge = pkce().challenge;
  const h = await harness();
  for (const client_id of [
    'https://attacker.sample.test/client.json',
    'https://claude.ai.attacker.sample.test/client.json',
    'https://claude.ai@attacker.sample.test/client.json',
    'http://claude.ai/oauth/sample-client-metadata',
    'https://169.254.169.254/metadata',
  ]) {
    expect((await get(h, authorizePath({ client_id, code_challenge }))).status).toBe(400);
  }
  expect(h.calls).toEqual([]);

  for (const cimd of [
    () => Response.json({ ...claudeMetadata, client_id: 'https://claude.ai/other' }),
    () => Response.json({ ...claudeMetadata, redirect_uris: ['https://attacker.sample.test/callback'] }),
    () => new Response('not json'),
    () => new Response('', { status: 404 }),
    () => new Response(JSON.stringify(claudeMetadata) + ' '.repeat(70_000)),
  ]) {
    const refused = await harness({ cimd });
    expect((await get(refused, authorizePath({ client_id: CIMD_URL, code_challenge }))).status).toBe(400);
  }
});

test('T-A4: discovery, registration and token endpoints answer with no outbound call and within 1 second', async () => {
  const h = await harness();
  const clientId = await registeredClientId(h);
  const { code, verifier } = await signIn(h, clientId);
  h.calls.length = 0;
  const connect = vi.spyOn(Socket.prototype, 'connect').mockImplementation(() => {
    throw new Error('outbound connection');
  });
  const globalFetch = vi.fn();
  vi.stubGlobal('fetch', globalFetch);

  const timed = async (send: () => Promise<Response>) => {
    const started = performance.now();
    const response = await send();
    expect(performance.now() - started).toBeLessThan(1000);
    expect(response.ok).toBe(true);
    return response;
  };
  await timed(() => get(h, '/.well-known/oauth-protected-resource/mcp'));
  await timed(() => get(h, '/.well-known/oauth-protected-resource'));
  await timed(() => get(h, '/.well-known/oauth-authorization-server'));
  await timed(() => register(h));
  const tokens = (await (await timed(() => redeem(h, clientId, code, verifier))).json()) as { refresh_token: string };
  await timed(() => refresh(h, clientId, tokens.refresh_token));

  expect(h.calls).toEqual([]);
  expect(globalFetch).not.toHaveBeenCalled();
  expect(connect).not.toHaveBeenCalled();
});

test('A2: the authorization server metadata names its endpoints and accepts S256 only', async () => {
  const h = await harness();
  const response = await get(h, '/.well-known/oauth-authorization-server');
  expect(response.status).toBe(200);
  expect(await response.json()).toMatchObject({
    issuer: ORIGIN,
    authorization_endpoint: `${ORIGIN}/oauth/authorize`,
    token_endpoint: `${ORIGIN}/oauth/token`,
    registration_endpoint: `${ORIGIN}/oauth/register`,
    code_challenge_methods_supported: ['S256'],
    token_endpoint_auth_methods_supported: ['none'],
    client_id_metadata_document_supported: true,
  });
});
