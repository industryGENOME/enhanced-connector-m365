import { expect, test } from 'vitest';
import { defineTools } from '../../src/tools.js';
import { connectedClient, get, harness, initializeParams, mcp } from '../helpers.js';

test('T-A7: the MCP initialize response and the OAuth metadata name the connector, and every tool listed starts with cec_', async () => {
  const h = await harness();
  const { tokens } = await connectedClient(h);

  const initialize = await mcp(h, 'initialize', initializeParams, tokens.access_token);
  expect(initialize.status).toBe(200);
  expect(await initialize.json()).toMatchObject({ result: { serverInfo: { name: 'Enhanced Connector for Microsoft 365' } } });

  const metadata = await get(h, '/.well-known/oauth-protected-resource/mcp');
  expect(await metadata.json()).toMatchObject({ resource_name: 'Enhanced Connector for Microsoft 365' });

  const listed = (await (await mcp(h, 'tools/list', {}, tokens.access_token)).json()) as {
    result: { tools: { name: string }[] };
  };
  expect(listed.result.tools.length).toBeGreaterThan(0);
  expect(listed.result.tools.filter((tool) => !tool.name.startsWith('cec_'))).toEqual([]);
});

// What makes the rule hold for the tools later phases add.
test('A7: a tool whose name does not start with cec_ cannot be added', () => {
  const tool = (name: string) => ({ name });
  expect(defineTools([tool('cec_sample')])).toHaveLength(1);
  expect(() => defineTools([tool('sample')])).toThrow(/cec_/);
});
