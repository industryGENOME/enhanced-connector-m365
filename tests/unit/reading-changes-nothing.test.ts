import { expect, test } from 'vitest';
import { GRAPH, mcp } from '../helpers.js';
import { callNewer, FORM, newer, SENDING } from '../sample-box.js';
import { connectedMail } from '../sample-mail.js';
import { connectedReading, sampleMessage } from '../sample-reading.js';
import { auditRows, callTool } from '../sample-tools.js';

const READING = ['cec_search_mail', 'cec_read_mail'];

test('T-H8: searching and reading work on a read-only account, only look, and ask for mail alone', async () => {
  const { h, search, read, asked } = await connectedReading([sampleMessage(1), sampleMessage(2)]);
  for (const alias of ['personal', 'work']) {
    h.calls.length = 0;
    expect((await search({ alias, words: 'offer' })).isError).toBe(false);
    expect((await search({ alias, folder: 'drafts' })).isError).toBe(false);
    expect((await read({ alias })).isError).toBe(false);
    expect((await read({ alias, conversation: true })).isError).toBe(false);
    // Nothing but looking, which leaves the read mark as it was.
    expect(asked().map(({ method }) => method)).toEqual(Array(5).fill('GET'));
    const scopes = h.calls.filter(({ url }) => url.includes('login.')).map(({ body }) => new URLSearchParams(body).get('scope'));
    expect(scopes).toEqual(Array(4).fill('https://graph.microsoft.com/Mail.ReadWrite offline_access'));
    for (const { url, headers } of h.calls.filter(({ url }) => url.startsWith(GRAPH))) {
      expect(headers.get('authorization'), url).toBe(`Bearer sample-microsoft-mail-pass-${alias}`);
    }
  }
  expect(auditRows(h).map(({ outcome, approval }) => [outcome, approval])).toEqual(Array(8).fill(['done', 'none']));
});

test('T-H8: with reading on, every sending tool is still refused on a read-only account, with no box and no draft', async () => {
  for (const { tool, args, connect } of SENDING) {
    const { h, token, setReadOnly } = await connect({ approvalBoxEnabled: true, mailReadEnabled: true });
    await setReadOnly('work', 'on');
    h.calls.length = 0;
    for (const capabilities of [FORM, {}]) {
      const refused = await callNewer(h, token, tool, args, { capabilities });
      expect(refused).toMatchObject({ isError: true, request: undefined });
      expect(refused.text).toContain('"work" is read-only.');
      expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'refused-read-only', itemIds: [] });
    }
    expect(h.calls).toEqual([]);
  }
});

test('T-H11: with reading off neither tool for it is listed, and a call to one is refused as unknown', async () => {
  const { h, token } = await connectedMail();
  for (const ask of [mcp, newer]) {
    const { result } = (await (await ask(h, 'tools/list', {}, token)).json()) as { result: { tools: { name: string }[] } };
    expect(result.tools.map(({ name }) => name)).toEqual(['cec_list_accounts', 'cec_send_mail', 'cec_list_work_area']);
    for (const name of READING) {
      const answer = await ask(h, 'tools/call', { name, arguments: { alias: 'work', message_id: 'x' } }, token);
      expect(await answer.json()).toMatchObject({ error: { message: expect.stringContaining('Unknown tool') } });
    }
  }
  expect(h.calls).toEqual([]);
});

test('H2: both tools are listed as only looking, take no code, and need the alias', async () => {
  const { h, token } = await connectedReading([]);
  const { result } = (await (await mcp(h, 'tools/list', {}, token)).json()) as {
    result: { tools: { name: string; annotations: object; inputSchema: { properties: object; required: string[] } }[] };
  };
  const listed = READING.map((wanted) => result.tools.find(({ name }) => name === wanted));
  expect(listed.map((tool) => Object.keys(tool?.inputSchema.properties ?? {}).sort())).toEqual([
    ['alias', 'count', 'folder', 'received_after', 'received_before', 'sender', 'words'],
    ['alias', 'conversation', 'message_id', 'part'],
  ]);
  expect(listed.map((tool) => tool?.inputSchema.required)).toEqual([['alias'], ['alias', 'message_id']]);
  for (const tool of listed) expect(tool?.annotations).toEqual({ readOnlyHint: true });
  for (const name of READING) {
    expect((await callTool(h, token, name, { message_id: 'x' })).text).toContain('No account alias was given.');
  }
  expect(h.calls).toEqual([]);
});
