import { afterEach, expect, test, vi } from 'vitest';
import { writtenState } from '../browser.js';
import { mcp, PERSONAL_NAME, WORK_NAME, OBJECT_ID, TENANT } from '../helpers.js';
import { CHAT_ID, connectedTeams, FIRST, MESSAGE_ID, SECOND, TEXT } from '../sample-chat.js';
import { aSecondLater } from '../sample-teams.js';
import { auditRows, codeIn } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

test('G2: with Teams on the tool is listed as a change, with every argument required and a code field', async () => {
  const { h, token } = await connectedTeams();
  const { result } = (await (await mcp(h, 'tools/list', {}, token)).json()) as {
    result: { tools: { name: string; annotations: object; inputSchema: { properties: object; required: string[] } }[] };
  };
  const tool = result.tools.find(({ name }) => name === 'cec_send_chat_message');
  expect(tool?.annotations).toMatchObject({ readOnlyHint: false, destructiveHint: true });
  expect(tool?.inputSchema.required.toSorted()).toEqual(['alias', 'text', 'to']);
  expect(Object.keys(tool?.inputSchema.properties ?? {}).sort()).toEqual(['alias', 'confirm_code', 'text', 'to']);
  expect(tool?.inputSchema).toMatchObject({ additionalProperties: false, properties: { to: { minItems: 1, maxItems: 9 } } });
});

test('T-G15: the audit rows, app log and state folder hold no person, text or chat ID; a sent message’s row holds its ID alone', async () => {
  const logs = (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) =>
    vi.spyOn(console, level).mockImplementation(() => undefined),
  );
  let failing = '';
  const { h, send, confirm } = await connectedTeams({
    graph: ({ url }) => (failing && url.includes(failing) ? new Response(null, { status: 500 }) : undefined),
  });
  const confirm_code = codeIn((await send()).text);
  // Read now, while the code is still pending.
  const pending = writtenState(h);
  await send({ confirm_code });
  await send({ to: ['nobody@sample.test'] });
  aSecondLater();
  failing = '/messages';
  await confirm();
  failing = '/users';
  await send();

  const row = { time: expect.any(String), user: expect.any(String), microsoftAccount: `${TENANT}.${OBJECT_ID}`, tool: 'cec_send_chat_message', alias: 'work', itemIds: [] };
  const previewed = { ...row, outcome: 'previewed', confirmCodeUsed: false, approval: 'none' };
  const inOrder = auditRows(h).toSorted((a, b) =>
    `${String(a.outcome)} ${String(a.confirmCodeUsed)}`.localeCompare(`${String(b.outcome)} ${String(b.confirmCodeUsed)}`),
  );
  expect(inOrder).toEqual([
    { ...row, outcome: 'done', itemIds: [MESSAGE_ID], confirmCodeUsed: true, approval: 'code' },
    { ...row, outcome: 'failed', confirmCodeUsed: false, approval: 'none' },
    { ...row, outcome: 'failed', confirmCodeUsed: true, approval: 'code' },
    previewed,
    previewed,
    { ...row, outcome: 'refused-input', confirmCodeUsed: false, approval: 'none' },
  ]);

  const kept = pending + writtenState(h) + JSON.stringify(logs.map((log) => log.mock.calls));
  const people = [FIRST, SECOND].flatMap(({ id, displayName }) => [id, displayName ?? '']);
  for (const secret of [...people, 'sample.test', ...TEXT.split('\n'), CHAT_ID, 'sample-microsoft']) {
    expect(kept).not.toContain(secret);
  }
  const audit = JSON.stringify(auditRows(h));
  for (const secret of [WORK_NAME, PERSONAL_NAME, confirm_code]) expect(audit).not.toContain(secret);
});
