import { chmodSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { afterEach, expect, test, vi } from 'vitest';
import { writtenState } from '../browser.js';
import { DRAFT_ID, mcp, PERSONAL_NAME, WORK_NAME, type Harness, OBJECT_ID, TENANT } from '../helpers.js';
import { BODY, connectedMail, EMAIL, SUBJECT, TO } from '../sample-mail.js';
import { auditRows, codeIn } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

interface ListedTool {
  name: string;
  annotations: Record<string, unknown>;
  inputSchema: { properties: Record<string, unknown>; required: string[]; additionalProperties: boolean };
}

const listed = async (h: Harness, token: string) =>
  ((await (await mcp(h, 'tools/list', {}, token)).json()) as { result: { tools: ListedTool[] } }).result.tools;

/** Gives the rows added since it was last asked. Rows made in one millisecond have no order on disk. */
function newRows(h: Harness) {
  let before = auditRows(h);
  return () => {
    const now = auditRows(h);
    const added = now.filter((row) => !before.some((other) => isDeepStrictEqual(row, other)));
    before = now;
    return added;
  };
}

test('T-F9: with sending off the tool is not listed and a call is refused as unknown, read-only on or off', async () => {
  // Undefined stands for the missing setting: T-F11 shows that it and `false` both mean off.
  for (const sendEnabled of [undefined, false]) {
    const { h, token } = await connectedMail({ sendEnabled });
    expect((await listed(h, token)).map(({ name }) => name)).toEqual(['cec_list_accounts']);
    const added = newRows(h);
    for (const alias of ['work', 'personal']) {
      for (const extra of [{}, { confirm_code: 'AAAA-AA' }]) {
        const response = await mcp(h, 'tools/call', { name: 'cec_send_mail', arguments: { ...EMAIL, alias, ...extra } }, token);
        expect(await response.json()).toMatchObject({ error: { message: expect.stringContaining('Unknown tool') } });
        expect(added()).toMatchObject([{ tool: null, alias: null, outcome: 'refused-tool' }]);
      }
    }
    expect(h.calls).toEqual([]);
    expect(h.vaultCalls).toEqual([]);
  }
});

test('T-F10: with sending on the tool is listed as a change, with the alias required and a code field', async () => {
  const { h, token } = await connectedMail();
  const tool = (await listed(h, token)).find(({ name }) => name === 'cec_send_mail');
  expect(tool?.annotations).toMatchObject({ readOnlyHint: false, destructiveHint: true });
  expect(tool?.inputSchema.required.toSorted()).toEqual(['alias', 'body', 'subject', 'to']);
  expect(Object.keys(tool?.inputSchema.properties ?? {}).sort()).toEqual(['alias', 'attachments', 'bcc', 'body', 'cc', 'confirm_code', 'formatted', 'subject', 'to']);
  expect(tool?.inputSchema.additionalProperties).toBe(false);
});

test('T-F23: the full tool list, with sending on and off, holds no delete tool', async () => {
  for (const [sendEnabled, names] of [
    [false, ['cec_list_accounts']],
    [true, ['cec_list_accounts', 'cec_send_mail', 'cec_list_work_area']],
  ] as const) {
    const { h, token } = await connectedMail({ sendEnabled });
    const tools = await listed(h, token);
    expect(tools.map(({ name }) => name)).toEqual(names);
    for (const { name } of tools) expect(name).not.toMatch(/delete|remove|trash|purge/i);
  }
});

test('T-F19: the audit row holds the message ID and no recipient, subject or body; nor do the app log and state folder', async () => {
  const logs = (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) =>
    vi.spyOn(console, level).mockImplementation(() => undefined),
  );
  let refuse = false;
  const { h, send, confirm } = await connectedMail({
    graph: ({ url }) => (refuse && url.endsWith('/send') ? new Response(null, { status: 500 }) : undefined),
  });
  const row = { time: expect.any(String), user: expect.any(String), microsoftAccount: `${TENANT}.${OBJECT_ID}`, tool: 'cec_send_mail', alias: 'work' };
  const added = newRows(h);

  const previewed = { ...row, outcome: 'previewed', itemIds: [], confirmCodeUsed: false, approval: 'none' };
  const confirm_code = codeIn((await send()).text);
  expect(added()).toEqual([previewed]);
  // Read now, while the code is still pending.
  const pending = writtenState(h);
  await send({ confirm_code });
  expect(added()).toEqual([{ ...row, outcome: 'done', itemIds: [DRAFT_ID], confirmCodeUsed: true, approval: 'code' }]);
  await send({ subject: `${SUBJECT}\n` });
  expect(added()).toEqual([{ ...row, outcome: 'refused-input', itemIds: [], confirmCodeUsed: false, approval: 'none' }]);
  refuse = true;
  await confirm();
  const last = added();
  expect(last).toHaveLength(2);
  expect(last).toContainEqual(previewed);
  expect(last).toContainEqual({ ...row, outcome: 'failed', itemIds: [DRAFT_ID], confirmCodeUsed: true, approval: 'code' });

  const kept = pending + writtenState(h) + JSON.stringify(logs.map((log) => log.mock.calls));
  for (const secret of [...TO, 'sample.test', SUBJECT, ...BODY.split('\n')]) expect(kept).not.toContain(secret);
  const audit = JSON.stringify(auditRows(h));
  for (const secret of [WORK_NAME, PERSONAL_NAME, confirm_code, 'sample-microsoft']) expect(audit).not.toContain(secret);
});

test('F2: the draft’s ID is on disk before the send step, and if it cannot be saved nothing is sent', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const atSend: Record<string, unknown>[][] = [];
  let atDraft: () => void = () => undefined;
  const { h, confirm, graphCalls } = await connectedMail({
    graph: ({ url }) => {
      if (url.endsWith('/send')) atSend.push(auditRows(h).filter(({ outcome }) => outcome === 'failed'));
      else atDraft();
      return undefined;
    },
  });
  await confirm();
  expect(atSend).toMatchObject([[{ itemIds: [DRAFT_ID], confirmCodeUsed: true, approval: 'code' }]]);

  // The audit log stops taking writes while the draft is being made.
  const day = join(h.stateDir, 'audit', readdirSync(join(h.stateDir, 'audit'))[0] ?? '');
  atDraft = () => chmodSync(day, 0o500);
  h.calls.length = 0;
  try {
    expect((await confirm()).isError).toBe(true);
  } finally {
    chmodSync(day, 0o700);
  }
  expect(graphCalls()).toHaveLength(1);
});
