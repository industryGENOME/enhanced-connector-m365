import { afterEach, expect, test, vi } from 'vitest';
import { writtenState } from '../browser.js';
import { EVENT_ID, mcp, PERSONAL_NAME, WORK_NAME, type Harness, OBJECT_ID, TENANT } from '../helpers.js';
import { POST } from '../sample-channel.js';
import { MESSAGE } from '../sample-chat.js';
import { connectedCalendar, EVENT } from '../sample-event.js';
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

test('T-G1: each switch lists its own tools only, and a tool that is off is refused as unknown, read-only on or off', async () => {
  const either = [false, true];
  for (const sendEnabled of either) {
    for (const invitesEnabled of either) {
      for (const teamsEnabled of either) {
        const switches = { sendEnabled, invitesEnabled, teamsEnabled };
        const { h, token } = await connectedMail(switches);
        const names = (await listed(h, token)).map(({ name }) => name);
        expect(names.toSorted(), JSON.stringify(switches)).toEqual([
          ...(invitesEnabled ? ['cec_create_event'] : []),
          'cec_list_accounts',
          ...(sendEnabled ? ['cec_list_work_area'] : []),
          ...(teamsEnabled ? ['cec_post_channel_message', 'cec_send_chat_message'] : []),
          ...(sendEnabled ? ['cec_send_mail'] : []),
        ]);

        const off = [
          ...(invitesEnabled ? [] : [['cec_create_event', EVENT] as const]),
          ...(sendEnabled ? [] : [['cec_send_mail', EMAIL] as const]),
          ...(teamsEnabled ? [] : [['cec_send_chat_message', MESSAGE] as const, ['cec_post_channel_message', POST] as const]),
        ];
        for (const [name, args] of off) {
          for (const alias of ['work', 'personal']) {
            const response = await mcp(h, 'tools/call', { name, arguments: { ...args, alias } }, token);
            expect(await response.json()).toMatchObject({ error: { message: expect.stringContaining('Unknown tool') } });
          }
        }
        expect(auditRows(h)).toHaveLength(off.length * 2);
        for (const row of auditRows(h)) expect(row).toMatchObject({ tool: null, alias: null, outcome: 'refused-tool' });
        expect(h.calls).toEqual([]);
        expect(h.vaultCalls).toEqual([]);
      }
    }
  }
});

test('G1: with invites on the tool is listed as a change, with every argument required and a code field', async () => {
  const { h, token } = await connectedCalendar();
  const tool = (await listed(h, token)).find(({ name }) => name === 'cec_create_event');
  const needed = ['alias', 'attendees', 'body', 'end', 'start', 'subject', 'time_zone'];
  expect(tool?.annotations).toMatchObject({ readOnlyHint: false, destructiveHint: true });
  expect(tool?.inputSchema.required.toSorted()).toEqual(needed);
  expect(Object.keys(tool?.inputSchema.properties ?? {}).sort()).toEqual([...needed, 'confirm_code'].sort());
  expect(tool?.inputSchema.additionalProperties).toBe(false);
});

test('T-G9: the audit rows, app log and state folder hold no part of the event and no token; a made event’s row holds its ID', async () => {
  const logs = (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) =>
    vi.spyOn(console, level).mockImplementation(() => undefined),
  );
  let refuse = false;
  const { h, create, confirm } = await connectedCalendar({
    graph: () => (refuse ? new Response(null, { status: 500 }) : undefined),
  });
  const confirm_code = codeIn((await create()).text);
  // Read now, while the code is still pending.
  const pending = writtenState(h);
  await create({ confirm_code });
  await create({ subject: `${SUBJECT}\n` });
  refuse = true;
  await confirm();

  const row = { time: expect.any(String), user: expect.any(String), microsoftAccount: `${TENANT}.${OBJECT_ID}`, tool: 'cec_create_event', alias: 'work' };
  const previewed = { ...row, outcome: 'previewed', itemIds: [], confirmCodeUsed: false, approval: 'none' };
  const byOutcome = auditRows(h).toSorted((a, b) => String(a.outcome).localeCompare(String(b.outcome)));
  expect(byOutcome).toEqual([
    { ...row, outcome: 'done', itemIds: [EVENT_ID], confirmCodeUsed: true, approval: 'code' },
    { ...row, outcome: 'failed', itemIds: [], confirmCodeUsed: true, approval: 'code' },
    previewed,
    previewed,
    { ...row, outcome: 'refused-input', itemIds: [], confirmCodeUsed: false, approval: 'none' },
  ]);

  const kept = pending + writtenState(h) + JSON.stringify(logs.map((log) => log.mock.calls));
  // The date stands for the times too: an hour alone could match the time of a row.
  const parts = [...TO, 'sample.test', SUBJECT, ...BODY.split('\n'), '2037-03-11', EVENT.time_zone];
  for (const secret of [...parts, 'sample-microsoft']) expect(kept).not.toContain(secret);
  const audit = JSON.stringify(auditRows(h));
  for (const secret of [WORK_NAME, PERSONAL_NAME, confirm_code]) expect(audit).not.toContain(secret);
});
