import { chmodSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { afterEach, expect, test, vi } from 'vitest';
import { connectClaude, listAccounts, openBrowser, writtenState } from '../browser.js';
import { harness, mcp, OBJECT_ID, PERSONAL_NAME, TENANT, WORK_NAME, type Harness } from '../helpers.js';
import { auditRows, callTool, codeIn, connectedMailbox, ids, SAMPLE_CONTENT, sampleMailbox } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

test('T-C7: every tool call writes one audit row with the listed fields and no subject, body, file name or content', async () => {
  const logs = (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) =>
    vi.spyOn(console, level).mockImplementation(() => undefined),
  );
  const { h, token, box, tool } = await connectedMailbox();
  const started = Date.now();
  const send = { alias: 'work', draft: 'sample-draft-1' };
  const row = (tool: string | null, alias: string | null, outcome: string, itemIds: string[] = [], used = false) => ({
    tool,
    alias,
    outcome,
    itemIds,
    confirmCodeUsed: used,
    approval: used ? 'code' : 'none',
  });
  let before: Record<string, unknown>[] = [];
  const made = (next: object) => {
    const now = auditRows(h);
    expect(now).toHaveLength(before.length + 1);
    const added = now.filter((each) => !before.some((other) => isDeepStrictEqual(each, other)));
    // The person's Microsoft account ID is in every row.
    expect(added).toEqual([{ time: expect.any(String), user: expect.any(String), microsoftAccount: `${TENANT}.${OBJECT_ID}`, ...next }]);
    before = now;
  };

  await listAccounts(h, token);
  made(row('cec_list_accounts', null, 'done'));
  await tool('cec_test_read', { alias: 'work' });
  made(row('cec_test_read', 'work', 'done', ['sample-item-1']));
  // What Claude sends in place of an alias or a tool name could be anything, so it is not copied into the row.
  await tool('cec_test_read', { alias: SAMPLE_CONTENT });
  made(row('cec_test_read', null, 'refused-alias'));
  await mcp(h, 'tools/call', { name: SAMPLE_CONTENT, arguments: {} }, token);
  made(row(null, null, 'refused-tool'));
  await tool('cec_test_send', { ...send, alias: 'personal' });
  made(row('cec_test_send', 'personal', 'refused-read-only'));
  const confirm_code = codeIn((await tool('cec_test_send', send)).text);
  made(row('cec_test_send', 'work', 'previewed', ['sample-draft-1']));
  await tool('cec_test_send', { ...send, confirm_code });
  made(row('cec_test_send', 'work', 'done', ['sample-sent-1'], true));
  await tool('cec_test_send', { ...send, confirm_code });
  made(row('cec_test_send', 'work', 'refused-code', ['sample-draft-1']));
  await tool('cec_test_move', { alias: 'work', ids: ids(2), folder: SAMPLE_CONTENT });
  made(row('cec_test_move', 'work', 'done', ids(2)));
  box.failure = new Error(SAMPLE_CONTENT);
  await tool('cec_test_read', { alias: 'work' });
  made(row('cec_test_read', 'work', 'failed'));

  const rows = auditRows(h);
  for (const { time, user } of rows) {
    expect(Date.parse(time as string)).toBeGreaterThanOrEqual(started - 1);
    expect(user).toMatch(/^[\w-]{36}$/);
  }
  expect(new Set(rows.map(({ user }) => user)).size).toBe(1);

  const audit = JSON.stringify(rows);
  for (const secret of [SAMPLE_CONTENT, confirm_code, WORK_NAME, PERSONAL_NAME, 'sample-microsoft']) {
    expect(audit).not.toContain(secret);
    expect(JSON.stringify(logs.map((log) => log.mock.calls))).not.toContain(secret);
  }
  expect(writtenState(h)).not.toContain(SAMPLE_CONTENT);
});

test('C5: a call whose audit row cannot be written does nothing', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const { box, tools } = sampleMailbox();
  const h = await harness({ tools });
  const token = await connectClaude(h, openBrowser(h), 'work');
  const folder = join(h.stateDir, 'audit');
  chmodSync(folder, 0o500);
  try {
    const { text, isError } = await callTool(h, token, 'cec_test_read', { alias: 'work' });
    expect(isError).toBe(true);
    expect(text).toMatch(/Nothing was done\.$/);
    expect(text).not.toContain(h.stateDir);
    expect(box.microsoft).toEqual([]);
  } finally {
    chmodSync(folder, 0o700);
  }
});

test('C5: the row is on disk before the tool reaches Microsoft, so a crash or a full disk leaves a trace', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const { h, box, tool } = await connectedMailbox();
  const move = { alias: 'work', ids: ids(2), folder: 'CEC Test' };
  const seen: Record<string, unknown>[][] = [];
  box.meanwhile = () => seen.push(auditRows(h));
  await tool('cec_test_move', move);
  const unfinished = { tool: 'cec_test_move', alias: 'work', outcome: 'failed', confirmCodeUsed: false, approval: 'none' };
  expect(seen).toMatchObject([[{ ...unfinished, itemIds: [] }], [{ ...unfinished, itemIds: ids(2) }]]);
  expect(auditRows(h)).toMatchObject([{ outcome: 'done', itemIds: ids(2) }]);

  // The log stops taking writes while the change is being made.
  const day = join(h.stateDir, 'audit', readdirSync(join(h.stateDir, 'audit'))[0] ?? '');
  box.meanwhile = (what) => what.includes('move') && chmodSync(day, 0o500);
  try {
    expect((await tool('cec_test_move', move)).text).toMatch(/^From: sample work sign-in name \(work\)\nThe tool failed\..*check before trying again\.$/);
  } finally {
    chmodSync(day, 0o700);
  }
  expect(auditRows(h).filter((row) => row.outcome === 'failed')).toMatchObject([{ ...unfinished, itemIds: ids(2) }]);
});

/** Makes one tool call on a day, with a fresh sign-in because Claude's token would have expired. */
async function callOn(h: Harness, day: string) {
  vi.useFakeTimers({ toFake: ['Date'], now: new Date(`${day}T12:00:00Z`) });
  await listAccounts(h, await connectClaude(h, openBrowser(h), 'work'));
  return auditRows(h).map(({ time }) => (time as string).slice(0, 10));
}

test('T-C9: audit rows older than the configured retention (5 years by default) are removed and newer ones kept', async () => {
  const h = await harness();
  await callOn(h, '2026-12-21');
  expect(await callOn(h, '2028-06-01')).toEqual(['2026-12-21', '2028-06-01']);
  // Never early: five years to the day is still kept.
  expect(await callOn(h, '2031-12-21')).toEqual(['2026-12-21', '2028-06-01', '2031-12-21']);
  expect(await callOn(h, '2031-12-22')).toEqual(['2028-06-01', '2031-12-21', '2031-12-22']);

  const shorter = await harness({ auditRetentionYears: 1 });
  await callOn(shorter, '2026-12-21');
  expect(await callOn(shorter, '2027-12-21')).toEqual(['2026-12-21', '2027-12-21']);
  expect(await callOn(shorter, '2027-12-22')).toEqual(['2027-12-21', '2027-12-22']);
});

test('C5: a retention that is not a whole number of years stops the app from starting', async () => {
  for (const auditRetentionYears of [0, -1, 0.5, Number.NaN]) {
    await expect(harness({ auditRetentionYears })).rejects.toThrow(/retention/i);
  }
});

test('T-C7: rows of the same millisecond keep the order in which the calls began', async () => {
  const { h, tool } = await connectedMailbox();
  const before = auditRows(h).length;
  vi.useFakeTimers({ toFake: ['Date'], now: Date.now() });
  const names = Array.from({ length: 12 }, (_, index) => (index % 2 ? 'cec_list_accounts' : 'cec_no_such_tool'));
  for (const name of names) await tool(name, {});
  expect(auditRows(h).slice(before).map((row) => row.tool)).toEqual(names.map((name) => (name === 'cec_list_accounts' ? name : null)));
});
