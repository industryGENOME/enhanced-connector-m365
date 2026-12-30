import { expect, test } from 'vitest';
import { connectClaude, linkAccount, listAccounts, openBrowser } from '../browser.js';
import { harness, mcp, ORIGIN, PERSONAL_NAME, WORK_NAME } from '../helpers.js';

test('T-B3: cec_list_accounts returns each linked alias with address, type and read-only state and nothing else', async () => {
  const h = await harness();
  const browser = openBrowser(h);
  const token = await connectClaude(h, browser, 'work');
  // The last line is the board's (screen 1): where the person manages the accounts.
  expect(await listAccounts(h, token)).toBe(
    `work · ${WORK_NAME} · work account · read-only on\nManage accounts: ${ORIGIN}/accounts`,
  );

  await linkAccount(h, browser, 'personal');
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'off' });
  const response = await mcp(h, 'tools/call', { name: 'cec_list_accounts', arguments: {} }, token);
  expect(((await response.json()) as { result: unknown }).result).toEqual({
    content: [
      {
        type: 'text',
        text:
          `work · ${WORK_NAME} · work account · read-only off\n` +
          `personal · ${PERSONAL_NAME} · personal account · read-only on\n` +
          `Manage accounts: ${ORIGIN}/accounts`,
      },
    ],
  });
});

test('T-H25: each person is given the addresses of their own accounts alone, each on one line', async () => {
  const h = await harness({ workName: 'owner@own.test' });
  const first = await connectClaude(h, openBrowser(h), 'work');
  h.idToken.oid = '99999999-9999-4999-8999-999999999999';
  h.idToken.preferred_username = 'other\r\n\u2028owner\u202E@own.test';
  const second = await connectClaude(h, openBrowser(h), 'work');

  const lines = async (token: string) => (await listAccounts(h, token)).split('\n');
  const manage = `Manage accounts: ${ORIGIN}/accounts`;
  expect(await lines(first)).toEqual(['work · owner@own.test · work account · read-only on', manage]);
  expect(await lines(second)).toEqual(['work · other owner[U+202E]@own.test · work account · read-only on', manage]);
});

test('T-B5: every tool name starts with cec_', async () => {
  const h = await harness();
  const token = await connectClaude(h, openBrowser(h), 'work');
  const { result } = (await (await mcp(h, 'tools/list', {}, token)).json()) as {
    result: { tools: { name: string }[] };
  };
  expect(result.tools.map((tool) => tool.name)).toEqual(['cec_list_accounts']);
  for (const { name } of result.tools) expect(name).toMatch(/^cec_/);
});
