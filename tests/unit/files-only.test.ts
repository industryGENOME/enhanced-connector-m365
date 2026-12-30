import { expect, test } from 'vitest';
import { PERMISSION_ROWS } from '../../src/microsoft/permissions.js';
import type { AccountTool } from '../../src/tools.js';
import { connectClaude, linkAccount, listAccounts, openBrowser } from '../browser.js';
import { filesOnlyConfig, harness, locationOf, ORIGIN, PERSONAL_NAME, WORK_NAME, type HarnessOptions } from '../helpers.js';
import { newer } from '../sample-box.js';
import { callCard, CARD, CARD_AND_BOX, textOf } from '../sample-card.js';
import { connectedFiles } from '../sample-files.js';
import { signaturesOf } from '../sample-formatted.js';
import { connectedMail } from '../sample-mail.js';
import { pressOnPage, SIGNATURE_PATH } from '../sample-signature.js';
import { auditRows, callTool, ids, sampleMailbox } from '../sample-tools.js';

const REFUSED =
  '"personal" is linked for OneDrive files only, so this tool cannot use it. Nothing was done. Do not use another account by yourself: tell the person, and wait for them to say which.';
/** Every tool of the app that uses an account, with all of its switches on. */
const OTHERS = [
  'cec_send_mail',
  'cec_create_event',
  'cec_list_events',
  'cec_read_event',
  'cec_find_people',
  'cec_find_times',
  'cec_save_entry',
  'cec_change_event',
  'cec_cancel_event',
  'cec_answer_invite',
  'cec_list_mail_folders',
  'cec_file_mail',
  'cec_file_many_mails',
  'cec_out_of_office',
  'cec_send_chat_message',
  'cec_post_channel_message',
  'cec_list_chats',
  'cec_read_chat',
  'cec_list_channels',
  'cec_read_channel',
  'cec_search_teams',
  'cec_find_contacts',
  'cec_save_contact',
  'cec_change_contact',
  'cec_list_tasks',
  'cec_read_task',
  'cec_list_plans',
  'cec_save_tasks',
  'cec_save_shared_tasks',
  'cec_search_mail',
  'cec_read_mail',
  'cec_reply_mail',
  'cec_forward_mail',
  'cec_hand_over_picture',
  'cec_draft_mail',
  // Only mail, invites and Teams messages wait on the page.
  // It reads mail, so it has no mark of a file tool.
  'cec_save_attachments',
];
const ALL_ON = {
  sendEnabled: true,
  invitesEnabled: true,
  teamsEnabled: true,
  mailReadEnabled: true,
  approvalBoxEnabled: true,
  approvalCardEnabled: true,
  sharingLinksEnabled: true,
  filesEnabled: true,
  calendarEnabled: true,
  cancelEnabled: true,
  mailboxEnabled: true,
  teamsReadEnabled: true,
  contactsEnabled: true,
  tasksEnabled: true,
} satisfies HarnessOptions;

test('T-U1: every tool but the file tools is refused on the personal account, before Microsoft or the vault is asked, and the audit row says so', async () => {
  const { h, token, setReadOnly } = await connectedMail({ config: filesOnlyConfig(), ...ALL_ON });
  const answer = await newer(h, 'tools/list', {}, token, CARD);
  const { tools } = ((await answer.json()) as { result: { tools: { name: string }[] } }).result;
  const own = ['cec_list_accounts', 'cec_list_work_area', 'cec_find_files', 'cec_file_job', 'cec_copy_files', 'cec_move_files', 'cec_save_file', 'cec_share_files', 'cec_open_file', 'cec_file_access', 'cec_end_link', 'cec_approval_status', 'cec_card_show', 'cec_card_press'];
  // A new tool must be in one of the two lists. That for the outcome is there since the file tools have the page.
  expect(tools.map(({ name }) => name).sort()).toEqual([...own, ...OTHERS].sort());

  for (const readOnly of ['on', 'off'] as const) {
    await setReadOnly('personal', readOnly);
    for (const name of OTHERS) {
      h.calls.length = 0;
      h.vaultCalls.length = 0;
      // Whatever else it was given, and whatever the client can show.
      for (const args of [{}, { confirm_code: 'AAAA-AA', to: ['no address'] }]) {
        const before = auditRows(h).length;
        const old = await callTool(h, token, name, { alias: 'personal', ...args });
        expect(old, name).toEqual({ text: REFUSED, isError: true });
        const card = await callCard(h, token, name, { alias: 'personal', ...args }, CARD_AND_BOX);
        expect(textOf(card), name).toBe(REFUSED);
        expect(card._meta?.['cec/key'], name).toBeUndefined();
        const row = { tool: name, alias: 'personal', itemIds: [], outcome: 'refused-files-only', approval: 'none', confirmCodeUsed: false };
        expect(auditRows(h).slice(before), name).toMatchObject([row, row]);
      }
      expect(h.calls, name).toEqual([]);
      expect(h.vaultCalls, name).toEqual([]);
    }
  }
});

test('T-U1: a tool without the mark is refused too, one with it is not, and work keeps every tool', async () => {
  const { box, tools } = sampleMailbox();
  const marked: AccountTool = { ...(tools[0] as AccountTool), name: 'cec_test_files', isFileTool: true };
  const { h, token } = await connectedMail({ config: filesOnlyConfig(), tools: [...tools, marked] });
  const args = { ids: ids(1), folder: 'Sample', draft: 'd1' };
  for (const { name } of tools) {
    expect(await callTool(h, token, name, { alias: 'personal', ...args }), name).toEqual({ text: REFUSED, isError: true });
  }
  expect(box.microsoft).toEqual([]);
  expect((await callTool(h, token, marked.name, { alias: 'personal' })).isError).toBe(false);
  for (const { name } of tools) expect((await callTool(h, token, name, { alias: 'work', ...args })).isError, name).toBe(false);
  expect(box.microsoft).toEqual(['personal: read', 'work: read', 'work: look up', 'work: move 1', 'work: look up']);
});

test('T-U3: a sign-in of the personal account asks for GP-24 to GP-28 and GP-34 alone, and that of work for what it did before', async () => {
  const h = await harness({ config: filesOnlyConfig(), permissions: PERMISSION_ROWS });
  const browser = openBrowser(h);
  await connectClaude(h, browser, 'work');
  const asked = async (alias: string) => {
    await browser.get('/accounts/link');
    return (locationOf(await browser.post('/connect/sign-in', { alias })).searchParams.get('scope') ?? '').split(' ');
  };
  // Written out, and not taken from the list in the code. T-A6 has the 23 of a work account written out.
  expect(await asked('personal')).toEqual(['openid', 'profile', 'offline_access', 'email', 'User.Read', 'Files.ReadWrite']);
  const ofWork = await asked('work');
  expect(ofWork).toEqual(PERMISSION_ROWS.filter(({ account }) => account === 'work').map(({ scope }) => scope));
  expect(ofWork).toHaveLength(23);
});

test('T-U3: listing the work area of personal still works, with a pass for its files alone', async () => {
  const mail = await connectedFiles({ config: filesOnlyConfig() });
  const { text, isError } = await mail.list('personal');
  expect(isError).toBe(false);
  expect(text).toContain('2 files directly in "Claude Work Area" of "personal"');
  expect(mail.scopes()).toEqual(['Files.ReadWrite']);
  expect(auditRows(mail.h).at(-1)).toMatchObject({ tool: 'cec_list_work_area', alias: 'personal', outcome: 'done' });
});

test('U1-3: cec_list_accounts and the Linked accounts page say what the account is for', async () => {
  const h = await harness({ config: filesOnlyConfig(), ...ALL_ON });
  const browser = openBrowser(h);
  const token = await connectClaude(h, browser, 'work');
  await linkAccount(h, browser, 'personal');
  const manage = `Manage accounts: ${ORIGIN}/accounts`;
  expect((await listAccounts(h, token)).split('\n')).toEqual([
    `work · ${WORK_NAME} · work account · read-only on · signature page: ${ORIGIN}/accounts/signature?alias=work`,
    `personal · ${PERSONAL_NAME} · personal account · read-only on · OneDrive files only`,
    manage,
  ]);
  // Its signatures are not named: none of them can be used.
  await signaturesOf(h, 'personal').save('kept words', 'Office');
  expect(textOf(await callCard(h, token, 'cec_list_accounts', {})).split('\n')).toEqual([
    `work · ${WORK_NAME} · work account · read-only on · no signatures · signature page: ${ORIGIN}/accounts/signature?alias=work`,
    `personal · ${PERSONAL_NAME} · personal account · read-only on · OneDrive files only`,
    manage,
  ]);

  const page = await (await browser.get('/accounts')).text();
  expect(page).toContain('Personal account · OneDrive files only');
  expect(page).toContain('href="/accounts/signature?alias=work"');
  expect(page).not.toContain('href="/accounts/signature?alias=personal"');
});

test('U1-3: the signature page of such an account leads to the Linked accounts page, and a stored signature stays until it is unlinked', async () => {
  const { h, browser } = await connectedMail({ config: filesOnlyConfig() });
  const stored = signaturesOf(h, 'personal');
  await stored.save('kept words', 'Office');
  const before = stored.list();
  expect(before).toHaveLength(1);
  for (const answer of [
    await browser.get(`${SIGNATURE_PATH}?alias=personal`),
    await browser.get(`${SIGNATURE_PATH}?alias=personal&name=Office`),
    await pressOnPage(browser, 'save', { alias: 'personal', name: 'New', html: 'new words' }),
    await pressOnPage(browser, 'remove', { alias: 'personal', name: 'Office' }),
  ]) {
    expect([answer.status, answer.headers.get('location')]).toEqual([303, '/accounts']);
  }
  expect(stored.list()).toEqual(before);
  expect((await browser.get(`${SIGNATURE_PATH}?alias=work`)).status).toBe(200);

  await browser.post('/accounts/unlink', { alias: 'personal' });
  expect(stored.list()).toEqual([]);
});
