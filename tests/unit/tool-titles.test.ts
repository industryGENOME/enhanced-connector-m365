import { expect, test } from 'vitest';
import { config, type Harness, type HarnessOptions } from '../helpers.js';
import { newer } from '../sample-box.js';
import { CARD } from '../sample-card.js';
import { connectedMail } from '../sample-mail.js';

const SCOPE = 'For the Sample Firm accounts only. Never for the mail of any other firm';
const ALL_ON = {
  config: { ...config, connectorScope: SCOPE },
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

const READS = { readOnlyHint: true };
const WRITES = { readOnlyHint: false, destructiveHint: true };
/** The titles of AD-107, and the labels as they were at d2eb438. */
const EXPECTED: Record<string, readonly [title: string, annotations: object]> = {
  cec_list_accounts: ['Accounts: list', { ...READS, openWorldHint: false }],
  cec_search_mail: ['Email: search', READS],
  cec_read_mail: ['Email: read', READS],
  cec_draft_mail: ['Email: save a draft', WRITES],
  cec_hand_over_picture: ['Email: hand over a picture', { readOnlyHint: false, destructiveHint: false, openWorldHint: false }],
  cec_send_mail: ['Email: send', WRITES],
  cec_reply_mail: ['Email: reply', WRITES],
  cec_forward_mail: ['Email: forward', WRITES],
  cec_list_events: ['Calendar: list events', READS],
  cec_read_event: ['Calendar: read an event', READS],
  cec_find_people: ['Calendar: find people', READS],
  cec_find_times: ['Calendar: find free times', READS],
  cec_save_entry: ['Calendar: save an own entry', WRITES],
  cec_create_event: ['Calendar: create an event', WRITES],
  cec_send_chat_message: ['Teams: send a chat message', WRITES],
  cec_post_channel_message: ['Teams: post in a channel', WRITES],
  cec_list_work_area: ['Files: list the work area', READS],
  cec_find_files: ['Files: find', { ...READS, openWorldHint: false }],
  cec_file_job: ['Files: check progress', { ...READS, openWorldHint: false }],
  cec_copy_files: ['Files: copy', { readOnlyHint: false, destructiveHint: false, openWorldHint: false }],
  cec_move_files: ['Files: move', { ...WRITES, openWorldHint: false }],
  cec_save_file: ['Files: save from Claude', { readOnlyHint: false, destructiveHint: false, openWorldHint: false }],
  cec_save_attachments: ['Files: save attachments', { readOnlyHint: false, destructiveHint: false, openWorldHint: false }],
  cec_open_file: ["Files: open in Claude's workspace", { readOnlyHint: false, destructiveHint: false, openWorldHint: true }],
  cec_file_access: ['Files: see who can open', { ...READS, openWorldHint: false }],
  cec_list_mail_folders: ['Email: list folders', READS],
  cec_file_mail: ['Email: file in a folder', WRITES],
  cec_list_chats: ['Teams: list chats', READS],
  cec_read_chat: ['Teams: read a chat', READS],
  cec_list_channels: ['Teams: list teams and channels', READS],
  cec_read_channel: ['Teams: read a channel', READS],
  cec_search_teams: ['Teams: search messages', READS],
  cec_find_contacts: ['Contacts: find', READS],
  cec_save_contact: ['Contacts: save', WRITES],
  cec_list_tasks: ['Tasks: list', READS],
  cec_read_task: ['Tasks: read a task', READS],
  cec_list_plans: ['Tasks: list plans', READS],
  cec_save_tasks: ['Tasks: save own tasks', WRITES],
  cec_approval_status: ['Approval: outcome or withdraw', { readOnlyHint: false, destructiveHint: false, openWorldHint: false }],
  cec_share_files: ['Files: copy, move or replace with approval', { ...WRITES, openWorldHint: false }],
  cec_end_link: ['Files: end a sharing link', { ...WRITES, openWorldHint: false }],
  cec_change_event: ['Calendar: change a meeting', WRITES],
  cec_cancel_event: ['Calendar: cancel a meeting', WRITES],
  cec_answer_invite: ['Calendar: answer an invitation', WRITES],
  cec_file_many_mails: ['Email: file many in a folder', WRITES],
  cec_out_of_office: ['Email: out-of-office reply', WRITES],
  cec_change_contact: ['Contacts: change', WRITES],
  cec_save_shared_tasks: ['Tasks: save shared tasks', WRITES],
};
/** Those that are there only with the card switched on: in the chat, or on the approval page. */
const WITH_CARD = [
  'cec_draft_mail',
  'cec_hand_over_picture',
  'cec_approval_status',
  'cec_share_files',
  'cec_end_link',
  'cec_change_event',
  'cec_cancel_event',
  'cec_answer_invite',
  'cec_file_many_mails',
  'cec_out_of_office',
  'cec_change_contact',
  'cec_save_shared_tasks',
];
const EXPECTED_ON_CARD: typeof EXPECTED = {
  ...EXPECTED,
  cec_card_show: ['Show the approval card', { ...READS, openWorldHint: false }],
  cec_card_press: ['A button on the approval card', WRITES],
};

interface Listed {
  name: string;
  title?: string;
  description: string;
  annotations: { readOnlyHint?: boolean };
}
async function listedFor(h: Harness, token: string, capabilities: object = {}) {
  const answer = await newer(h, 'tools/list', {}, token, capabilities);
  return ((await answer.json()) as { result: { tools: Listed[] } }).result.tools;
}

/** The lists of a client that can show the card, of one that cannot, and of a copy without the box. */
async function lists() {
  const { h, token } = await connectedMail(ALL_ON);
  const off = await connectedMail({ ...ALL_ON, approvalBoxEnabled: false, approvalCardEnabled: false, sharingLinksEnabled: false });
  return { card: await listedFor(h, token, CARD), box: await listedFor(h, token), code: await listedFor(off.h, off.token) };
}

test('T-K11: every tool has its title, with the group spelled out, and the same labels as before', async () => {
  const { card, box, code } = await lists();
  const seen = (tools: Listed[]) => Object.fromEntries(tools.map(({ name, title, annotations }) => [name, [title, annotations]]));
  expect(seen(card)).toEqual(EXPECTED_ON_CARD);
  expect(seen(box)).toEqual(EXPECTED);
  expect(seen(code)).toEqual(Object.fromEntries(Object.entries(EXPECTED).filter(([name]) => !WITH_CARD.includes(name))));
  for (const { name, annotations } of card) {
    const isReading = /^cec_(?:list|search|read|find)_|^cec_(?:card_show|file_job|file_access)$/.test(name);
    expect(annotations.readOnlyHint, name).toBe(isReading);
  }
});

test('T-K13: each description starts with a short sentence of its own, with the full scope right after', async () => {
  for (const tools of Object.values(await lists())) {
    const firsts = tools.map(({ name, description }) => {
      const [first = '', scope, ...rest] = description.split('\n');
      expect(first, name).toMatch(/^[A-Z][^.\n]{10,110}\.$/);
      expect(scope, name).toBe(SCOPE);
      expect(rest.join('\n').trim().length, name).toBeGreaterThan(10);
      return first;
    });
    expect(new Set(firsts).size).toBe(tools.length);
  }
});

test('K6-4: copying and moving say that files of a personal account can only be copied to a work account, as cec_share_files does', async () => {
  const { card } = await lists();
  const of = (name: string) => card.find((tool) => tool.name === name)?.description;
  for (const name of ['cec_copy_files', 'cec_move_files']) expect(of(name), name).toContain('can only be copied to a work account');
  expect(of('cec_share_files')).toContain('With "from_alias" it copies files of the personal account');
});

test('T-U4: the descriptions say what a reply and a forward get', async () => {
  const { card, box, code } = await lists();
  const of = (tools: Listed[], name: string) => tools.find((tool) => tool.name === name)?.description ?? '';
  for (const name of ['cec_reply_mail', 'cec_forward_mail']) {
    expect(of(card, name)).toContain('It starts without a signature');
    expect(of(card, name)).not.toContain('signature is added if it has one');
    // Without a card nobody could choose one, so the rule is as before.
    for (const tools of [box, code]) expect(of(tools, name)).toContain("The account's signature is added if it has one.");
  }
  expect(of(card, 'cec_draft_mail')).toMatch(/new email gets the account's signature.*a reply, a reply to all and a forward start without one/);
});
