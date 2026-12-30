import { afterEach, expect, test, vi } from 'vitest';
import { writtenState } from '../browser.js';
import { config, GRAPH, mcp, PERSONAL_NAME, WORK_NAME, type Harness, OBJECT_ID, TENANT } from '../helpers.js';
import { channel, CHANNEL, connectedChannels, incoming, OTHER_TEAM, POST_ID, PRIVATE_CHANNEL, team, TEAM } from '../sample-channel.js';
import { TEXT } from '../sample-chat.js';
import { newer } from '../sample-box.js';
import { callCard, CARD, keyOf, textOf } from '../sample-card.js';
import { CARD_ON } from '../sample-page.js';
import { aSecondLater } from '../sample-teams.js';
import { auditRows, codeIn } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

interface ListedTool {
  name: string;
  annotations: object;
  inputSchema: { properties: object; required: string[] };
}

const listed = async (h: Harness, token: string) =>
  ((await (await mcp(h, 'tools/list', {}, token)).json()) as { result: { tools: ListedTool[] } }).result.tools;

test('G3: with Teams on the tool is listed as a change, with every argument required and a code field', async () => {
  const { h, token } = await connectedChannels();
  const tool = (await listed(h, token)).find(({ name }) => name === 'cec_post_channel_message');
  const needed = ['alias', 'channel', 'team', 'text'];
  expect(tool?.annotations).toMatchObject({ readOnlyHint: false, destructiveHint: true });
  expect(tool?.inputSchema.required.toSorted()).toEqual(needed);
  expect(Object.keys(tool?.inputSchema.properties ?? {}).sort()).toEqual([...needed, 'confirm_code'].sort());
  expect(tool?.inputSchema).toMatchObject({ additionalProperties: false });
});

test('T-G20: a post’s row holds the team, channel and message IDs; no name or text is in the rows, app log or state folder', async () => {
  const logs = (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) =>
    vi.spyOn(console, level).mockImplementation(() => undefined),
  );
  let failing = '';
  const { h, post, confirm } = await connectedChannels({
    graph: ({ url }) => (failing && url.includes(failing) ? new Response(null, { status: 500 }) : undefined),
  });
  const confirm_code = codeIn((await post()).text);
  // Read now, while the code is still pending.
  const pending = writtenState(h);
  await post({ confirm_code });
  await post({ team: 'Sample Gamma Team' });
  aSecondLater();
  failing = '/messages';
  await confirm();
  failing = '/joinedTeams';
  await post();

  const found = [TEAM.id, CHANNEL.id];
  const row = { time: expect.any(String), user: expect.any(String), microsoftAccount: `${TENANT}.${OBJECT_ID}`, tool: 'cec_post_channel_message', alias: 'work', itemIds: [] };
  const previewed = { ...row, outcome: 'previewed', itemIds: found, confirmCodeUsed: false, approval: 'none' };
  const inOrder = auditRows(h).toSorted((a, b) =>
    `${String(a.outcome)} ${String(a.confirmCodeUsed)}`.localeCompare(`${String(b.outcome)} ${String(b.confirmCodeUsed)}`),
  );
  expect(inOrder).toEqual([
    { ...row, outcome: 'done', itemIds: [...found, POST_ID], confirmCodeUsed: true, approval: 'code' },
    { ...row, outcome: 'failed', confirmCodeUsed: false, approval: 'none' },
    { ...row, outcome: 'failed', itemIds: found, confirmCodeUsed: true, approval: 'code' },
    previewed,
    previewed,
    { ...row, outcome: 'refused-input', confirmCodeUsed: false, approval: 'none' },
  ]);

  const kept = pending + writtenState(h) + JSON.stringify(logs.map((log) => log.mock.calls));
  const names = [TEAM, OTHER_TEAM, CHANNEL, PRIVATE_CHANNEL].map(({ displayName }) => displayName);
  for (const secret of [...names, 'Sample Gamma Team', ...TEXT.split('\n'), 'sample-microsoft']) {
    expect(kept).not.toContain(secret);
  }
  const audit = JSON.stringify(auditRows(h));
  for (const secret of [WORK_NAME, PERSONAL_NAME, confirm_code]) expect(audit).not.toContain(secret);
});

test('T-G21, T-M2: with every switch on, the full tool list is exactly this one, no tool deletes or edits, and only the cancel tool cancels', async () => {
  const all = {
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
  };
  const { h, token } = await connectedChannels(all);
  const answer = await newer(h, 'tools/list', {}, token, CARD);
  const names = ((await answer.json()) as { result: { tools: ListedTool[] } }).result.tools.map(({ name }) => name);
  // The whole list, so that a tool added later has to be looked at here. For a client that can show the card, which
  // is told of the most.
  expect(names.toSorted()).toEqual([
    'cec_answer_invite',
    'cec_approval_status',
    'cec_cancel_event',
    'cec_card_press',
    'cec_card_show',
    'cec_change_contact',
    'cec_change_event',
    'cec_copy_files',
    'cec_create_event',
    'cec_draft_mail',
    'cec_end_link',
    'cec_file_access',
    'cec_file_job',
    'cec_file_mail',
    'cec_file_many_mails',
    'cec_find_contacts',
    'cec_find_files',
    'cec_find_people',
    'cec_find_times',
    'cec_forward_mail',
    'cec_hand_over_picture',
    'cec_list_accounts',
    'cec_list_channels',
    'cec_list_chats',
    'cec_list_events',
    'cec_list_mail_folders',
    'cec_list_plans',
    'cec_list_tasks',
    'cec_list_work_area',
    'cec_move_files',
    'cec_open_file',
    'cec_out_of_office',
    'cec_post_channel_message',
    'cec_read_channel',
    'cec_read_chat',
    'cec_read_event',
    'cec_read_mail',
    'cec_read_task',
    'cec_reply_mail',
    'cec_save_attachments',
    'cec_save_contact',
    'cec_save_entry',
    'cec_save_file',
    'cec_save_shared_tasks',
    'cec_save_tasks',
    'cec_search_mail',
    'cec_search_teams',
    'cec_send_chat_message',
    'cec_send_mail',
    'cec_share_files',
  ]);
  // Ending a sharing link and moving a file are allowed, under the names of their own tools.
  for (const name of names) expect(name).not.toMatch(/delete|remove|trash|purge|edit|update/i);
  // Cancelling has one tool of its own.
  expect(names.filter((name) => /cancel/i.test(name) && name !== 'cec_cancel_event')).toEqual([]);

  // Any other client has the same without the two of the card itself: what needs a card gets the page there.
  const without = names.filter((name) => !['cec_card_press', 'cec_card_show'].includes(name));
  expect((await listed(h, token)).map(({ name }) => name)).toEqual(without);
});

test('T-R4: a channel that others share is refused for a post and an answer, by name and by ID, with every kind of approval', async () => {
  const home = team(8, 'Sample Home Team');
  const shared = incoming(21, 'Sample Shared', home.id);
  for (const card of [false, true]) {
    const { h, token, post, microsoft, changes } = await connectedChannels(card ? CARD_ON : {});
    Object.assign(microsoft, { associated: [[{ id: home.id, displayName: home.displayName, tenantId: TENANT }]], incoming: { [TEAM.id]: [[shared]] } });
    // Even where Microsoft lists its channels to somebody who is not in the team.
    microsoft.channels[home.id] = [[channel(21, 'Sample Shared', 'shared')]];
    for (const place of [
      { channel: 'Sample Shared' },
      { channel: shared.id },
      { team: home.id, channel: shared.id },
      { team: home.id, channel: 'Sample Shared' },
      { team: home.displayName, channel: shared.id },
      { team: home.displayName, channel: 'Sample Shared' },
    ]) {
      for (const more of card ? [{}, { post_id: POST_ID }] : [{}]) {
        const what = JSON.stringify([card, place, more]);
        const answer = card
          ? await callCard(h, token, 'cec_post_channel_message', { alias: 'work', team: TEAM.displayName, text: TEXT, ...place, ...more })
          : undefined;
        const text = answer ? textOf(answer) : (await post(place)).text;
        expect(text, what).toMatch(/^"(?:team|channel)" is not the whole name or the ID of a (?:team|channel) this account/);
        expect(text, what).toContain('Nothing was done.');
        expect(text, what).not.toContain('Confirm code');
        if (answer) expect(keyOf(answer), what).toBe('no-key');
      }
    }
    expect(changes()).toEqual([]);
    // Posting does not even look at what others share.
    expect(h.calls.filter(({ url }) => url.startsWith(GRAPH) && /teamwork|incomingChannels|messages/.test(url))).toEqual([]);
  }
});

test('T-R8: on a copy with the new switches off, as the regulated one, posting and sending are the same tools with the same requests as before', async () => {
  // The regulated copy sends in Teams with two approvals, without the box, the card and all that came later.
  const { h, token, confirm, send, graphCalls } = await connectedChannels({ config: { ...config, copyLabel: 'Regulated copy', warnsOfCopies: true } });
  const tools = await listed(h, token);
  expect(tools.map(({ name }) => name).filter((name) => /channel|chat|teams|task|plan/.test(name)).toSorted()).toEqual(['cec_post_channel_message', 'cec_send_chat_message']);
  expect(JSON.stringify(tools)).not.toMatch(/chat_id|post_id|shared with|share are listed/);
  const at = (from: number) => graphCalls().slice(from).map((url) => decodeURIComponent(url.slice(GRAPH.length)).replace(/\?.*/, ''));
  h.calls.length = 0;
  expect((await confirm()).isError).toBe(false);
  const looks = ['/me/joinedTeams', `/teams/${TEAM.id}/channels`];
  expect(at(0)).toEqual([...looks, ...looks, `/teams/${TEAM.id}/channels/${CHANNEL.id}/messages`]);
  h.calls.length = 0;
  expect((await send({ chat_id: CHANNEL.id })).text).toMatch(/^This tool takes alias, to, text and confirm_code only\./);
  expect(h.calls).toEqual([]);
  expect((await send()).isError).toBe(false);
  expect(at(0).every((path) => path.startsWith('/users'))).toBe(true);
  for (const name of ['cec_search_teams', 'cec_list_channels', 'cec_read_channel', 'cec_read_task']) {
    const answer = await mcp(h, 'tools/call', { name, arguments: { alias: 'work' } }, token);
    expect(await answer.json(), name).toMatchObject({ error: { message: expect.stringContaining('Unknown tool') } });
  }
});
