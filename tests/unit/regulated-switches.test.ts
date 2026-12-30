import { expect, test } from 'vitest';
import { readConfig } from '../../src/settings.js';
import { PERSONAL_CLIENT, PERSONAL_OBJECT_ID, TENANT, WORK_CLIENT } from '../helpers.js';
import { CARD } from '../sample-card.js';
import { connectedRegulated, REGULATED, OLD_SWITCHES, on, toolsFor } from '../sample-regulated.js';
import { COPY, STORE_ADDRESS } from '../sample-store.js';

const WORK = {
  CEC_ORIGIN: 'https://cec.sample.test/',
  CEC_WORK_TENANT_ID: TENANT,
  CEC_WORK_CLIENT_ID: WORK_CLIENT,
  CEC_PERSONAL_CLIENT_ID: PERSONAL_CLIENT,
  CEC_PERSONAL_OBJECT_ID: PERSONAL_OBJECT_ID,
};
const SAVING = 'CEC_FILE_SAVING_ENABLED';
const BOX = 'CEC_APPROVAL_BOX_ENABLED';
const CARD_ON = [BOX, 'CEC_APPROVAL_CARD_ENABLED'];
/** What this copy may turn on from build 3, and what each needs. */
const NEW_SWITCHES: Record<string, string[]> = {
  [BOX]: [],
  CEC_APPROVAL_CARD_ENABLED: [BOX],
  CEC_CALENDAR_ENABLED: CARD_ON,
  CEC_CANCEL_ENABLED: [...CARD_ON, 'CEC_CALENDAR_ENABLED'],
  CEC_MAILBOX_ENABLED: CARD_ON,
  CEC_TEAMS_READ_ENABLED: [],
  CEC_CONTACTS_ENABLED: CARD_ON,
  CEC_TASKS_ENABLED: CARD_ON,
  [SAVING]: CARD_ON,
};
/** With the card on it needs the locked copy of the audit log as well. */
const WITH_COPY = { ...REGULATED, ...COPY };
const NEVER = ['CEC_SHARING_LINKS_ENABLED', 'CEC_APPROVAL_CARD_ASSUMED', 'CEC_FILES_ENABLED'];
const EVERY = [...OLD_SWITCHES, ...Object.keys(NEW_SWITCHES)];

/** Each group of tools, and all the switches that it takes. */
const TOOLS: [needs: string[], tools: string[]][] = [
  [[], ['cec_list_accounts']],
  [CARD_ON, ['cec_approval_status', 'cec_card_press', 'cec_card_show']],
  [['CEC_SEND_ENABLED'], ['cec_send_mail', 'cec_list_work_area']],
  [['CEC_SEND_ENABLED', ...CARD_ON], ['cec_draft_mail', 'cec_hand_over_picture']],
  [['CEC_MAIL_READ_ENABLED'], ['cec_search_mail', 'cec_read_mail']],
  [['CEC_SEND_ENABLED', 'CEC_MAIL_READ_ENABLED'], ['cec_reply_mail', 'cec_forward_mail']],
  [['CEC_INVITES_ENABLED'], ['cec_create_event']],
  [['CEC_TEAMS_ENABLED'], ['cec_send_chat_message', 'cec_post_channel_message']],
  [['CEC_CALENDAR_ENABLED'], ['cec_list_events', 'cec_read_event', 'cec_find_people', 'cec_find_times', 'cec_save_entry']],
  [['CEC_CALENDAR_ENABLED', 'CEC_INVITES_ENABLED'], ['cec_change_event', 'cec_answer_invite']],
  [['CEC_CALENDAR_ENABLED', 'CEC_INVITES_ENABLED', 'CEC_CANCEL_ENABLED'], ['cec_cancel_event']],
  [['CEC_MAILBOX_ENABLED'], ['cec_list_mail_folders', 'cec_file_mail', 'cec_file_many_mails', 'cec_out_of_office']],
  [['CEC_TEAMS_READ_ENABLED'], ['cec_list_chats', 'cec_read_chat', 'cec_list_channels', 'cec_read_channel', 'cec_search_teams']],
  [['CEC_CONTACTS_ENABLED'], ['cec_find_contacts', 'cec_save_contact', 'cec_change_contact']],
  [['CEC_TASKS_ENABLED'], ['cec_list_tasks', 'cec_read_task', 'cec_list_plans', 'cec_save_tasks', 'cec_save_shared_tasks']],
  [[SAVING], ['cec_find_files', 'cec_save_file', 'cec_file_job']],
  [[SAVING, 'CEC_MAIL_READ_ENABLED'], ['cec_save_attachments']],
];
const toolsWith = (switches: readonly string[]) => TOOLS.flatMap(([needs, tools]) => (needs.every((name) => switches.includes(name)) ? tools : [])).toSorted();

test('T-X1: the regulated copy starts with each switch it may have, with what that needs, and has exactly the tools of those', async () => {
  const sets = [
    [],
    ...Object.entries(NEW_SWITCHES).map(([name, needs]) => [...needs, name]),
    // Each next to every old one as well, because some tools take two.
    ...Object.entries(NEW_SWITCHES).map(([name, needs]) => [...OLD_SWITCHES, ...needs, name]),
    EVERY,
  ];
  for (const switches of sets) {
    const { h, token } = await connectedRegulated(switches);
    expect((await toolsFor(h, token, CARD)).map(({ name }) => name).toSorted(), switches.join()).toEqual(toolsWith(switches));
    expect(h.calls).toEqual([]);
  }
});

test('T-X1: it stops for sharing links, the assumed card and all file tools, whatever else is on, and says which', () => {
  for (const name of NEVER) {
    for (const others of [[], CARD_ON, EVERY]) {
      expect(() => readConfig({ ...REGULATED, ...on(...others, name) }), name).toThrow(`Setting ${name} cannot be true on this copy`);
    }
    expect(readConfig({ ...REGULATED, [name]: 'false' })).toEqual(readConfig(REGULATED));
    expect(() => readConfig({ ...REGULATED, [name]: 'yes' })).toThrow(`Setting ${name} must be true or false`);
  }
});

test('T-X1: it stops for a switch without any one of those it needs, and for a value that is neither true nor false', () => {
  for (const [name, needs] of Object.entries(NEW_SWITCHES)) {
    expect(() => readConfig({ ...WITH_COPY, ...on(...needs, name) }), name).not.toThrow();
    for (const missing of needs) {
      const rest = needs.filter((need) => need !== missing);
      expect(() => readConfig({ ...WITH_COPY, ...on(...rest, name) }), `${name} without ${missing}`).toThrow(/^Setting \w+ needs \w+$/);
    }
    for (const value of ['', 'True', 'TRUE', ' true', '1', 'yes', 'on']) {
      expect(() => readConfig({ ...WITH_COPY, ...on(...needs), [name]: value }), `${name}=${value}`).toThrow(`Setting ${name} must be true or false`);
    }
  }
});

test('T-X1: saving files is a switch of its own on both copies: off unless exactly true, only with the card, and no other switch with it', () => {
  for (const copy of [WORK, WITH_COPY]) {
    const withCard = { ...copy, ...on(...CARD_ON) };
    expect(readConfig(withCard).fileSavingEnabled).toBe(false);
    expect(readConfig({ ...withCard, [SAVING]: 'false' })).toEqual(readConfig(withCard));
    expect(readConfig({ ...withCard, [SAVING]: 'true' })).toEqual({ ...readConfig(withCard), fileSavingEnabled: true });
    for (const without of [copy, { ...copy, [BOX]: 'true' }]) {
      expect(() => readConfig({ ...without, [SAVING]: 'true' })).toThrow(`Setting ${SAVING} needs CEC_APPROVAL_CARD_ENABLED`);
    }
  }
});

const SETTING = 'CEC_AUDIT_COPY_URL';

test('X2-5: the regulated copy stops without the locked copy of the audit log once its card is on, and never before', () => {
  expect(() => readConfig({ ...REGULATED, ...on(...CARD_ON) })).toThrow(`Setting CEC_APPROVAL_CARD_ENABLED needs ${SETTING}`);
  for (const switches of [[], OLD_SWITCHES, [BOX], ['CEC_TEAMS_READ_ENABLED']]) {
    expect(readConfig({ ...REGULATED, ...on(...switches) }).auditCopyUrl).toBeUndefined();
    // It can have the copy before that as well, for the first try with the switches off (T-X16).
    expect(readConfig({ ...WITH_COPY, ...on(...switches) })).toEqual({ ...readConfig({ ...REGULATED, ...on(...switches) }), auditCopyUrl: STORE_ADDRESS });
  }
  expect(readConfig({ ...WITH_COPY, ...on(...EVERY) }).auditCopyUrl).toBe(STORE_ADDRESS);
});

test('X2-5: the standard copy has none, needs none with its card on, and stops where it is given one', () => {
  expect(readConfig({ ...WORK, ...on(...CARD_ON) }).auditCopyUrl).toBeUndefined();
  for (const value of [STORE_ADDRESS, '', 'x']) expect(() => readConfig({ ...WORK, [SETTING]: value })).toThrow(`Setting ${SETTING} is not for this copy`);
});

test('T-X7: any address but that of one container in Azure stops the app, and the reason does not say it', () => {
  for (const right of ['https://abc.blob.core.windows.net/abc', `https://${'a1'.repeat(12)}.blob.core.windows.net/${'a-1'.repeat(21)}`]) {
    expect(readConfig({ ...REGULATED, [SETTING]: right }).auditCopyUrl).toBe(right);
  }
  for (const wrong of [
    ...['', ' ', 'zzaudit', '/zzaudit', 'https://', 'samplecopy.blob.core.windows.net/zzaudit'],
    ...['http', 'ftp', 'HTTPS'].map((scheme) => `${scheme}://samplecopy.blob.core.windows.net/zzaudit`),
    ...['blob.core.windows.net', '.blob.core.windows.net', 'samplecopy.blob.core.windows.net.sample.test', 'samplecopy.file.core.windows.net', 'samplecopyblob.core.windows.net'].map((host) => `https://${host}/zzaudit`),
    ...['sample.test#', 'sample.test/x', 'sample.test?', 'user@', 'user:word@', 'other.', 'a-b', 'ab', 'ABC', 'a'.repeat(25), 'sample%2etest/'].map((before) => `https://${before}.blob.core.windows.net/zzaudit`),
    'https://user@samplecopy.blob.core.windows.net/zzaudit',
    'https://samplecopy.blob.core.windows.net:443/zzaudit',
    ...['', '/', '/zz', '/zzaudit/', '/zzaudit/more', '//zzaudit', '/zzaudit?sv=1', '/zzaudit?', '/zzaudit#x', '/ZZaudit', '/zz_audit', '/zz--audit', '/-zzaudit', '/zzaudit-', '/$web', '/zz%61udit', '/../zzaudit', `/${'z'.repeat(64)}`, '/zzaudit ', '/zzaudit\n'].map((path) => `https://samplecopy.blob.core.windows.net${path}`),
  ]) {
    expect(() => readConfig({ ...REGULATED, [SETTING]: wrong }), wrong).toThrow(/^Setting CEC_AUDIT_COPY_URL must be the address of one container in Azure's blob storage and nothing else$/);
  }
});
