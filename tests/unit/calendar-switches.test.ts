import { expect, test } from 'vitest';
import { readConfig } from '../../src/settings.js';
import { mcp, PERSONAL_CLIENT, PERSONAL_OBJECT_ID, TENANT, WORK_CLIENT, type HarnessOptions } from '../helpers.js';
import { newer } from '../sample-box.js';
import { CARD } from '../sample-card.js';
import { connectedMail } from '../sample-mail.js';

const work = {
  CEC_ORIGIN: 'https://cec.sample.test/',
  CEC_WORK_TENANT_ID: TENANT,
  CEC_WORK_CLIENT_ID: WORK_CLIENT,
  CEC_PERSONAL_CLIENT_ID: PERSONAL_CLIENT,
  CEC_PERSONAL_OBJECT_ID: PERSONAL_OBJECT_ID,
};
const withCard = { ...work, CEC_APPROVAL_BOX_ENABLED: 'true', CEC_APPROVAL_CARD_ENABLED: 'true' };
const regulated = {
  CEC_ORIGIN: 'https://cec.sample.test/',
  CEC_COPY: 'regulated',
  CEC_REGULATED_TENANT_ID: TENANT,
  CEC_REGULATED_CLIENT_ID: WORK_CLIENT,
};
/** Each switch, its field, and what else must be on besides the card. */
const SWITCHES = [
  ['CEC_CALENDAR_ENABLED', 'calendarEnabled', {}],
  ['CEC_CANCEL_ENABLED', 'cancelEnabled', { CEC_CALENDAR_ENABLED: 'true' }],
  ['CEC_MAILBOX_ENABLED', 'mailboxEnabled', {}],
] as const;
/** The tools that are there only with one of the switches on. A later phase adds its own. */
const NEW_TOOLS = ['cec_list_events', 'cec_read_event', 'cec_find_people', 'cec_find_times', 'cec_save_entry'];
/** The same for the switch of the mailbox. */
const MAILBOX_TOOLS = ['cec_list_mail_folders', 'cec_file_mail'];
const MAILBOX_ON_CARD = ['cec_file_many_mails', 'cec_out_of_office'];
/** The same, that only a client that shows the card is told of. */
const ON_CARD = ['cec_change_event', 'cec_cancel_event', 'cec_answer_invite'];
/** The tools by which something of the calendar goes to other people, those of later phases included. */
const REACHES_OTHERS = ['cec_create_event', 'cec_change_event', 'cec_cancel_event', 'cec_answer_invite'];

test('T-M1: each switch is on for "true" alone, and off without the setting', () => {
  for (const [name, field, needs] of SWITCHES) {
    for (const copy of [work, withCard, regulated]) {
      expect(readConfig(copy)[field], name).toBe(false);
      expect(readConfig({ ...copy, [name]: 'false' })).toEqual(readConfig(copy));
      for (const value of ['', 'True', 'TRUE', 'False', ' true', 'true ', '1', '0', 'yes', 'on']) {
        expect(() => readConfig({ ...copy, [name]: value }), `${name}=${value}`).toThrow(`Setting ${name} must be true or false`);
      }
    }
    expect(readConfig({ ...withCard, ...needs, [name]: 'true' })).toEqual({ ...readConfig({ ...withCard, ...needs }), [field]: true });
  }
});

test('T-M1: with any of them on and the card off the app does not start, on either copy', () => {
  for (const [name, , needs] of SWITCHES) {
    for (const copy of [work, { ...work, CEC_APPROVAL_BOX_ENABLED: 'true' }, { ...work, CEC_APPROVAL_CARD_ASSUMED: 'true' }, regulated]) {
      expect(() => readConfig({ ...copy, [name]: 'true' }), name).toThrow(`Setting ${name} needs CEC_APPROVAL_CARD_ENABLED`);
      expect(() => readConfig({ ...copy, ...needs, [name]: 'true' }), name).toThrow('needs CEC_APPROVAL_CARD_ENABLED');
    }
  }
  expect(() => readConfig({ ...withCard, CEC_CANCEL_ENABLED: 'true' })).toThrow('Setting CEC_CANCEL_ENABLED needs CEC_CALENDAR_ENABLED');
});

const OTHERS = {
  sendEnabled: true,
  invitesEnabled: true,
  teamsEnabled: true,
  mailReadEnabled: true,
  approvalBoxEnabled: true,
  approvalCardEnabled: true,
  sharingLinksEnabled: true,
  filesEnabled: true,
} satisfies HarnessOptions;
const ALL_NEW = { calendarEnabled: true, cancelEnabled: true, mailboxEnabled: true } satisfies HarnessOptions;

interface Listed {
  result: { tools: { name: string }[] };
}
/** The whole list, as an older client and one that shows the card are told of it. */
async function lists({ h, token }: Awaited<ReturnType<typeof connectedMail>>) {
  const answers = [await mcp(h, 'tools/list', {}, token), await newer(h, 'tools/list', {}, token, CARD)];
  return Promise.all(answers.map(async (answer) => ((await answer.json()) as Listed).result.tools));
}
const namesOf = (tools: readonly { name: string }[] = []) => tools.map(({ name }) => name);

test('T-M1: with the three switches off no new tool is listed or can be called, and the others are as before', async () => {
  const off = await connectedMail(OTHERS);
  const on = await lists(await connectedMail({ ...OTHERS, ...ALL_NEW }));
  const added = [...NEW_TOOLS, ...MAILBOX_TOOLS, ...ON_CARD, ...MAILBOX_ON_CARD];
  const [old = [], card = []] = await lists(off);
  for (const tools of [old, card]) expect(namesOf(tools).filter((name) => added.includes(name))).toEqual([]);
  expect(namesOf(on[0])).toEqual(expect.arrayContaining([...NEW_TOOLS, ...MAILBOX_TOOLS]));
  expect(namesOf(on[1])).toEqual(expect.arrayContaining(added));
  // An invite takes more with the calendar on, by the card and by the page. With it off, it is what it was.
  const others = (tools: readonly { name: string }[] = []) => tools.filter(({ name }) => !added.includes(name) && name !== 'cec_create_event');
  expect(others(old)).toEqual(others(on[0]));
  expect(others(card)).toEqual(others(on[1]));
  const inviteOf = (tools: readonly { name: string }[]) => tools.find(({ name }) => name === 'cec_create_event') as unknown as { inputSchema: object };
  expect(inviteOf(card).inputSchema).toEqual(inviteOf(old).inputSchema);
  for (const tools of [old, card]) {
    expect(inviteOf(tools)).toMatchObject({ description: expect.stringMatching(/No repeating events, rooms, attachments, online meeting links or optional attendees\.$/) });
  }
  for (const name of added) {
    const answer = await mcp(off.h, 'tools/call', { name, arguments: { alias: 'work' } }, off.token);
    expect(await answer.json(), name).toMatchObject({ error: { message: expect.stringContaining('Unknown tool') } });
  }
  expect(off.h.calls).toEqual([]);
});

test('T-M1: the switches for cancelling and the mailbox do not turn on what belongs to the calendar switch', async () => {
  for (const tools of await lists(await connectedMail({ ...OTHERS, cancelEnabled: true, mailboxEnabled: true }))) {
    for (const name of [...NEW_TOOLS, ...ON_CARD]) expect(namesOf(tools)).not.toContain(name);
    expect(namesOf(tools)).toEqual(expect.arrayContaining(MAILBOX_TOOLS));
  }
});

test('T-M1: the switch for the mailbox turns on its four tools and nothing else', async () => {
  const without = await lists(await connectedMail({ ...OTHERS, ...ALL_NEW, mailboxEnabled: false }));
  const all = await lists(await connectedMail({ ...OTHERS, ...ALL_NEW }));
  const mailbox = [...MAILBOX_TOOLS, ...MAILBOX_ON_CARD];
  for (const [index, tools] of without.entries()) expect(tools).toEqual(all[index]?.filter(({ name }) => !mailbox.includes(name)));
  expect(namesOf(all[1])).toEqual(expect.arrayContaining(mailbox));
});

test('T-M1, T-M10: the switch for cancelling turns on the tool for it and nothing else', async () => {
  const [, without = []] = await lists(await connectedMail({ ...OTHERS, ...ALL_NEW, cancelEnabled: false }));
  const [, all = []] = await lists(await connectedMail({ ...OTHERS, ...ALL_NEW }));
  expect(namesOf(all)).toContain('cec_cancel_event');
  expect(without).toEqual(all.filter(({ name }) => name !== 'cec_cancel_event'));
});

test('T-M1: without the invites switch no tool that reaches others from the calendar is listed', async () => {
  for (const tools of await lists(await connectedMail({ ...OTHERS, ...ALL_NEW, invitesEnabled: false }))) {
    for (const name of REACHES_OTHERS) expect(namesOf(tools)).not.toContain(name);
    expect(namesOf(tools)).toEqual(expect.arrayContaining(['cec_list_events', 'cec_save_entry']));
  }
});
