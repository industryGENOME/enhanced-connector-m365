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
const SWITCHES = [
  ['CEC_TEAMS_READ_ENABLED', 'teamsReadEnabled'],
  ['CEC_CONTACTS_ENABLED', 'contactsEnabled'],
  ['CEC_TASKS_ENABLED', 'tasksEnabled'],
] as const;
/** The tools that are there only with the switch for reading on. A later phase adds its own. */
const READING = ['cec_list_chats', 'cec_read_chat', 'cec_list_channels', 'cec_read_channel', 'cec_search_teams'];
/** The same for the switches for contacts and tasks: those for every client. Each has one more of the card. */
const CONTACTS = ['cec_find_contacts', 'cec_save_contact'];
const TASKS = ['cec_list_tasks', 'cec_read_task', 'cec_list_plans', 'cec_save_tasks'];
const NEW = [...READING, ...CONTACTS, ...TASKS, 'cec_change_contact', 'cec_save_shared_tasks'];
const SENDING = ['cec_send_chat_message', 'cec_post_channel_message'];

test('T-Q1: each switch is on for "true" alone, and off without the setting', () => {
  for (const [name, field] of SWITCHES) {
    for (const copy of [work, withCard, regulated]) {
      expect(readConfig(copy)[field], name).toBe(false);
      expect(readConfig({ ...copy, [name]: 'false' })).toEqual(readConfig(copy));
      for (const value of ['', 'True', 'TRUE', 'False', ' true', 'true ', '1', '0', 'yes', 'on']) {
        expect(() => readConfig({ ...copy, [name]: value }), `${name}=${value}`).toThrow(`Setting ${name} must be true or false`);
      }
    }
    expect(readConfig({ ...withCard, [name]: 'true' })).toEqual({ ...readConfig(withCard), [field]: true });
  }
});

test('T-Q1: contacts and tasks do not start without the card and reading Teams does, on either copy', () => {
  for (const [name] of SWITCHES) {
    // Sending in Teams may be on as well, and changes nothing of that.
    for (const copy of [work, { ...work, CEC_APPROVAL_BOX_ENABLED: 'true' }, regulated, { ...regulated, CEC_TEAMS_ENABLED: 'true' }]) {
      const start = () => readConfig({ ...copy, [name]: 'true' });
      if (name === 'CEC_TEAMS_READ_ENABLED') expect(start()).toEqual({ ...readConfig(copy), teamsReadEnabled: true });
      else expect(start, name).toThrow(`Setting ${name} needs CEC_APPROVAL_CARD_ENABLED`);
    }
  }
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
  calendarEnabled: true,
  cancelEnabled: true,
  mailboxEnabled: true,
} satisfies HarnessOptions;
const ALL_NEW = { teamsReadEnabled: true, contactsEnabled: true, tasksEnabled: true } satisfies HarnessOptions;

interface Listed {
  result: { tools: { name: string }[] };
}
/** The whole list, as an older client and one that shows the card are told of it. */
async function lists({ h, token }: Awaited<ReturnType<typeof connectedMail>>) {
  const answers = [await mcp(h, 'tools/list', {}, token), await newer(h, 'tools/list', {}, token, CARD)];
  return Promise.all(answers.map(async (answer) => ((await answer.json()) as Listed).result.tools));
}
const namesOf = (tools: readonly { name: string }[] = []) => tools.map(({ name }) => name);

test('T-Q1: with the three switches off no new tool is listed or can be called, and the others are as before', async () => {
  const off = await connectedMail(OTHERS);
  const on = await lists(await connectedMail({ ...OTHERS, ...ALL_NEW }));
  for (const [index, tools] of (await lists(off)).entries()) {
    expect(namesOf(on[index])).toEqual(expect.arrayContaining(index === 0 ? [...READING, ...CONTACTS, ...TASKS] : NEW));
    expect(tools).toEqual(on[index]?.filter(({ name }) => !NEW.includes(name)));
  }
  for (const name of NEW) {
    const answer = await mcp(off.h, 'tools/call', { name, arguments: { alias: 'work' } }, off.token);
    expect(await answer.json(), name).toMatchObject({ error: { message: expect.stringContaining('Unknown tool') } });
  }
  expect(off.h.calls).toEqual([]);
});

test('T-Q1: reading and sending in Teams work without each other, and the switches for contacts and tasks turn on neither', async () => {
  const teamsOf = async (options: HarnessOptions) => {
    const [, card] = await lists(await connectedMail({ ...OTHERS, ...options }));
    return namesOf(card).filter((name) => [...READING, ...SENDING].includes(name)).toSorted();
  };
  expect(await teamsOf({ teamsEnabled: false, teamsReadEnabled: true })).toEqual(READING.toSorted());
  expect(await teamsOf({ teamsEnabled: true })).toEqual(SENDING.toSorted());
  expect(await teamsOf({ teamsEnabled: true, teamsReadEnabled: true })).toEqual([...READING, ...SENDING].toSorted());
  expect(await teamsOf({ teamsEnabled: false, contactsEnabled: true, tasksEnabled: true })).toEqual([]);
});
