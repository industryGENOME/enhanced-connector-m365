import { expect, test } from 'vitest';
import { readConfig } from '../../src/settings.js';
import { connectClaude, openBrowser } from '../browser.js';
import { config, harness, mcp, PERSONAL_CLIENT, PERSONAL_OBJECT_ID, TENANT, WORK_CLIENT, type HarnessOptions } from '../helpers.js';
import { newer } from '../sample-box.js';
import { CARD } from '../sample-card.js';
import { connectedFinding } from '../sample-finding.js';

const NAME = 'CEC_FILES_ENABLED';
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
/** The tools that are there only with the switch on. A later phase adds its own. */
const FILE_TOOLS = ['cec_find_files', 'cec_file_job', 'cec_copy_files', 'cec_move_files', 'cec_save_file', 'cec_save_attachments', 'cec_share_files', 'cec_open_file', 'cec_file_access', 'cec_end_link'];

test('T-K2: the file tools are on for "true" alone, and off without the setting', () => {
  for (const copy of [work, withCard, regulated]) {
    expect(readConfig(copy).filesEnabled).toBe(false);
    expect(readConfig({ ...copy, [NAME]: 'false' })).toEqual(readConfig(copy));
    for (const value of ['', 'True', 'TRUE', 'False', ' true', 'true ', '1', '0', 'yes', 'on']) {
      expect(() => readConfig({ ...copy, [NAME]: value }), value).toThrow(NAME);
    }
  }
  expect(readConfig({ ...withCard, [NAME]: 'true' })).toEqual({ ...readConfig(withCard), filesEnabled: true });
});

test('T-K2: with the switch on and the card off, or on the regulated copy, the app does not start', () => {
  for (const copy of [work, { ...work, CEC_APPROVAL_BOX_ENABLED: 'true' }, { ...work, CEC_APPROVAL_CARD_ASSUMED: 'true' }]) {
    expect(() => readConfig({ ...copy, [NAME]: 'true' })).toThrow(`Setting ${NAME} needs CEC_APPROVAL_CARD_ENABLED`);
  }
  expect(() => readConfig({ ...regulated, [NAME]: 'true' })).toThrow(`Setting ${NAME} cannot be true on this copy`);
});

test('T-K2: with the switch off no file tool is listed or can be called, whatever else is on', async () => {
  const others = {
    sendEnabled: true,
    invitesEnabled: true,
    teamsEnabled: true,
    mailReadEnabled: true,
    approvalBoxEnabled: true,
    approvalCardEnabled: true,
    sharingLinksEnabled: true,
  } satisfies HarnessOptions;
  const off = await connectedFinding({ ...others, filesEnabled: false });
  const on = await connectedFinding(others);
  for (const ask of [mcp, newer] as const) {
    const listed = async ({ h, token }: typeof off) => {
      const answer = await ask(h, 'tools/list', {}, token, ...(ask === newer ? [CARD] : []));
      return ((await answer.json()) as { result: { tools: { name: string }[] } }).result.tools.map(({ name }) => name);
    };
    const without = await listed(off);
    expect(without).toEqual((await listed(on)).filter((name) => !FILE_TOOLS.includes(name)));
    for (const name of FILE_TOOLS) {
      expect(without).not.toContain(name);
      const answer = await ask(off.h, 'tools/call', { name, arguments: { alias: 'work', words: 'x' } }, off.token);
      expect(await answer.json()).toMatchObject({ error: { message: expect.stringContaining('Unknown tool') } });
    }
  }
  expect(off.h.calls).toEqual([]);
});

test('T-K2: with the switch off the Linked accounts page is as it was, on either copy', async () => {
  for (const copyLabel of ['Standard copy', 'Regulated copy']) {
    const h = await harness({ config: { ...config, copyLabel }, sendEnabled: true });
    const browser = openBrowser(h);
    await connectClaude(h, browser, 'work');
    expect(await (await browser.get('/accounts')).text()).not.toMatch(/sign[ -]out/i);
    expect((await browser.post('/accounts/sign-out', {})).status).toBe(404);
    expect((await browser.get('/accounts/signed-out')).status).toBe(404);
    expect((await browser.get('/accounts')).status).toBe(200);
  }
});
