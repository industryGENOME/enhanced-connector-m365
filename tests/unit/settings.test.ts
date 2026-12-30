import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test } from 'vitest';
import { readConfig } from '../../src/settings.js';
import { chooseAccount, connectClaude, listAccounts, openBrowser } from '../browser.js';
import { authorizePath, config, filesOnlyConfig, harness, OBJECT_ID, pkce, registeredClientId, TENANT, WORK_CLIENT } from '../helpers.js';

const shared = { CEC_ORIGIN: 'https://cec.sample.test/', CEC_AUDIT_RETENTION_YEARS: '5' };
const work = {
  ...shared,
  CEC_WORK_TENANT_ID: TENANT,
  CEC_WORK_CLIENT_ID: WORK_CLIENT,
  CEC_PERSONAL_CLIENT_ID: config.accounts[1]?.clientId,
  CEC_PERSONAL_OBJECT_ID: config.accounts[1]?.allowedObjectId,
};
const regulated = {
  ...shared,
  CEC_COPY: 'regulated',
  CEC_REGULATED_TENANT_ID: TENANT,
  CEC_REGULATED_CLIENT_ID: WORK_CLIENT,
};

test('without CEC_COPY it is the standard copy, with work, and personal for files alone', () => {
  expect(readConfig(work)).toEqual({ ...filesOnlyConfig(), auditRetentionYears: 5, warnsOfCopies: false });
  expect(readConfig({ ...work, CEC_COPY: 'standard' })).toEqual(readConfig(work));
});

test('without the two personal settings the standard copy has the work account alone, and with one of them it does not start', () => {
  const { CEC_PERSONAL_CLIENT_ID: clientId, CEC_PERSONAL_OBJECT_ID: objectId, ...alone } = work;
  const { accounts, connectorScope } = readConfig(alone);
  expect(accounts.map(({ alias }) => alias)).toEqual(['work']);
  expect(connectorScope).toBe('This connector serves only the Microsoft accounts linked to it as "work", and no other account.');
  expect(() => readConfig({ ...alone, CEC_PERSONAL_CLIENT_ID: clientId })).toThrow('Setting CEC_PERSONAL_OBJECT_ID is missing');
  expect(() => readConfig({ ...alone, CEC_PERSONAL_OBJECT_ID: objectId })).toThrow('Setting CEC_PERSONAL_CLIENT_ID is missing');
});

test('the regulated copy offers the regulated work account alone and needs no personal setting', () => {
  expect(readConfig(regulated)).toEqual({
    origin: 'https://cec.sample.test',
    copyLabel: 'Regulated copy',
    connectorTitle: 'Enhanced Connector for Microsoft 365',
    connectorScope: 'This connector serves only the Microsoft accounts linked to it as "regulated", and no other account.',
    accounts: [
      { alias: 'regulated', type: 'work', label: 'Regulated work account', tenant: TENANT, clientId: WORK_CLIENT },
    ],
    signInPurgedAfterDays: 90,
    auditRetentionYears: 5,
    sendEnabled: false,
    invitesEnabled: false,
    teamsEnabled: false,
    mailReadEnabled: false,
    approvalBoxEnabled: false,
    sharingLinksEnabled: false,
    approvalCardEnabled: false,
    approvalCardAssumed: false,
    warnsOfCopies: true,
    filesEnabled: false,
    fileSavingEnabled: false,
    calendarEnabled: false,
    cancelEnabled: false,
    mailboxEnabled: false,
    teamsReadEnabled: false,
    contactsEnabled: false,
    tasksEnabled: false,
  });
  // The standard copy's settings given by mistake add no account.
  expect(readConfig({ ...work, ...regulated })).toEqual(readConfig(regulated));
});

test('a missing setting stops the app, whichever copy it is', () => {
  for (const copy of [work, regulated]) {
    for (const name of Object.keys(copy)) {
      if (name === 'CEC_COPY' || name === 'CEC_AUDIT_RETENTION_YEARS') continue;
      expect(() => readConfig({ ...copy, [name]: undefined }), name).toThrow(`Setting ${name} is missing`);
    }
  }
  // Without CEC_COPY it is the standard copy, whose settings the regulated copy does not have.
  expect(() => readConfig({ ...regulated, CEC_COPY: undefined })).toThrow('Setting CEC_WORK_TENANT_ID is missing');
});

test('T-F11: sending is on for "true" alone, off for "false" or no setting, and any other value stops the app', () => {
  for (const copy of [work, regulated]) {
    expect(readConfig(copy).sendEnabled).toBe(false);
    expect(readConfig({ ...copy, CEC_SEND_ENABLED: 'false' }).sendEnabled).toBe(false);
    expect(readConfig({ ...copy, CEC_SEND_ENABLED: 'true' }).sendEnabled).toBe(true);
    for (const value of ['', 'True', 'TRUE', 'False', ' true', 'true ', '1', '0', 'yes', 'on']) {
      expect(() => readConfig({ ...copy, CEC_SEND_ENABLED: value }), value).toThrow('CEC_SEND_ENABLED');
    }
  }
});

test('T-G1: each new switch is on for "true" alone, touches no other switch, and any other value stops the app', () => {
  const off = { sendEnabled: false, invitesEnabled: false, teamsEnabled: false, mailReadEnabled: false };
  for (const copy of [work, regulated]) {
    expect(readConfig(copy)).toMatchObject(off);
    for (const [name, field] of [
      ['CEC_SEND_ENABLED', 'sendEnabled'],
      ['CEC_INVITES_ENABLED', 'invitesEnabled'],
      ['CEC_TEAMS_ENABLED', 'teamsEnabled'],
      ['CEC_MAIL_READ_ENABLED', 'mailReadEnabled'],
    ] as const) {
      expect(readConfig({ ...copy, [name]: 'false' }), name).toMatchObject(off);
      expect(readConfig({ ...copy, [name]: 'true' }), name).toMatchObject({ ...off, [field]: true });
      for (const value of ['', 'True', 'TRUE', 'False', ' true', 'true ', '1', '0', 'yes', 'on']) {
        expect(() => readConfig({ ...copy, [name]: value }), `${name}=${value}`).toThrow(name);
      }
    }
  }
});

test('T-H11: the approval box and sharing links are on for "true" alone, and "true" for the links stops the regulated copy', () => {
  for (const [name, field] of [
    ['CEC_APPROVAL_BOX_ENABLED', 'approvalBoxEnabled'],
    ['CEC_SHARING_LINKS_ENABLED', 'sharingLinksEnabled'],
  ] as const) {
    for (const copy of [work, regulated]) {
      expect(readConfig(copy)[field]).toBe(false);
      expect(readConfig({ ...copy, [name]: 'false' })).toEqual(readConfig(copy));
      for (const value of ['', 'True', 'TRUE', 'False', ' true', 'true ', '1', '0', 'yes', 'on']) {
        expect(() => readConfig({ ...copy, [name]: value }), `${name}=${value}`).toThrow(name);
      }
    }
    expect(readConfig({ ...work, [name]: 'true' })).toEqual({ ...readConfig(work), [field]: true });
    const start = () => readConfig({ ...regulated, [name]: 'true' });
    if (name === 'CEC_APPROVAL_BOX_ENABLED') expect(start()).toEqual({ ...readConfig(regulated), approvalBoxEnabled: true });
    else expect(start).toThrow(`Setting ${name} cannot be true on this copy`);
  }
});

test('T-J8: the card switches are on for "true" alone, the card only with the box, and the assumed card stops the regulated copy', () => {
  const withBox = { ...work, CEC_APPROVAL_BOX_ENABLED: 'true' };
  for (const [name, field] of [
    ['CEC_APPROVAL_CARD_ENABLED', 'approvalCardEnabled'],
    ['CEC_APPROVAL_CARD_ASSUMED', 'approvalCardAssumed'],
  ] as const) {
    for (const copy of [work, withBox, regulated]) {
      expect(readConfig(copy)[field]).toBe(false);
      expect(readConfig({ ...copy, [name]: 'false' })).toEqual(readConfig(copy));
      for (const value of ['', 'True', 'TRUE', 'False', ' true', 'true ', '1', '0', 'yes', 'on']) {
        expect(() => readConfig({ ...copy, [name]: value }), `${name}=${value}`).toThrow(name);
      }
    }
    expect(readConfig({ ...withBox, [name]: 'true' })).toEqual({ ...readConfig(withBox), [field]: true });
  }
  expect(() => readConfig({ ...regulated, CEC_APPROVAL_CARD_ENABLED: 'true' })).toThrow('needs CEC_APPROVAL_BOX_ENABLED');
  expect(() => readConfig({ ...regulated, CEC_APPROVAL_CARD_ASSUMED: 'true' })).toThrow('Setting CEC_APPROVAL_CARD_ASSUMED cannot be true on this copy');
  expect(() => readConfig({ ...work, CEC_APPROVAL_CARD_ENABLED: 'true' })).toThrow('needs CEC_APPROVAL_BOX_ENABLED');
});

test('T-J8, K4-3: nothing of the trial card or the trial upload is left in the code, the setup files or the runbook', () => {
  const files = ['src', 'infra', 'docs'].flatMap((folder) =>
    readdirSync(folder, { recursive: true, withFileTypes: true })
      .filter((entry) => entry.isFile())
      .map((entry) => join(entry.parentPath, entry.name)),
  );
  expect(files).toContain('src/app.ts');
  for (const file of files) expect(`${file}\n${readFileSync(file, 'utf8')}`, file).not.toMatch(/trial[ _-]?(?:card|upload)/i);
});

test('T-H28: the title and the scope are one line of plain text each, at most 80 and 400 characters; anything else stops the app', () => {
  for (const copy of [work, regulated]) {
    for (const [name, field, most] of [
      ['CEC_CONNECTOR_TITLE', 'connectorTitle', 80],
      ['CEC_CONNECTOR_SCOPE', 'connectorScope', 400],
    ] as const) {
      for (const value of ['Sample Firm: mail & calendar', 'é'.repeat(most)]) {
        expect(readConfig({ ...copy, [name]: value })).toEqual({ ...readConfig(copy), [field]: value });
      }
      const marks = ['\n', '\r', '\u2028', '\u2029', '\t', '\u0000', '\u202E', '\u200B'];
      for (const value of ['', ' ', 'x'.repeat(most + 1), ...marks.map((mark) => `two${mark}parts`)]) {
        expect(() => readConfig({ ...copy, [name]: value }), JSON.stringify(value)).toThrow(`Setting ${name} must be`);
      }
    }
  }
});

test('an unknown copy stops the app', () => {
  for (const name of ['', 'the regulated copy', 'regulated ', 'other', 'constructor']) {
    expect(() => readConfig({ ...work, ...regulated, CEC_COPY: name }), name).toThrow('CEC_COPY');
  }
});

test('on the regulated copy a person links regulated, read-only, and no other account can be chosen', async () => {
  const h = await harness({ config: readConfig(regulated) });
  const browser = openBrowser(h);
  const clientId = await registeredClientId(h);
  const page = await (await browser.get(authorizePath({ client_id: clientId, code_challenge: pkce().challenge }))).text();
  expect(page).toContain('Enhanced Connector for Microsoft 365 <span>· Regulated copy</span>');
  expect([...page.matchAll(/name="alias" value="([^"]*)"/g)].map(([, alias]) => alias)).toEqual(['regulated']);
  for (const alias of ['work', 'personal']) {
    const answer = await browser.post('/connect/sign-in', { alias });
    expect(answer.headers.get('location') ?? '', alias).not.toContain('login.microsoftonline.com');
  }

  const listed = await listAccounts(h, await connectClaude(h, openBrowser(h), 'regulated'));
  expect(listed).toContain('regulated');
  expect(listed).not.toMatch(/\big\b|personal/);
  expect([...h.vault.keys()]).toHaveLength(1);
});

test('on the regulated copy an account from another tenant is refused and nothing is stored', async () => {
  const h = await harness({ config: readConfig(regulated) });
  const browser = openBrowser(h);
  const clientId = await registeredClientId(h);
  await browser.get(authorizePath({ client_id: clientId, code_challenge: pkce().challenge }));
  h.idToken.tid = OBJECT_ID;
  const answer = await chooseAccount(h, browser, 'regulated');
  expect(answer.headers.get('location') ?? '').not.toContain('code=');
  expect(h.vault.size).toBe(0);
});

test("the unlink page says what the copy's vault does with the stored sign-in", async () => {
  const texts = {
    work: 'The stored sign-in is deleted. Nothing in the mailbox changes.',
    regulated: 'The stored sign-in is removed now and purged after 90 days. Nothing in the mailbox changes.',
  };
  for (const [alias, settings] of [['work', work], ['regulated', regulated]] as const) {
    const h = await harness({ config: readConfig(settings) });
    const browser = openBrowser(h);
    await connectClaude(h, browser, alias);
    const page = await (await browser.get(`/accounts/unlink?alias=${alias}`)).text();
    expect(page).toContain(texts[alias]);
    expect(page).not.toContain(texts[alias === 'work' ? 'regulated' : 'work']);
  }
});
