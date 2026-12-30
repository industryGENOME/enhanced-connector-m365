import { mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, expect, test, vi } from 'vitest';
import { filesOnlyConfig, ORIGIN, type HarnessOptions } from '../helpers.js';
import { connectedBetween } from '../sample-between.js';
import { callNewer, FORM_AND_LINK } from '../sample-box.js';
import { CARD } from '../sample-card.js';
import { connectedRegulated, OLD_SWITCHES, onSampleAccounts, toolsFor } from '../sample-regulated.js';
import { WORK_DRIVE, LIBRARY } from '../sample-finding.js';
import { quiet } from '../sample-hostile.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { sendPiece } from '../sample-saving.js';
import { auditRows, callTool } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const CARD_ON = ['CEC_APPROVAL_BOX_ENABLED', 'CEC_APPROVAL_CARD_ENABLED'];
const SWITCHES = [...OLD_SWITCHES, ...CARD_ON, 'CEC_FILE_SAVING_ENABLED'];
const WITHOUT_MAIL = [...CARD_ON, 'CEC_FILE_SAVING_ENABLED'];
const SAVING = ['cec_file_job', 'cec_find_files', 'cec_save_attachments', 'cec_save_file'];
const OTHERS = ['cec_copy_files', 'cec_move_files', 'cec_share_files', 'cec_open_file', 'cec_file_access', 'cec_end_link'];
const small = Buffer.from('sample content from Claude');

/** The regulated copy with saving alone, on the sample accounts and their files. */
const connected = (options: HarnessOptions = {}) => connectedBetween({ ...onSampleAccounts(...SWITCHES), ...options });

/** Every tool that a text names. */
const namedIn = (value: unknown) => [...JSON.stringify(value).matchAll(/cec_[a-z_]+/g)].map(([name]) => name);

test('T-X3: saving alone turns on the four tools and no other file tool, for every client, and without reading mail three', async () => {
  for (const [switches, wanted] of [[SWITCHES, SAVING], [WITHOUT_MAIL, SAVING.filter((name) => name !== 'cec_save_attachments')]] as const) {
    const { h, token } = await connectedRegulated(switches);
    const before = await connectedRegulated(switches.filter((name) => name !== 'CEC_FILE_SAVING_ENABLED'));
    for (const capabilities of [undefined, FORM_AND_LINK, CARD]) {
      const tools = await toolsFor(h, token, capabilities);
      const old = await toolsFor(before.h, before.token, capabilities);
      expect(tools.map(({ name }) => name).filter((name) => !old.some((each) => each.name === name)).toSorted()).toEqual(wanted);
      // The rest is as it is without the switch.
      expect(tools.filter(({ name }) => !SAVING.includes(name))).toEqual(old);
    }
    for (const name of OTHERS) {
      const { error } = await callNewer(h, token, name, { alias: 'regulated', files: ['a/b'], folder: 'top' }, { capabilities: CARD });
      expect(error?.message, name).toContain('Unknown tool');
    }
    expect(h.calls).toEqual([]);
  }
});

test('T-X3: with both switches on it is the same as with that for all file tools alone', async () => {
  const all = { config: filesOnlyConfig(), filesEnabled: true };
  const [one, both] = [await connectedBetween(all), await connectedBetween({ ...all, fileSavingEnabled: true })];
  for (const capabilities of [undefined, CARD]) {
    expect(await toolsFor(both.h, both.token, capabilities)).toEqual(await toolsFor(one.h, one.token, capabilities));
  }
});

test('T-X3: there is an address for the pieces of a file, and none for opening one', async () => {
  const saving = await connected();
  const all = await connectedBetween();
  const statusOf = async ({ h }: typeof saving, path: string) => (await h.app.request(ORIGIN + path)).text();
  const [upload, download] = [`/uploads/${'x'.repeat(43)}`, `/downloads/${'x'.repeat(43)}`];
  // With all file tools each answers for itself; here the second is an address like any that never was.
  expect(await statusOf(all, download)).toContain('not_found');
  expect(await statusOf(saving, upload)).toContain('not_found');
  expect(await statusOf(saving, download)).toBe(await statusOf(saving, '/never-was'));
});

test('T-X3: a file from Claude and the attachments of an email are saved as new files, without a card', async () => {
  quiet();
  const { h, addressFor, outcome, saved, saveAttachments, ended, names } = await connected();
  const { address, job } = await addressFor(small);
  expect((await sendPiece(h, address, 0, small)).status).toBe(200);
  expect(ownPart(await outcome(job))).toContain('The file is saved as a new file');
  expect(saved().content).toEqual(small);

  const { text, isError } = await saveAttachments();
  expect(isError).toBe(false);
  const told = await ended(text);
  expect(ownPart(told)).toContain('All 2 files are saved as new files');
  expect(wrapped(told)).toContain('zzoffer.pdf');
  expect(names('to').toSorted()).toEqual(['new.bin', 'zznotes.txt', 'zzoffer.pdf']);
  expect(auditRows(h).filter(({ outcome: end }) => end === 'done').map(({ approval }) => approval)).not.toContain('card');
});

test('T-X3: nothing that is there is ever replaced, because only a card could and there is none for it here', async () => {
  const { save, saveAttachments, puts, stub, share } = await connected();
  const there = async (name: string) => {
    stub.children.set('to', [{ ...(stub.children.get('from')?.[0] as object), id: 'there', name }]);
  };
  await there('NEW.bin');
  expect(await save(small)).toEqual({ isError: true, text: expect.stringMatching(/same name already\. Nothing is replaced/) });
  await there('zzoffer.pdf');
  expect(await saveAttachments()).toEqual({ isError: true, text: expect.stringMatching(/same name already\. Nothing is replaced/) });
  for (const more of [{ replaces: `${WORK_DRIVE}/there` }, { overwrite: true }]) expect((await save(small, more)).isError).toBe(true);
  await expect(share({ action: 'replace', files: [`${WORK_DRIVE}/a`], replaces: `${WORK_DRIVE}/b` })).rejects.toThrow('Unknown tool');
  expect(puts()).toEqual([]);
});

test('T-X3: no description, refusal or answer of these tools names a tool that is not there', async () => {
  quiet();
  for (const switches of [SWITCHES, WITHOUT_MAIL]) {
    const { h, token } = await connectedRegulated(switches);
    for (const capabilities of [undefined, FORM_AND_LINK, CARD]) {
      const tools = await toolsFor(h, token, capabilities);
      const there = tools.map(({ name }) => name);
      for (const tool of tools.filter(({ name }) => SAVING.includes(name))) {
        expect(namedIn(tool).filter((name) => !there.includes(name)), tool.name).toEqual([]);
        expect(tool.description, tool.name).not.toMatch(/on a card|copied|another account/);
      }
    }
  }

  const between = await connected();
  const { h, token, save, saveAttachments, progress, find, addressFor } = between;
  const there = (await toolsFor(h, token, CARD)).map(({ name }) => name);
  const blocked = join(mkdtempSync(join(tmpdir(), 'cec-temp-')), 'file');
  writeFileSync(blocked, 'x');
  const noDisk = await connected({ tempDir: join(blocked, 'files') });
  const answers = [
    await save(small, { folder: `${WORK_DRIVE}/shared` }),
    await save(small, { folder: `${LIBRARY}/lib-to` }),
    await save(small, { folder: 'wrong' }),
    await save(small, { name: '' }),
    await save(small, { size: 0 }),
    await saveAttachments({ folder: `${WORK_DRIVE}/shared` }),
    await saveAttachments({ names: ['zznone.pdf'] }),
    await saveAttachments({ names: [] }),
    await saveAttachments({ folder: 'wrong' }),
    await progress('11111111-1111-4111-8111-111111111111'),
    await progress('wrong'),
    await find({ alias: 'work', folder: 'wrong' }),
    await addressFor(small),
    // The place on the disk is taken now.
    await saveAttachments(),
    await noDisk.save(small),
    await noDisk.saveAttachments(),
  ];
  for (const { text } of answers) {
    expect(namedIn(text).filter((name) => !there.includes(name)), text).toEqual([]);
    expect(text).not.toMatch(/on a card|[Rr]eplacing a file|copying from another account/);
  }
  expect(answers[0]?.text).toMatch(/Others can open this folder.*tell the person, who can move it/s);
  expect(answers.at(-2)?.text).toMatch(/temporary disk.*Nothing was done\.$/s);
});

test('T-X3: it is one account alone: no other alias, no file of another account, and none for an email', async () => {
  const { h, token } = await connectedRegulated(SWITCHES);
  const call = (name: string, args: Record<string, unknown>) => callTool(h, token, name, args);
  const file = { folder: 'top', name: 'x.txt', size: 1, sha256: '0'.repeat(64) };
  for (const alias of ['work', 'personal', 'the regulated copy', '', undefined]) {
    for (const [name, args] of [
      ['cec_find_files', { words: 'x' }],
      ['cec_save_file', file],
      ['cec_save_attachments', { message_id: 'a', folder: 'top' }],
      ['cec_file_job', { job: '11111111-1111-4111-8111-111111111111' }],
    ] as const) {
      const { text, isError } = await call(name, { alias, ...args });
      expect(isError, name).toBe(true);
      expect(text, name).toMatch(/Linked: regulated\. Nothing was done\.$/);
    }
  }
  expect((await call('cec_save_file', { alias: 'regulated', ...file, from_alias: 'personal' })).text).toContain('Nothing was done.');
  const mail = { alias: 'regulated', to: ['a@sample.test'], subject: 'x', body: 'x', attachments: [{ from_alias: 'personal', file: 'a/b' }] };
  expect((await callNewer(h, token, 'cec_send_mail', mail, { capabilities: CARD })).text).toMatch(/Entry 1 of "attachments" is not right.*Nothing was done/);
  for (const capabilities of [undefined, CARD]) {
    expect(JSON.stringify(await toolsFor(h, token, capabilities))).not.toMatch(/from_alias|personal OneDrive/);
  }
  expect(h.calls).toEqual([]);
});

test('T-X3: Sign out is on the accounts page with saving alone, linked or not, and works', async () => {
  const { h, browser } = await connectedRegulated(SWITCHES);
  const button = '<form method="post" action="/accounts/sign-out"><button class="button">Sign out</button></form>';
  expect(await (await browser.get('/accounts')).text()).toContain(button);
  await browser.post('/accounts/unlink', { alias: 'regulated' });
  expect(await (await browser.get('/accounts')).text()).toContain(button);
  const answer = await browser.post('/accounts/sign-out', {});
  expect([answer.status, answer.headers.get('location')]).toEqual([303, '/accounts/signed-out']);
  expect(await (await browser.get('/accounts/signed-out')).text()).toContain('You are signed out');
  expect(h.vault.size).toBe(0);
});
