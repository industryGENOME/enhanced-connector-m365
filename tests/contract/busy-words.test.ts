import { afterEach, expect, test, vi } from 'vitest';
import type { Harness } from '../helpers.js';
import { callNewer, SENDING } from '../sample-box.js';
import { connectedEvents, sampleEvent } from '../sample-calendar.js';
import { callCard, connectedCardFiles, keyOf, textOf, type Answer } from '../sample-card.js';
import { connectedFinding, folder, WORK_DRIVE, item, LIBRARY } from '../sample-finding.js';
import { quiet } from '../sample-hostile.js';
import { connectedLinks } from '../sample-links.js';
import { connectedBoxes, mails, REPLY_ON, TURN_ON } from '../sample-mailbox.js';
import { connectedOwn, ownMeeting, theirMeeting } from '../sample-own.js';
import { connectedPage, pathIn, requestIn, wordsOf } from '../sample-page.js';
import { connectedFirm, GROUP_ID } from '../sample-people.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { ORIGINAL_ID } from '../sample-reply.js';
import { connectedSharing } from '../sample-sharing.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const BUSY = 'Microsoft was busy and did not answer in time. Nothing was done. Try again in a minute.';
const answer = () => Response.json({ error: { message: 'zzmicrosoft' } }, { status: 429, headers: { 'retry-after': '60' } });
/** From now on Microsoft is too busy for anything, and for longer than a call waits. */
const makeBusy = (h: Harness) => {
  h.limit.take = async () => answer();
};
const HAS_CONTENT = /zz|sample\.test|sample subject|Customers|old words|I am away|m-\d|Anna|sample-microsoft/;

test('T-N5: where Microsoft stays busy and nothing was done, every tool says just that, and the log says 429', async () => {
  const logs = quiet();
  const files = await connectedCardFiles();
  const finding = await connectedFinding();
  const sharing = await connectedSharing();
  const links = await connectedLinks();
  const calendar = await connectedEvents([sampleEvent('a', '2026-03-02T08:00Z', '2026-03-02T08:45Z')]);
  const own = await connectedOwn([ownMeeting()]);
  const invited = await connectedOwn([theirMeeting()]);
  const box = await connectedBoxes({ messages: mails(11) });
  const firm = await connectedFirm();
  const words = { alias: 'work', message_id: ORIGINAL_ID, text: 'zz new words' };
  const days = { first_day: '2126-03-04', last_day: '2126-03-05' };
  const file = `${WORK_DRIVE}/a`;
  const mail = (tool: string, args: object) => async () => textOf(await callCard(files.h, files.token, tool, args));
  const [link] = await links.linksOf({ file });
  const cases: [string, Harness, () => Promise<string | { text: string } | Answer>][] = [
    ['search', files.h, mail('cec_search_mail', { alias: 'work', words: 'offer' })],
    ['read', files.h, mail('cec_read_mail', { alias: 'work', message_id: ORIGINAL_ID })],
    ['work area', files.h, mail('cec_list_work_area', { alias: 'work' })],
    ['reply', files.h, mail('cec_reply_mail', { ...words, all: true })],
    ['forward', files.h, mail('cec_forward_mail', { ...words, to: ['new@sample.test'] })],
    ['reply draft', files.h, mail('cec_draft_mail', { ...words, kind: 'reply' })],
    ['find files', finding.h, () => finding.find({ alias: 'work', folder: 'top' })],
    ['copy', finding.h, () => finding.tool('cec_copy_files', { alias: 'work', files: [`${WORK_DRIVE}/work-offer`], folder: 'top' })],
    ['share', sharing.h, () => sharing.share({ action: 'copy', files: [file], folder: `${LIBRARY}/lib-to` })],
    ['access', links.h, () => links.access({ file })],
    ['end link', links.h, () => links.endLink({ file, link })],
    ['events', calendar.h, () => calendar.list()],
    ['event', calendar.h, () => calendar.read()],
    ['change', own.h, () => own.change({ subject: 'x' })],
    ['cancel', own.h, () => own.cancel()],
    ['answer', invited.h, () => invited.answer({ answer: 'accept' })],
    ['folders', box.h, () => box.folders()],
    ['file', box.h, () => box.file({ message_ids: ['m-1'] })],
    ['file many', box.h, () => box.fileMany()],
    ['office show', box.h, () => box.office({ action: 'show' })],
    ['office on', box.h, () => box.office(TURN_ON)],
    ['people', firm.h, () => firm.find({ name: 'Anna' })],
    ['group', firm.h, () => firm.find({ group: GROUP_ID })],
    ['times', firm.h, () => firm.times({ ...days, minutes: 30 })],
  ];
  for (const [, h] of cases) makeBusy(h);
  for (const [name, h, ask] of cases) {
    for (const log of logs) log.mockClear();
    const given = await ask();
    const text = typeof given === 'string' ? given : 'text' in given ? given.text : textOf(given);
    expect(text.replace(/^From: .*\n/, ''), name).toBe(BUSY);
    expect(auditRows(h).at(-1), name).toMatchObject({ outcome: 'failed' });
    const said = JSON.stringify(logs.map((log) => log.mock.calls));
    expect(said, name).toContain('Tool call failed: Microsoft Graph answered 429');
    expect(said, name).not.toMatch(HAS_CONTENT);
  }
});

test('T-N5: filing that ends in the middle says how many were moved and that Microsoft was busy, and at the first that nothing was done', async () => {
  const logs = quiet();
  for (const at of [1, 4]) {
    const graph = ({ url }: { url: string }) => (url.endsWith(`/m-${at}/move`) ? answer() : undefined);
    const direct = await connectedBoxes({ messages: mails(6) }, { graph });
    const { text, isError } = await direct.file();
    const many = await connectedBoxes({ messages: mails(11) }, { graph });
    const card = await many.open(await many.fileMany());
    await card.press('Move');
    expect(isError).toBe(true);
    if (at === 1) {
      expect(text).toBe(`From: owner@sample.test (work)\n${BUSY}`);
      expect(card.text()).toMatch(/^Nothing was changed, /);
      expect(card.text()).toContain(BUSY);
      expect(card.told[0]).toContain(BUSY);
    } else {
      expect(ownPart(text)).toContain('3 of 6 emails are moved. It ended at the next one: Microsoft was busy.');
      expect(wrapped(text)).toMatch(/State: moved.*State: Microsoft was busy.*State: not begun/s);
      expect(card.text()).toMatch(/^Not finished, .*3 of 11 emails are moved\. It ended at the next one: Microsoft was busy\./s);
    }
    for (const { h } of [direct, many]) expect(JSON.stringify(auditRows(h))).not.toMatch(/sample subject|Customers|zz/);
  }
  const said = JSON.stringify(logs.map((log) => log.mock.calls));
  expect(said).toContain('Microsoft Graph answered 429');
  expect(said).not.toMatch(HAS_CONTENT);
});

test('T-N5: a copy or a move of files that ends at the first says that nothing was done, and in the middle how many were taken', async () => {
  quiet();
  const files = [`${WORK_DRIVE}/work-offer`, `${WORK_DRIVE}/work-second`];
  for (const [name, after] of [['cec_copy_files', 'being copied'], ['cec_move_files', 'moved']] as const) {
    for (const at of [1, 2]) {
      const finding = await connectedFinding();
      const inTop = { parentReference: { driveId: WORK_DRIVE, driveType: 'business', id: 'from', path: `/drives/${WORK_DRIVE}/root:/From` } };
      finding.stub.known = [folder(WORK_DRIVE, 'from', 'From'), folder(WORK_DRIVE, 'to', 'To')];
      finding.stub.children = new Map([
        ['from', [item(WORK_DRIVE, 'work-offer', 'a.pdf', inTop), item(WORK_DRIVE, 'work-second', 'b.pdf', inTop)]],
        ['to', []],
      ]);
      let changes = 0;
      const take = finding.h.limit.take.bind(finding.h.limit);
      finding.h.limit.take = async (call, given) => (call.method !== 'GET' && (changes += 1) === at ? answer() : take(call, given));
      const { text, isError } = await finding.tool(name, { alias: 'work', files, folder: `${WORK_DRIVE}/to` });
      expect(isError).toBe(true);
      // Nothing is tried again.
      expect(changes).toBe(at);
      if (at === 1) expect(text.replace(/^From: .*\n/, '')).toBe(BUSY);
      else expect(ownPart(text)).toMatch(new RegExp(`1 of 2 files is ${after} .*It ended at the next one: Microsoft was busy\\.`));
    }
  }
});

test('T-N5: where something may have been sent or changed, the words stay as they were and say where to look', async () => {
  const logs = quiet();
  const graph = ({ method }: { method: string }) => (method === 'GET' ? undefined : answer());
  for (const { kind, tool } of SENDING) {
    const { ask, press, status } = await connectedPage(kind, { graph });
    const asked = await ask();
    expect(wordsOf(await press(pathIn(asked))), tool).toMatch(/did not finish/);
    const { text } = await status(requestIn(asked));
    expect(text, tool).not.toContain(BUSY);
    expect(text, tool).toMatch(/[Ll]ook|[Cc]heck/);
  }
  const office = await connectedBoxes({ reply: { ...REPLY_ON } }, { graph });
  const told = textOf(await office.press(keyOf(await office.office({ action: 'off' })), 'send'));
  expect(told).toContain('may or may not be made: look at the automatic replies in Outlook');
  // The same press once Microsoft is busy before the change: nothing was done.
  const later = await connectedPage();
  const asked = await later.ask();
  makeBusy(later.h);
  await later.press(pathIn(asked));
  expect((await callNewer(later.h, later.token, 'cec_approval_status', { alias: 'work', request: requestIn(asked) }, { capabilities: {} })).text).toMatch(/did not finish/);
  expect(JSON.stringify(logs.map((log) => log.mock.calls))).not.toMatch(HAS_CONTENT);
});
