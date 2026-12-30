import { afterEach, expect, test, vi } from 'vitest';
import { TENANT } from '../helpers.js';
import { colleague, connectedAnswers, OTHER_FIRM, SELF } from '../sample-answer.js';
import { callCard, CARD, connectedCardFiles, keyOf, textOf } from '../sample-card.js';
import { connectedRegulated, OLD_SWITCHES, onSampleAccounts, toolsFor } from '../sample-regulated.js';
import { driveFile, LINK } from '../sample-files.js';
import { quiet } from '../sample-hostile.js';
import { ownEvent, connectedOwn, ownMeeting } from '../sample-own.js';
import { pathIn, wordsOf } from '../sample-page.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const EVERY = [
  ...OLD_SWITCHES,
  ...['APPROVAL_BOX', 'APPROVAL_CARD', 'CALENDAR', 'CANCEL', 'MAILBOX', 'TEAMS_READ', 'CONTACTS', 'TASKS', 'FILE_SAVING'].map((name) => `CEC_${name}_ENABLED`),
];
/** The regulated copy with every switch that it may have. */
const regulated = () => onSampleAccounts(...EVERY);
const SITE = 'sample.sharepoint.com,11111111-1111-4111-8111-111111111111,22222222-2222-4222-8222-222222222222';

test('T-X17: a guest, somebody of another firm and a member whose firm is missing count as outside, on the card and on the page', async () => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.parse('2026-11-02T09:00:00Z') });
  const own = colleague('Sample First', { tenantId: TENANT });
  const members = [
    colleague('Sample Guest', { roles: ['guest'], email: 'guest@other.test' }),
    colleague('Sample Far', { tenantId: OTHER_FIRM, email: 'far@far.test' }),
    colleague('Sample Unknown', { tenantId: null, email: null }),
  ];
  const { microsoft, open, askPage, openPage, sent } = await connectedAnswers({}, regulated());
  microsoft.members = [[SELF, own, ...members]];
  const warning = '3 people outside your firm will get this: "Sample Far" (far.test), "Sample Guest" (other.test), "Sample Unknown" (firm not known)';
  const card = await open('chat');
  expect(card.text()).toContain(warning);
  expect(wordsOf(await openPage(pathIn(await askPage('chat', { text: 'other words' }))))).toContain(warning);
  // Each of them alone is enough.
  for (const member of members) {
    microsoft.members = [[SELF, own, member]];
    expect((await open('chat')).text()).toContain('1 person outside your firm will get this');
  }
  microsoft.members = [[SELF, own]];
  expect((await open('chat')).text()).not.toContain('outside');
  expect(sent()).toEqual([]);
});

test('T-X17: a SharePoint file for somebody outside goes as a copy with the warning, after one press on the card', async () => {
  quiet();
  const mail = await connectedCardFiles(regulated());
  mail.drive.linked = driveFile('linked.xlsx', { parentReference: { driveId: 'sample-library-id', driveType: 'documentLibrary', siteId: SITE } });
  mail.drive.sites.set(SITE, 'Sample Deals');
  const file = { attachments: [{ link: LINK }] };
  for (const as of ['copy', 'link']) {
    expect((await mail.prepare({ to: ['far@other.test'], attachments: [{ link: LINK, as }] })).isError, as).toBe(true);
  }
  const inside = await mail.open(await mail.prepare({ to: ['colleague@own.test'], ...file }));
  expect(inside.text()).not.toContain('A copy is leaving');
  const card = await mail.open(await mail.prepare({ to: ['far@other.test'], ...file }));
  expect(card.text()).toContain('linked.xlsx A copy is leaving the firm, from the SharePoint site "Sample Deals"');
  expect(card.text()).not.toMatch(/link to the file|View-only link/i);
  expect(mail.box.sent).toBeFalsy();
  await card.press('Send');
  expect(mail.box.sent).toBe(true);
  expect(mail.attached()).toEqual(['linked.xlsx']);
  // One approval by the person, and no code.
  expect(auditRows(mail.h).at(-1)).toMatchObject({ outcome: 'done', approval: 'card', confirmCodeUsed: false });
});

test('T-X17: cc, bcc, the signature and attachments come and go with the switch for email', async () => {
  const parts = ['attachments', 'bcc', 'cc', 'signature'];
  const partsOf = async (switches: readonly string[]) => {
    const { h, token, browser } = await connectedRegulated(switches);
    // Without the card's own tool, whose choice of a signature is there for every card.
    const tools = (await toolsFor(h, token, CARD)).filter(({ name }) => name !== 'cec_card_press');
    return {
      found: tools.map(({ name, inputSchema }) => [name, parts.filter((part) => part in inputSchema.properties)] as const).filter(([, has]) => has.length > 0),
      signaturePage: (await browser.get('/accounts/signature?alias=regulated')).status,
      names: tools.map(({ name }) => name),
    };
  };
  const on = await partsOf(EVERY);
  expect(on.found.find(([name]) => name === 'cec_send_mail')?.[1]).toEqual(parts);
  expect(on.found.map(([name]) => name).toSorted()).toEqual(['cec_draft_mail', 'cec_forward_mail', 'cec_reply_mail', 'cec_send_mail']);
  expect(on.signaturePage).toBe(200);

  const off = await partsOf(EVERY.filter((name) => name !== 'CEC_SEND_ENABLED'));
  expect(off.found).toEqual([]);
  expect(off.signaturePage).toBe(404);
  expect(off.names).toContain('cec_search_mail');
});

test('T-X17: no tool changes the end of a meeting that is running', async () => {
  quiet();
  // From 15:00 to 15:45 in New York, and it is 15:20 there.
  vi.useFakeTimers({ toFake: ['Date'], now: Date.parse('2037-03-11T19:20:00Z') });
  const time = (end: string) => ({ start: '2037-03-11T15:00', end: `2037-03-11T${end}`, time_zone: 'America/New_York' });
  const date = { type: 'occurrence', seriesMasterId: 'series' };
  for (const meeting of [ownMeeting(), ownMeeting(date)]) {
    const { change, changes } = await connectedOwn([meeting], regulated());
    for (const end of ['15:25', '16:30']) {
      const answer = await change(time(end));
      expect(answer.isError).toBe(true);
      expect(textOf(answer)).toMatch(/Nothing was done\.$/);
      expect(keyOf(answer)).toBe('no-key');
    }
    expect((await change({ end: '2037-03-11T16:30' })).isError).toBe(true);
    expect(changes()).toEqual([]);
  }
  const { save, changes } = await connectedOwn([ownEvent()], regulated());
  expect(await save({ event_id: 'a', ...time('16:30') })).toEqual({ isError: true, text: expect.stringMatching(/Nothing was done\.$/) });
  expect(changes()).toEqual([]);
});

test('T-X17: with the card on, one press takes the place of the preview and its code', async () => {
  quiet();
  const { h, token, press, prepare, scopes } = await connectedCardFiles(regulated());
  h.calls.length = 0;
  const prepared = await prepare();
  expect(textOf(prepared)).not.toContain('Confirm code');
  expect(scopes()).toEqual([]);
  // A code is no way around the card.
  const withCode = await callCard(h, token, 'cec_send_mail', { alias: 'work', to: ['a@sample.test'], subject: 'x', body: 'x', confirm_code: 'ABCD-1234' });
  expect(textOf(withCode)).toMatch(/takes no confirm_code.*Nothing was done/);
  expect((await press(keyOf(prepared), 'send')).isError).toBeUndefined();
  expect((await press(keyOf(prepared), 'send')).structuredContent).toMatchObject({ isRepeat: true });
  expect(auditRows(h).filter(({ outcome }) => outcome === 'done')).toMatchObject([{ approval: 'card' }]);
});
