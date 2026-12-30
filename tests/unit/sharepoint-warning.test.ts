import { afterEach, expect, test, vi } from 'vitest';
import type { Config } from '../../src/config.js';
import { readConfig } from '../../src/settings.js';
import { config, type HarnessOptions } from '../helpers.js';
import { connectedCardFiles } from '../sample-card.js';
import { connectedFiles, driveFile, LINK, type Item } from '../sample-files.js';
import { file, original, ORIGINAL_ID } from '../sample-reply.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const SITE = 'sample.sharepoint.com,11111111-1111-4111-8111-111111111111,22222222-2222-4222-8222-222222222222';
const LIBRARY = { driveId: 'sample-library-id', driveType: 'documentLibrary', siteId: SITE };
const INSIDE = 'colleague@own.test';
const OUTSIDE = 'far@other.test';
const WARNING = 'A copy is leaving the firm';
const FILE = { attachments: [{ link: LINK }] };
/** The setting and the label of the regulated copy, on the sample accounts. */
const REGULATED: Config = { ...config, copyLabel: 'Regulated copy', warnsOfCopies: true };

/** The card, and one file that Microsoft says is kept there. */
async function withFileIn(parentReference: Item | undefined, options: HarnessOptions = {}) {
  const message = original({ attachments: [file('contract.pdf', 5000)] });
  const mail = await connectedCardFiles({ config: REGULATED, sharingLinksEnabled: false, message, ...options });
  mail.drive.linked = driveFile('linked.xlsx', { parentReference });
  mail.drive.sites.set(SITE, 'Sample Deals');
  const askedForSite = () => mail.h.calls.some(({ url, body }) => url.includes('/sites/') || body.includes('Sites.Read'));
  return { ...mail, askedForSite };
}

test('T-J34: a SharePoint file with one person outside in To, Cc or Bcc carries the warning with the site, and can be sent', async () => {
  for (const people of [{ to: [INSIDE, OUTSIDE] }, { to: [INSIDE], cc: [OUTSIDE] }, { to: [INSIDE], bcc: [OUTSIDE] }]) {
    const mail = await withFileIn(LIBRARY);
    const card = await mail.open(await mail.prepare({ ...people, ...FILE }));
    expect(card.text()).toContain(`linked.xlsx ${WARNING}, from the SharePoint site "Sample Deals"`);
    expect(mail.scopes()).toContain('Sites.Read.All');
    await card.press('Send');
    expect(mail.box.sent).toBe(true);
    expect(mail.attached()).toEqual(['linked.xlsx']);
  }
});

test('T-J34: a reply and a forward carry it too, for the SharePoint file alone', async () => {
  for (const kind of ['prepareReply', 'prepareForward'] as const) {
    const mail = await withFileIn(LIBRARY);
    const card = await mail.open(await mail[kind]({ attachments: [{ link: LINK }, { name: 'a.txt', text: 'x' }] }));
    expect(card.text().split(WARNING)).toHaveLength(2);
    await card.press('Send');
    expect(mail.box.sent).toBe(true);
  }
});

test('T-J34: no warning with everyone inside, for a file in OneDrive, from an email or written by Claude, and no site is asked for', async () => {
  const others = { attachments: [{ name: 'a.txt', text: 'x' }, { message_id: ORIGINAL_ID, name: 'contract.pdf' }] };
  for (const [place, args] of [
    [LIBRARY, { to: [INSIDE], ...FILE }],
    [{ driveId: 'sample-drive-id', driveType: 'business', siteId: SITE }, { to: [OUTSIDE], ...FILE }],
    [{ driveId: 'sample-drive-id', driveType: 'personal' }, { to: [OUTSIDE], ...FILE }],
    [LIBRARY, { to: [OUTSIDE], ...others }],
  ] as const) {
    const mail = await withFileIn(place);
    const card = await mail.open(await mail.prepare(args));
    expect(card.text()).toContain(`Files (${args.attachments.length})`);
    expect(card.text()).not.toContain('A copy is leaving');
    expect(mail.askedForSite()).toBe(false);
  }
});

test('T-J34: without a readable name or place the warning stays, without a name', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const renewal: HarnessOptions['renewal'] = ({ body }) =>
    body.includes('Sites.Read') ? Response.json({ error: 'invalid_scope' }, { status: 400 }) : undefined;
  for (const [place, name, options] of [
    [{ ...LIBRARY, siteId: 'another-site' }, 'x', {}],
    [{ ...LIBRARY, siteId: undefined }, 'x', {}],
    [LIBRARY, '', {}],
    [LIBRARY, 7, {}],
    [LIBRARY, 'x', { renewal }],
    [{ driveId: 'sample-library-id' }, 'x', {}],
    [{ driveId: 'sample-library-id', driveType: 'something new' }, 'x', {}],
    [undefined, 'x', {}],
  ] as const) {
    const mail = await withFileIn(place, options);
    mail.drive.sites.set(SITE, name);
    const card = await mail.open(await mail.prepare({ to: [OUTSIDE], ...FILE }));
    expect(card.text(), JSON.stringify(place)).toContain(WARNING);
    expect(card.text()).not.toContain('SharePoint site');
    await card.press('Send');
    expect(mail.box.sent).toBe(true);
  }
});

test("T-J34: the site's name is text, and page code in it does not run", async () => {
  const mail = await withFileIn(LIBRARY);
  mail.drive.sites.set(SITE, '<img src=x onerror=alert(1)>\u202e');
  const card = await mail.open(await mail.prepare({ to: [OUTSIDE], ...FILE }));
  expect(card.text()).toContain('"<img src=x onerror=alert(1)>[U+202E]"');
  expect(card.main.all('img')).toEqual([]);
});

test('T-J34: on the standard copy, and on the regulated copy as it is today, there is no warning and nothing new is asked of Microsoft', async () => {
  const work = await withFileIn(LIBRARY, { config });
  const card = await work.open(await work.prepare({ to: [OUTSIDE], ...FILE }));
  expect(card.text()).not.toContain('A copy is leaving');
  expect(work.askedForSite()).toBe(false);

  // Without the card, which that copy refuses until its final release.
  const { drive, sendFiles, h } = await connectedFiles({ config: REGULATED });
  drive.linked = driveFile('linked.xlsx', { parentReference: LIBRARY });
  expect(JSON.stringify(await sendFiles(FILE.attachments, undefined, { to: [OUTSIDE] }))).not.toContain('leaving');
  expect(h.calls.filter(({ url, body }) => url.includes('/sites/') || body.includes('Sites.Read'))).toEqual([]);

  const base = { CEC_ORIGIN: 'https://cec.sample.test' };
  const regulated = readConfig({ ...base, CEC_COPY: 'regulated', CEC_REGULATED_TENANT_ID: 'x', CEC_REGULATED_CLIENT_ID: 'x' });
  const own = readConfig({ ...base, CEC_WORK_TENANT_ID: 'x', CEC_WORK_CLIENT_ID: 'x', CEC_PERSONAL_CLIENT_ID: 'x', CEC_PERSONAL_OBJECT_ID: 'x' });
  expect([regulated.warnsOfCopies, own.warnsOfCopies]).toEqual([true, false]);
});
