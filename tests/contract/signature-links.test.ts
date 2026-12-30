import { afterEach, expect, test, vi } from 'vitest';
import { listAccounts } from '../browser.js';
import { filesOnlyConfig, ORIGIN, type Harness } from '../helpers.js';
import { newer, SENDING } from '../sample-box.js';
import { callCard, CARD, cardPage, connectedCard, connectedCardFiles, LARGE, openCard, textOf } from '../sample-card.js';
import { signaturesOf } from '../sample-formatted.js';
import { connectedMail } from '../sample-mail.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const pageOf = (alias: string) => `${ORIGIN}/accounts/signature?alias=${alias}`;
const DECIDING = ['Send', 'Save as draft', 'Discard'];
const AFTER_A_CHANGE = 'After a change, ask Claude for a new card.';
const HAS_NONE = 'This account has no signature';

test('T-K14: "Manage signatures" opens the page of the sending account, and the card can still send', async () => {
  for (const alias of ['work', 'personal']) {
    const mail = await connectedCardFiles();
    await mail.setReadOnly('personal', 'off');
    for (const each of ['work', 'personal']) await signaturesOf(mail.h, each).save('zzoffice words', 'Office');
    const card = await mail.open(await mail.prepare({ alias }));
    expect(card.signatureLinks()).toEqual(['Manage signatures']);
    expect(card.text()).toContain(AFTER_A_CHANGE);
    expect(card.text()).not.toContain(HAS_NONE);
    const before = [...card.called];
    await card.press('Manage signatures');
    await card.press('Manage signatures');
    expect(card.openedLinks).toEqual([pageOf(alias), pageOf(alias)]);
    // Nothing was asked of the connector, and Claude was told nothing.
    expect(card.called).toEqual(before);
    expect(card.told).toEqual([]);
    expect(card.deciding()).toEqual(DECIDING);
    await card.press('Send');
    expect(mail.box.sent).toBe(true);
    expect(card.text()).toMatch(/^Sent, /);
    // The card is used up, so there is nothing left to change for it.
    expect(card.signatureLinks()).toEqual([]);
    expect(card.text()).not.toContain(AFTER_A_CHANGE);
  }
});

test('T-K14: an account without any signature has "Add a signature", which is not None on an account that has some', async () => {
  const mail = await connectedCardFiles();
  for (const prepare of [mail.prepare, mail.prepareReply, mail.prepareForward]) {
    const card = await mail.open(await prepare());
    expect(card.text()).toContain(HAS_NONE);
    expect(card.text()).toContain(AFTER_A_CHANGE);
    expect(card.text()).not.toContain('None');
    expect(card.signatureLinks()).toEqual(['Add a signature']);
    await card.press('Add a signature');
    expect(card.openedLinks).toEqual([pageOf('work')]);
    expect(card.deciding()).toEqual(DECIDING);
  }
  await signaturesOf(mail.h).save('zzoffice words', 'Office');
  for (const prepared of [await mail.prepare({ signature: 'none' }), await mail.prepareReply()]) {
    const card = await mail.open(prepared);
    expect(card.text()).toContain('None (in use)');
    expect(card.text()).not.toContain(HAS_NONE);
    expect(card.signatureLinks()).toEqual(['Manage signatures']);
  }
});

test('T-K14: the link is there after another choice too, and the card says when the app did not open it', async () => {
  const mail = await connectedCardFiles();
  await signaturesOf(mail.h).save('zzoffice words', 'Office');
  const card = await mail.open(await mail.prepare());
  await card.press('None');
  expect(card.signatureLinks()).toEqual(['Manage signatures']);
  card.refuseLinks();
  await card.press('Manage signatures');
  expect(card.text()).toContain('The app did not open it.');
  expect(card.text()).toContain(AFTER_A_CHANGE);
  expect(card.deciding()).toEqual(DECIDING);
  await card.press('Discard');
  expect(card.text()).toMatch(/^Discarded, /);
});

test('T-K14: a card that can only be saved as a draft any more has no link, and still says that there is no signature', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const mail = await connectedCardFiles();
  mail.drive.atCreateLink = () => Response.json({ error: { code: 'accessDenied' } }, { status: 403 });
  const card = await mail.open(await mail.prepare({ attachments: [LARGE], share_large_files: true }));
  expect(card.signatureLinks()).toEqual(['Add a signature']);
  await card.press('Send');
  expect(card.deciding()).toEqual(['Save as draft', 'Discard']);
  expect(card.text()).toContain(HAS_NONE);
  expect(card.signatureLinks()).toEqual([]);
});

test('T-K14: an invite and a Teams message have no signature, and so no link', async () => {
  for (const { kind, tool, args, connect } of SENDING.filter((each) => each.tool !== 'cec_send_mail')) {
    const { h, token } = await connect({ sendEnabled: true, approvalBoxEnabled: true, approvalCardEnabled: true });
    const card = await openCard(await cardPage(h, token), await callCard(h, token, tool, args), (name, given) => callCard(h, token, name, given));
    expect(card.deciding(), kind).toEqual(['Send', 'Discard']);
    expect(card.signatureLinks(), kind).toEqual([]);
    expect(card.text(), kind).not.toMatch(/signature/i);
  }
});

interface Connected {
  h: Harness;
  token: string;
}
/** What a client gets that cannot show the card, and one that can. */
const listsOf = async ({ h, token }: Connected) => [await listAccounts(h, token), textOf(await callCard(h, token, 'cec_list_accounts', {}))];
const lineOf = (listed: string, alias: string) => listed.split('\n').find((line) => line.startsWith(`${alias} · `)) ?? 'no line';
async function descriptionsOf({ h, token }: Connected) {
  const of = async (capabilities: object) => {
    const answer = await newer(h, 'tools/list', {}, token, capabilities);
    const { tools } = ((await answer.json()) as { result: { tools: { name: string; description: string }[] } }).result;
    return tools.find(({ name }) => name === 'cec_list_accounts')?.description ?? 'not listed';
  };
  return [await of({}), await of(CARD)];
}

test('T-K14: cec_list_accounts gives the address of the signature page of each account that can send, and says when to use it', async () => {
  const mail = await connectedCard();
  for (const listed of await listsOf(mail)) {
    for (const alias of ['work', 'personal']) expect(lineOf(listed, alias).split(' · ').at(-1)).toBe(`signature page: ${pageOf(alias)}`);
  }
  for (const description of await descriptionsOf(mail)) {
    expect(description).toMatch(/signature page.*when they want to change a signature or open the settings/);
  }
});

test('T-K14: there is no such address for an account for files alone, and none at all with sending off', async () => {
  const mail = await connectedCard({ config: filesOnlyConfig() });
  for (const listed of await listsOf(mail)) {
    expect(lineOf(listed, 'work')).toContain(pageOf('work'));
    expect(lineOf(listed, 'personal')).toMatch(/ · OneDrive files only$/);
    expect(listed).not.toContain(pageOf('personal'));
  }
  const off = await connectedMail({ sendEnabled: false, invitesEnabled: true, approvalBoxEnabled: true, approvalCardEnabled: true });
  for (const said of [...(await listsOf(off)), ...(await descriptionsOf(off))]) {
    expect(said).not.toMatch(/signature page|accounts\/signature/);
  }
});
