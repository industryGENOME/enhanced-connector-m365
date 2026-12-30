import { afterEach, expect, test, vi } from 'vitest';
import { config } from '../helpers.js';
import { changesAt, newer } from '../sample-box.js';
import { callCard, CARD, keyOf } from '../sample-card.js';
import { driveFile, MB, pageOfFile } from '../sample-files.js';
import { signaturesOf } from '../sample-formatted.js';
import { auditRows } from '../sample-tools.js';
import { BY_CLAUDE, COPY, INSIDE, LIBRARY, LINKED, OF_EMAIL, ONE_DRIVE, OWN_LINK, SHARED, withLinked } from '../sample-ways.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const PAGE = pageOfFile('linked.xlsx');
const DECIDING = ['Send', 'Save as draft', 'Discard'];
const TO_INSIDE = { to: [INSIDE], attachments: [LINKED] };

// A forward has the button for the earlier message too.
for (const [kind, more] of [['prepare', []], ['prepareForward', ['Show']]] as const) {
  test(`T-J33: ${kind}: a switch draws the card anew, and the file goes the way last shown`, async () => {
    for (const [labels, isLink, button] of [
      [[], true, 'Send'],
      [[COPY], false, 'Send'],
      [[COPY, `${OWN_LINK} (recommended)`], true, 'Send'],
      [[COPY], false, 'Save as draft'],
      [[], true, 'Save as draft'],
    ] as const) {
      const mail = await withLinked(LIBRARY);
      const card = await mail.open(await mail[kind](TO_INSIDE));
      expect(card.live()).toEqual([COPY, 'Open', ...more, ...DECIDING]);
      for (const label of labels) await card.press(label);
      expect(card.text()).toContain(isLink ? `${OWN_LINK} (in use, recommended)` : `${COPY} (in use)`);
      expect(card.text().includes(PAGE)).toBe(isLink);
      // A choice is no outcome, and nothing was done for it at Microsoft.
      expect(card.told).toEqual([]);
      expect(changesAt(mail.h)).toEqual([]);
      await card.press(button);
      expect(mail.box.sent).toBe(button === 'Send');
      expect(mail.attached().includes('linked.xlsx')).toBe(!isLink);
      expect((mail.box.draft?.body.content ?? '').includes(PAGE)).toBe(isLink);
      expect(card.live()).toEqual(['Open', ...more]);
    }
  });
}

test('T-J33: the earlier value sends nothing, and the new one is only for the card', async () => {
  const mail = await withLinked(LIBRARY);
  const first = keyOf(await mail.prepare(TO_INSIDE));
  const switched = await mail.switchTo(first, 'copy');
  const second = keyOf(switched);
  expect(switched.isError).toBeUndefined();
  expect(second).toMatch(/^[\w-]{43}$/);
  expect(second).not.toBe(first);
  expect(JSON.stringify([switched.content, switched.structuredContent])).not.toContain(second);
  for (const button of ['send', 'draft', 'discard']) {
    expect(await mail.press(first, button)).toMatchObject({ isError: true, structuredContent: { card: { title: 'Drawn anew', buttons: [] } } });
  }
  expect((await mail.switchTo(first, 'link')).isError).toBe(true);
  expect(changesAt(mail.h)).toEqual([]);
  expect((await mail.press(second, 'send')).structuredContent?.card).toMatchObject({ title: 'Sent' });
  expect(mail.attached()).toEqual(['linked.xlsx']);
  const asked = auditRows(mail.h).filter(({ tool, outcome }) => tool === 'cec_card_press' && outcome === 'asked');
  expect(asked).toMatchObject([{ alias: 'work', approval: 'none', itemIds: [] }]);
});

test('T-J33: a way that is not possible is not offered, and asking for it leaves the card as it was', async () => {
  const mail = await withLinked(undefined);
  const card = keyOf(await mail.prepare({ attachments: [LINKED, OF_EMAIL, BY_CLAUDE] }));
  for (const [as, entry] of [
    ['link', 1],
    ['link', 2],
    ['link', 3],
    ['copy', 2],
    ['copy', 4],
    ['copy', 0],
    ['copy', '1'],
    ['other', 1],
    [undefined, 1],
  ] as const) {
    const wrong = await mail.switchTo(card, as, entry);
    expect(wrong.isError, `${as} ${entry}`).toBe(true);
    expect(keyOf(wrong)).toBe('no-key');
  }
  expect((await mail.switchTo(card, 'link')).structuredContent?.card?.detail).toMatch(/way of the file was not changed.*does not say where/s);
  expect((await mail.press(card, 'send')).structuredContent?.card).toMatchObject({ title: 'Sent' });
  expect(mail.attached()).toEqual(['linked.xlsx', 'contract.pdf', 'note.txt']);
});

test('T-J33: a copy is offered only where it fits, and never where another file would become a sharing link for it', async () => {
  const mail = await withLinked(LIBRARY, { size: 20 * MB });
  const inOneDrive = (size: number) => [driveFile('own.zip', { size, parentReference: ONE_DRIVE })];
  const args = { to: [INSIDE], attachments: [LINKED, { work_area: 'own.zip' }] };
  mail.drive.items = inOneDrive(10 * MB);
  const large = await mail.open(await mail.prepare({ ...args, share_large_files: true }));
  // It would itself go as the sharing link, and the card says that.
  expect(large.live()).toEqual([SHARED, 'Open', OWN_LINK, 'Open', ...DECIDING]);
  mail.drive.items = inOneDrive(24 * MB);
  const other = await mail.open(await mail.prepare({ ...args, share_large_files: true }));
  expect(other.live()).toEqual(['Open', OWN_LINK, 'Open', ...DECIDING]);

  mail.drive.items = inOneDrive(10 * MB);
  const card = await mail.open(await mail.prepare(args));
  expect(card.live()).toEqual(['Open', OWN_LINK, 'Open', ...DECIDING]);
  expect(card.text()).toContain('cannot go as a copy');
  // With the smaller one as a link too, the larger one fits as a copy.
  await card.press(OWN_LINK);
  await card.press(COPY);
  expect(card.text().split(`${COPY} (in use)`)).toHaveLength(2);
  expect(card.text()).toContain('linked.xlsx');
  expect(card.text()).not.toContain(PAGE);
  expect(card.text()).toContain(pageOfFile('own.zip'));
});

test('T-J33: a switch keeps the signature that was chosen, and a choice of signature keeps the switch', async () => {
  const mail = await withLinked(LIBRARY);
  const signatures = signaturesOf(mail.h);
  await signatures.save('zzoffice words', 'Office');
  await signatures.save('zzevent words', 'Event');
  const card = await mail.open(await mail.prepare(TO_INSIDE));
  await card.press('Event');
  await card.press(COPY);
  await card.press('None');
  expect(card.text()).toContain('None (in use)');
  expect(card.text()).toContain(`${COPY} (in use)`);
  await card.press('Event');
  await card.press('Send');
  expect(mail.attached()).toEqual(['linked.xlsx']);
  expect(mail.box.draft?.body.content).toContain('zzevent');
});

test('T-J33: on the regulated copy there is no choice and no link, and every file goes as a copy', async () => {
  const regulated = { ...config, copyLabel: 'Regulated copy', warnsOfCopies: true };
  const mail = await withLinked(LIBRARY, {}, { config: regulated, sharingLinksEnabled: false });
  const prepared = await mail.prepare(TO_INSIDE);
  const card = await mail.open(prepared);
  expect(card.live()).toEqual(['Open', ...DECIDING]);
  expect(card.text()).not.toMatch(/Recommended|link to the file/i);
  expect((await mail.switchTo(keyOf(prepared), 'link')).isError).toBe(true);
  await card.press('Send');
  expect(mail.box.sent).toBe(true);
  expect(mail.attached()).toEqual(['linked.xlsx']);
  expect((await mail.prepare({ to: [INSIDE], attachments: [{ ...LINKED, as: 'link' }] })).isError).toBe(true);
  expect(await taking(mail, CARD)).toEqual([]);
  // A draft too.
  await callCard(mail.h, mail.token, 'cec_draft_mail', { alias: 'work', kind: 'new', subject: 'x', body: 'x', ...TO_INSIDE });
  expect(mail.attached()).toEqual(['linked.xlsx']);
  expect(mail.box.draft?.body.content).not.toContain(PAGE);
});

/** The tools whose list for this client has the argument that says how a file goes. */
async function taking({ h, token }: Awaited<ReturnType<typeof withLinked>>, capabilities: object) {
  const answer = await newer(h, 'tools/list', {}, token, capabilities);
  const { result } = (await answer.json()) as {
    result: { tools: { name: string; inputSchema: { properties: { attachments?: { items: { properties: object } } } } }[] };
  };
  const has = result.tools.filter(({ inputSchema }) => 'as' in (inputSchema.properties.attachments?.items.properties ?? {}));
  return has.map(({ name }) => name).toSorted();
}

test('T-J33: only a client that can show the card is told of the argument, and everyone of that for drafts', async () => {
  const mail = await withLinked(LIBRARY);
  expect(await taking(mail, CARD)).toEqual(['cec_draft_mail', 'cec_forward_mail', 'cec_reply_mail', 'cec_send_mail']);
  expect(await taking(mail, {})).toEqual(['cec_draft_mail']);
});
