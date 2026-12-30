import { afterEach, expect, test, vi } from 'vitest';
import type { OutboundCall } from '../helpers.js';
import { callCard, keyOf, textOf } from '../sample-card.js';
import { connectedBoxes, idsOf, mailIn, mails, sampleFolders, type SampleBox, type SampleFolder } from '../sample-mailbox.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const moveOf = (id: string, destinationId = 'f-customers') => ({ what: `POST /me/messages/${id}/move`, body: { destinationId } });
const isMove = ({ method, url }: OutboundCall) => method === 'POST' && url.endsWith('/move');
const KEY = /^[\w-]{43}$/;

test('T-M13: up to 10 emails go into the folder at once, without a card, and the answer gives the ID after the move', async () => {
  for (const givesNewIds of [false, true]) {
    const { h, file, changes, box } = await connectedBoxes({ messages: mails(10), givesNewIds });
    const ids = idsOf(box.messages);
    const { text, isError } = await file();
    expect(isError, text).toBe(false);
    expect(changes()).toEqual(ids.map((id) => moveOf(id)));
    const isNew = givesNewIds ? ' Some have another message ID now: use the new ones, or search for the emails again.' : '';
    expect(ownPart(text)).toBe(`From: owner@sample.test (work)\nMoved 10 emails into the folder in the mailbox of "work".${isNew}`);
    expect(wrapped(text)).toContain('To the folder: Posteingang > Customers');
    // The one that Microsoft gave after the move.
    expect([...wrapped(text).matchAll(/Message ID: (.*)/g)].map(([, id]) => id)).toEqual(idsOf(box.messages));
    const { itemIds, ...row } = auditRows(h).at(-1) ?? {};
    expect(row).toMatchObject({ tool: 'cec_file_mail', outcome: 'done', approval: 'none' });
    expect(new Set(itemIds as string[])).toEqual(new Set([...ids, ...idsOf(box.messages), 'f-customers']));
    expect(JSON.stringify(auditRows(h))).not.toMatch(/subject|Customers|sender/);
  }
});

test('T-M13: mail goes only into a folder that is there, and never into the five fixed ones or below them, whatever they are called', async () => {
  const { h, file, fileMany, changes, box } = await connectedBoxes({ messages: mails(11) });
  const ids = idsOf(box.messages);
  const isFixed = /never moves mail into Deleted Items, Junk, Drafts, Sent Items or Outbox/;
  const isNoMailFolder = /not one of the mail folders/;
  for (const [folder_id, why] of [
    ['f-deleted', isFixed],
    ['f-deleted-2', isFixed],
    ['f-junk', isFixed],
    ['f-junk-2', isFixed],
    ['f-drafts', isFixed],
    ['f-drafts-2', isFixed],
    ['f-sent', isFixed],
    ['f-sent-2', isFixed],
    ['f-outbox', isFixed],
    // Microsoft takes its own names in place of an ID, and so they are looked up like one.
    ['deleteditems', isFixed],
    ['f-unknown', /no folder with this ID/],
    ['f-root', isNoMailFolder],
    ['f-purges', isNoMailFolder],
    ['f-hidden', isNoMailFolder],
  ] as const) {
    const many = await fileMany({ folder_id });
    const answers = [await file({ message_ids: ids.slice(0, 2), folder_id }), { text: textOf(many), isError: many.isError }];
    for (const { text, isError } of answers) {
      expect(isError, folder_id).toBe(true);
      expect(text, folder_id).toMatch(why);
      expect(text).toMatch(/Nothing was done\.$/);
    }
    expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'refused-input' });
  }
  expect(changes()).toEqual([]);
  // One that only has the name of a fixed one is as good as any other.
  expect((await file({ message_ids: ids.slice(0, 1), folder_id: 'f-like' })).isError).toBe(false);
  expect(changes()).toEqual([moveOf('m-1', 'f-like')]);
});

test('T-M13: nothing is moved out of Drafts, Sent Items, Outbox or below them, and one such email stops all of them', async () => {
  for (const [from, isTaken] of [
    ['f-drafts', false],
    ['f-drafts-2', false],
    ['f-sent', false],
    ['f-sent-2', false],
    ['f-outbox', false],
    ['f-purges', false],
    ['f-unknown', false],
    // It is there already.
    ['f-customers', false],
    // Out of these two is back into sight.
    ['f-deleted', true],
    ['f-junk-2', true],
    ['f-offers', true],
  ] as const) {
    const others = mails(9).map((each, index) => ({ ...each, id: `n-${index}` }));
    const { file, fileMany, changes } = await connectedBoxes({ messages: [mailIn('m-1'), mailIn('m-2', from), ...others] });
    const { text, isError } = await file({ message_ids: ['m-1', 'm-2'] });
    expect(isError, `${from}: ${text}`).toBe(!isTaken);
    if (isTaken) continue;
    expect(text).toMatch(/^Entry 2 of "message_ids" .*Nothing was done\.$/s);
    expect(textOf(await fileMany())).toBe(text);
    expect(changes(), from).toEqual([]);
  }
  const { file, changes } = await connectedBoxes();
  expect((await file({ message_ids: ['m-1', 'gone'] })).text).toMatch(/^Entry 2 of "message_ids" is not in the mailbox.*Nothing was done\.$/s);
  expect(changes()).toEqual([]);
});

test('T-M13: 11 emails need the card, 51 are refused, and each tool names the other', async () => {
  const { h, file, fileMany } = await connectedBoxes({ messages: mails(51) });
  const first = (count: number) => ({ message_ids: idsOf(mails(count)) });
  expect((await file(first(11))).text).toMatch(/at most 10 emails.*cec_file_many_mails, where the person approves.*Nothing was done\.$/s);
  expect(textOf(await fileMany(first(10)))).toMatch(/11 to 50 emails.*cec_file_mail.*Nothing was done\.$/s);
  for (const text of [(await file(first(51))).text, textOf(await fileMany(first(51)))]) {
    expect(text).toMatch(/at most 50 emails.*Nothing was done\.$/s);
  }
  expect(h.calls).toEqual([]);
  for (const count of [11, 50]) expect(keyOf(await fileMany(first(count))), String(count)).toMatch(KEY);
});

test('T-M13: what is no list of IDs is refused before Microsoft is asked, without repeating it', async () => {
  const { h, file } = await connectedBoxes();
  for (const args of [
    { message_ids: undefined },
    { message_ids: 'zz' },
    { message_ids: [] },
    { message_ids: ['m-1', '../zz'] },
    { message_ids: ['zz', 'zz'] },
    { folder_id: undefined },
    { folder_id: 'Customers zz' },
    { folder_id: '../../messages' },
    { folder: 'zz' },
    { delete: true },
  ]) {
    const { text, isError } = await file(args);
    expect(isError, JSON.stringify(args)).toBe(true);
    expect(text).toMatch(/Nothing was done\.$/);
    expect(text).not.toMatch(/zz/);
  }
  expect(h.calls).toEqual([]);
});

test('T-M13: the card shows the folder and each email, and only the press moves them', async () => {
  const messages = [mailIn('m-0', 'f-junk', { subject: 'first offer', receivedDateTime: '2037-03-11T19:05:00Z' }), ...mails(23)];
  const { h, fileMany, open, changes } = await connectedBoxes({ messages });
  const prepared = await fileMany();
  expect(textOf(prepared)).toMatch(/A card is waiting.*Nothing was done yet/s);
  expect(textOf(prepared)).not.toMatch(/offer|subject|Customers/);
  const card = await open(prepared);
  expect(card.text()).toMatch(/^Move these 24 emails\?/);
  expect(card.text()).toMatch(/From\s*owner@sample\.test \(work\)/);
  expect(card.text()).toMatch(/Folder\s*"Posteingang > Customers"/);
  expect(card.text()).toMatch(/Email 1\s*"first offer", from "Sample Sender 1 <sender1@sample\.test>", Wed, Mar 11, 2037, 7:05\sPM UTC/);
  expect(card.text()).toMatch(/Email 24\s*"sample subject m-23"/);
  expect(card.live()).toEqual(['Move', "Don't"]);
  expect(changes()).toEqual([]);
  await card.press('Move');
  expect(changes()).toEqual(['m-0', ...idsOf(mails(23))].map((id) => moveOf(id)));
  expect(card.text()).toMatch(/^24 emails moved, /);
  expect(card.told).toEqual([expect.stringMatching(/^The person pressed Move on the card\. Moved 24 emails/)]);
  expect(card.told[0]).not.toMatch(/offer|Customers/);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_card_press', outcome: 'done', approval: 'card' });
  // Opened again later, it still says how many.
  expect((await open(prepared)).text()).toMatch(/^24 emails moved, /);
});

test("T-M13: Don't moves nothing, and neither does a press after something changed", async () => {
  const first = await connectedBoxes({ messages: mails(11) });
  const kept = await first.open(await first.fileMany());
  await kept.press("Don't");
  expect(kept.text()).toMatch(/^Nothing was changed, /);
  expect(first.changes()).toEqual([]);

  const inFolder = (id: string) => (box: SampleBox) => void Object.assign(box.messages[3] ?? {}, { parentFolderId: id });
  const withFolder = (fields: object) => (box: SampleBox) => void Object.assign(box.folders.find(({ id }) => id === 'f-customers') ?? {}, fields);
  for (const [name, change] of [
    ['an email is elsewhere', inFolder('f-like')],
    ['an email is in Drafts', inFolder('f-drafts')],
    ['the folder has another name', withFolder({ displayName: 'Other' })],
    ['the folder was deleted', withFolder({ parentFolderId: 'f-deleted' })],
  ] as const) {
    const { box, fileMany, open, changes } = await connectedBoxes({ messages: mails(11) });
    const card = await open(await fileMany());
    change(box);
    await card.press('Move');
    expect(card.text(), name).toMatch(/^Nothing was changed, /);
    expect(changes(), name).toEqual([]);
  }
});

test('T-M13: it ends at the first that fails, says which were moved, and tries nothing again but a move that Microsoft was too busy for', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const failing = (status: number, path = '/move') => ({
    graph: (call: OutboundCall) => (isMove(call) && call.url.endsWith(path) ? new Response(null, { status, headers: { 'retry-after': '0' } }) : undefined),
  });
  for (const [status, why, isCertain] of [
    [403, 'Microsoft refused it', true],
    [429, 'Microsoft was busy', true],
    [503, 'Microsoft did not say whether it was done', false],
  ] as const) {
    const { h, file, changes } = await connectedBoxes({ messages: mails(5) }, failing(status, '/m-3/move'));
    const { text, isError } = await file();
    expect(isError).toBe(true);
    expect(changes()).toHaveLength(status === 429 ? 4 : 3);
    const own = ownPart(text) ?? '';
    expect(own).toContain(`2 of 5 emails are moved. It ended at the next one: ${why}.`);
    expect(own).toContain('Nothing is tried again by itself.');
    expect(own.includes('Look at the mail folders')).toBe(!isCertain);
    expect([...wrapped(text).matchAll(/State: (.*)/g)].map(([, state]) => state)).toEqual(['moved', 'moved', why, 'not begun', 'not begun']);
    expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'failed' });
  }
  // The very first one: then it is certain that nothing was moved.
  const { fileMany, open, changes } = await connectedBoxes({ messages: mails(11) }, failing(403));
  const card = await open(await fileMany());
  await card.press('Move');
  expect(card.text()).toMatch(/^Nothing was changed, .*0 of 11 emails are moved/s);
  expect(changes()).toHaveLength(1);
  // And in the middle, on the card: the person is told which.
  const half = await connectedBoxes({ messages: mails(11), givesNewIds: true }, failing(403, '/m-3/move'));
  const cut = await half.open(await half.fileMany());
  await cut.press('Move');
  expect(cut.text()).toMatch(/^Not finished, .*2 of 11 emails are moved.*sample subject m-1/s);
  expect(cut.told[0]).not.toMatch(/sample subject/);
  expect(auditRows(half.h).at(-1)?.itemIds).toEqual(expect.arrayContaining(['m-1', 'm-1-new', 'm-2-new', 'm-11']));
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/subject|sender|Customers/);
});

test('T-M13: a move that Microsoft accepts without an ID is told as moved, with the ID as not given', async () => {
  const { file, changes } = await connectedBoxes({}, { graph: (call) => (isMove(call) ? Response.json({}, { status: 201 }) : undefined) });
  const { text, isError } = await file();
  expect(isError, text).toBe(false);
  expect(changes()).toHaveLength(3);
  expect(wrapped(text).match(/Message ID: not given/g)).toHaveLength(3);
});

test('T-M13: where Microsoft does not say which folders are the fixed ones, or gives an email or folder without a place, nothing is moved', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const answering = (name: string, status: number) => ({
    graph: ({ url }: OutboundCall) => (url.includes(`/mailFolders/${name}?`) ? new Response(null, { status }) : undefined),
  });
  const inboxIn = (parentFolderId: unknown) => ({
    folders: sampleFolders().map((each) => (each.id === 'f-inbox' ? ({ ...each, parentFolderId } as SampleFolder) : each)),
  });
  const cases: [Partial<SampleBox>, Parameters<typeof connectedBoxes>[1]][] = [
    [{ messages: [mailIn('m-1', undefined, { parentFolderId: undefined })] }, {}],
    [inboxIn(undefined), {}],
    // A ring, which has no end.
    [inboxIn('f-customers'), {}],
  ];
  for (const name of ['deleteditems', 'junkemail', 'drafts', 'sentitems', 'outbox', 'msgfolderroot']) {
    for (const status of [404, 503]) cases.push([{}, answering(name, status)]);
  }
  for (const [box, options] of cases) {
    const { file, changes } = await connectedBoxes(box, options);
    const { text, isError } = await file();
    expect(isError, text).toBe(true);
    expect(text).toMatch(/Nothing was done\.$/);
    expect(changes()).toEqual([]);
  }
});

test('M6-1: the folders are listed with those inside them, by place, with their numbers and IDs, and nothing is changed', async () => {
  const { h, folders, changes } = await connectedBoxes({}, { perPage: 2 });
  const { text, isError } = await folders();
  expect(isError, text).toBe(false);
  expect(ownPart(text)).toBe('13 folders in the mailbox of "work".');
  expect(wrapped(text).split('\n\n').slice(0, 4)).toEqual([
    '1. Posteingang\nEmails: 4, unread: 1\nFolder ID: f-inbox',
    '2. Customers\nInside: Posteingang\nEmails: 4, unread: 1\nFolder ID: f-customers',
    '3. Offers\nInside: Posteingang > Customers\nEmails: 4, unread: 1\nFolder ID: f-offers',
    '4. Deleted Items\nInside: Posteingang\nEmails: 4, unread: 1\nFolder ID: f-like',
  ]);
  expect(text).not.toMatch(/Hidden one|Purges/);
  expect(changes()).toEqual([]);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_list_mail_folders', outcome: 'done' });
  expect(JSON.stringify(auditRows(h))).not.toMatch(/Posteingang|Customers/);
});

test('M6-1: a long list comes in parts, one that is too long says so, and a number that is not given is told as not known', async () => {
  const more = Array.from({ length: 150 }, (_, i): SampleFolder => ({ id: `x-${i}`, displayName: `X ${i}`, parentFolderId: 'f-inbox' }));
  const many = [...sampleFolders().slice(0, 2), ...more];
  const { folders } = await connectedBoxes({ folders: many });
  const first = await folders();
  expect(ownPart(first.text)).toBe('100 folders in the mailbox of "work". There are more than these: call again with part 2 for the next.');
  expect(wrapped(first.text)).toContain('Emails: not known, unread: not known');
  const second = await folders({ part: 2 });
  expect(ownPart(second.text)).toBe('51 folders in the mailbox of "work".');
  expect(wrapped(second.text)).toMatch(/^101\. X 99\n/);
  expect((await folders({ part: 3 })).text).toBe('There is no such part. Nothing was done.');
  for (const args of [{ part: 0 }, { part: 'zz' }, { folder: 'zz' }]) expect((await folders(args)).text).toMatch(/^[^z]*Nothing was done\.$/);
  // Microsoft has more pages than are looked through.
  const { folders: endless } = await connectedBoxes({ folders: many }, { perPage: 1 });
  expect(ownPart((await endless()).text)).toMatch(/some may be missing/);
});

test('M6-1: the new tools are not there without their own switch, and a personal account is refused', async () => {
  const off = await connectedBoxes({}, { mailboxEnabled: false, calendarEnabled: true });
  const { h, token, setReadOnly } = await connectedBoxes();
  await setReadOnly('personal', 'off');
  for (const name of ['cec_list_mail_folders', 'cec_file_mail', 'cec_file_many_mails', 'cec_out_of_office']) {
    await expect(callCard(off.h, off.token, name, { alias: 'work' })).rejects.toThrow('Unknown tool');
    expect(textOf(await callCard(h, token, name, { alias: 'personal' }))).toBe('The mailbox tools are for work accounts only. Nothing was done.');
  }
  expect([...off.h.calls, ...h.calls]).toEqual([]);
});
