import { readdirSync } from 'node:fs';
import { afterEach, expect, test, vi } from 'vitest';
import { writtenState } from '../browser.js';
import { GRAPH, type Harness } from '../helpers.js';
import { connectedBetween, connectedPersonalFile, FROM_HOME, HOME, MESSAGE } from '../sample-between.js';
import { newer } from '../sample-box.js';
import { callCard, CARD, keyOf, textOf, type Answer } from '../sample-card.js';
import { MB } from '../sample-files.js';
import { folder, WORK_DRIVE, item, LIBRARY, opener, OTHER_DRIVE, owner, PERSONAL_DRIVE, type Item } from '../sample-finding.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { file } from '../sample-reply.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const quiet = () => (['log', 'info', 'warn', 'error'] as const).map((level) => vi.spyOn(console, level).mockImplementation(() => undefined));
const cardIn = ({ structuredContent }: Answer) => structuredContent?.card;
const HOME_FILES = [`${PERSONAL_DRIVE}/home`, `${PERSONAL_DRIVE}/home-2`];
type Between = Awaited<ReturnType<typeof connectedBetween>>;
type Emailing = Awaited<ReturnType<typeof connectedPersonalFile>>;
const left = ({ h }: { h: Harness }) => readdirSync(h.tempDir);
const rowsOf = ({ h }: { h: Harness }, name: string) => auditRows(h).filter(({ tool }) => tool === name);
const atHome = ({ itemOf }: Between) => ['home', 'home-2'].map((id) => ({ ...itemOf(id) }));

// ---- T-K19: from personal to work, on the card ----

test('T-K19: a file goes from personal to work only after the press on a card that names both, and the original stays', async () => {
  quiet();
  const between = await connectedBetween();
  const { h, bring, open, press, changes, puts, passOf, ended, names, saved, setReadOnly } = between;
  // Reading from an account that is read-only is allowed.
  await setReadOnly('personal', 'on');
  h.calls.length = 0;
  const before = atHome(between);
  const prepared = await bring({ files: HOME_FILES });
  expect(textOf(prepared)).toMatch(/card is waiting.*Nothing was done yet/s);
  const card = await open(prepared);
  for (const words of [
    'Copy these 2 files from "personal" to "work"?',
    'sample work sign-in name (work)',
    'sample personal sign-in name (personal)',
    'zzhome.pdf',
    'zzsecond.pdf',
    'OneDrive: /',
    'Only the latest version',
    'originals stay',
  ]) {
    expect(card.text()).toContain(words);
  }
  expect(card.live().filter((label) => label !== 'Open')).toEqual(['Copy', "Don't"]);
  // Nothing is fetched yet, and no word of Claude's takes the place of the press.
  for (const more of [{ confirm_code: 'AAAA-AA' }, { approved: true }]) expect((await bring({ files: HOME_FILES, ...more })).isError).toBe(true);
  expect(changes()).toEqual([]);
  expect(h.calls.filter(({ url }) => url.includes('/content'))).toEqual([]);

  await card.press('Copy');
  expect(card.text()).toContain('Being copied');
  expect(card.text()).toContain('The connector copies');
  const told = card.told.join();
  expect(told).toMatch(/The person pressed Copy.*from "personal" to "work".*cec_file_job/s);
  expect(told).not.toContain('zz');
  const became = await ended(told);
  expect(ownPart(became)).toContain('All 2 files are saved as new files in the OneDrive of "work"');
  expect(names('to')).toEqual(['zzhome.pdf', 'zzsecond.pdf']);
  expect(saved('zzhome.pdf').content).toEqual(HOME);
  expect(wrapped(became)).toContain(`zzhome.pdf: saved · ID: ${WORK_DRIVE}/${saved('zzhome.pdf').id}`);
  // Read with the pass of personal alone, written with that of work alone, and never over a file.
  const onGraph = h.calls.filter(({ url }) => url.startsWith(GRAPH));
  for (const call of onGraph.filter(({ url }) => url.includes(PERSONAL_DRIVE))) expect([passOf(call), call.method]).toEqual(['personal', 'GET']);
  for (const call of onGraph.filter(({ url }) => url.includes(encodeURIComponent(WORK_DRIVE)))) expect(passOf(call)).toBe('work');
  expect(puts().map(({ url }) => url)).toEqual(
    ['zzhome.pdf', 'zzsecond.pdf'].map((name) => `${GRAPH}/drives/${encodeURIComponent(WORK_DRIVE)}/items/to:/${name}:/content?@microsoft.graph.conflictBehavior=fail`),
  );
  expect(atHome(between)).toEqual(before);
  expect(left(between)).toEqual([]);

  // One row for the press and one for what became of it, each with both aliases.
  const both = { alias: 'work', fromAlias: 'personal', outcome: 'done', approval: 'card' };
  expect(rowsOf(between, 'cec_card_press').at(-1)).toMatchObject({ ...both, itemIds: ['home', 'home-2', 'to'] });
  expect(rowsOf(between, 'cec_share_files').at(-1)).toMatchObject({ ...both, itemIds: [saved('zzhome.pdf').id, saved('zzsecond.pdf').id, 'to'] });
  expect((await press(keyOf(prepared), 'send')).isError).toBe(true);
  expect(puts()).toHaveLength(2);
});

test('T-K19: "Don\'t" and a client without the card copy nothing', async () => {
  const { bring, press, changes } = await connectedBetween();
  // It gets the page, where nothing is copied before the press.
  expect(textOf(await bring({}, {}))).toContain('/approvals/');
  expect(cardIn(await press(keyOf(await bring()), 'discard'))).toMatchObject({ title: 'Not copied', buttons: [] });
  expect(changes()).toEqual([]);
});

test('T-K19: nothing goes from work to personal, and that is refused before anything is read', async () => {
  const { h, share, bring, tool } = await connectedBetween();
  const own = [`${WORK_DRIVE}/a`];
  const refused = async (answer: Promise<Answer>, what: string) => {
    const given = await answer;
    expect(given.isError, what).toBe(true);
    expect(textOf(given), what).toMatch(/Nothing was done\.$/);
    expect(textOf(given), what).not.toContain('zz');
    expect(keyOf(given), what).toBe('no-key');
  };
  for (const action of ['copy', 'move', 'replace']) {
    for (const into of ['top', `${PERSONAL_DRIVE}/to`]) {
      await refused(share({ alias: 'personal', from_alias: 'work', action, files: own, folder: into }), action);
      await refused(share({ alias: 'personal', from_alias: 'personal', action, files: HOME_FILES, folder: into }), action);
    }
  }
  for (const from of ['work', 'WORK', 'Personal', 'zzother', '', 7, null, ['personal']]) await refused(bring({ from_alias: from }), String(from));
  // Copying is all there is between two accounts.
  await refused(bring({ action: 'move' }), 'move');
  await refused(share({ from_alias: 'personal', action: 'replace', files: [HOME_FILES[0]], replaces: own[0] }), 'replace');
  for (const name of ['cec_copy_files', 'cec_move_files']) {
    const { text, isError } = await tool(name, { alias: 'personal', from_alias: 'work', files: own, folder: 'top' });
    expect([isError, text.endsWith('Nothing was done.')], name).toEqual([true, true]);
  }
  expect([h.calls, h.vaultCalls]).toEqual([[], []]);
});

test('K5-2: a library, a file that is not in the personal OneDrive, one over 249,000,000 bytes and a name in use are refused before any card', async () => {
  const { bring, stub, itemOf, asked, changes, reset } = await connectedBetween();
  const refused = async (args: Record<string, unknown>, why: RegExp) => {
    const answer = await bring(args);
    expect(answer.isError, String(why)).toBe(true);
    expect(textOf(answer)).toMatch(why);
    expect(keyOf(answer)).toBe('no-key');
  };
  await refused({ folder: `${LIBRARY}/lib-to` }, /own OneDrive of "work"/);
  await refused({ files: [`${WORK_DRIVE}/a`] }, /"personal" can use here/);
  await refused({ files: [`${OTHER_DRIVE}/x`] }, /"personal" can use here/);
  expect(asked().filter((each) => each.includes(LIBRARY) || each.includes(OTHER_DRIVE) || each.includes('/items/a'))).toEqual([]);
  itemOf('home').size = 249_000_001;
  await refused({}, /237 MB \(249,000,000 bytes\)/);
  reset();
  stub.children.set('to', [item(WORK_DRIVE, 'old', 'ZZHOME.pdf')]);
  await refused({}, /same name/);
  expect(changes()).toEqual([]);
});

test('K5-2: the card says whether others can open the folder', async () => {
  const { bring, open } = await connectedBetween();
  expect((await open(await bring({ folder: `${WORK_DRIVE}/shared` }))).text()).toContain('People there will be able to open it');
  expect((await open(await bring())).text()).toContain('Nobody else can open this folder');
});

/** What somebody else may do meanwhile, with the outcome in the audit log and what Claude is told when a job meets it. */
const CHANGES: Record<string, [change: (between: Between) => unknown, outcome: string, why: RegExp]> = {
  'the version of the file': [({ itemOf }) => Object.assign(itemOf('home-2'), { eTag: '"other"', cTag: '"c:other"' }), 'refused-input', /changed since the card/],
  'who can open the folder': [({ stub }) => stub.access.set('to', [owner(WORK_DRIVE), opener('somebody', 'read')]), 'refused-input', /changed since the card/],
  'the name of the folder': [({ itemOf }) => Object.assign(itemOf('to'), { name: 'Other' }), 'refused-input', /changed since the card/],
  'a name in use': [({ stub }) => stub.children.set('to', [item(WORK_DRIVE, 'late', 'ZZsecond.pdf')]), 'refused-input', /same name/],
  'work is read-only': [({ setReadOnly }) => setReadOnly('work', 'on'), 'refused-read-only', /read-only/],
  'personal is unlinked': [({ browser }) => browser.post('/accounts/unlink', { alias: 'personal' }), 'refused-alias', /"personal" is no longer linked/],
};

test('T-K19: at the press everything is looked at again, and nothing is copied when anything differs', async () => {
  quiet();
  for (const [what, [change]] of Object.entries(CHANGES)) {
    const between = await connectedBetween();
    const key = keyOf(await between.bring({ files: HOME_FILES }));
    await change(between);
    expect(await between.press(key, 'send'), what).toMatchObject({ isError: true, structuredContent: { card: { title: 'Not copied' } } });
    expect(between.changes(), what).toEqual([]);
    expect(left(between), what).toEqual([]);
  }
});

test('K5-2: before each file both accounts are looked at again, and the rest is not begun when anything differs', async () => {
  quiet();
  for (const [what, [change, outcome, why]] of Object.entries(CHANGES)) {
    const between = await connectedBetween();
    const { stub, bring, press, holdPut, ended, puts } = between;
    stub.known.push(item(PERSONAL_DRIVE, 'home-3', 'zzthird.pdf', { size: 1 }));
    const key = keyOf(await bring({ files: [...HOME_FILES, `${PERSONAL_DRIVE}/home-3`] }));
    let text = '';
    // While the first of three is with Microsoft.
    const finish = await holdPut(async () => (text = textOf(await press(key, 'send'))));
    await change(between);
    finish();
    const told = await ended(text);
    expect(ownPart(told), what).toMatch(/1 of 3 files/);
    expect(ownPart(told), what).toMatch(why);
    expect(wrapped(told), what).toMatch(/zzhome\.pdf: saved.*\nzzsecond\.pdf: not saved\nzzthird\.pdf: not begun/);
    // The one that was saved is there by its ID, for whoever reads the log.
    await vi.waitFor(() => expect(rowsOf(between, 'cec_share_files').at(-1), what).toMatchObject({ outcome, alias: 'work', fromAlias: 'personal', itemIds: ['sample-late', 'to'], approval: 'card' }));
    expect(puts(), what).toHaveLength(1);
    expect(left(between), what).toEqual([]);
  }
});

test('K5-2: what Microsoft does not take, or does not give whole, is told as it is, and nothing is tried again', async () => {
  quiet();
  const between = await connectedBetween();
  const { reset, mail, bring, press, ended, puts, stub } = between;
  for (const [status, words, state] of [
    [403, /refused/, 'not saved'],
    [409, /in use/, 'not saved'],
    [503, /did not say/, 'not certain'],
  ] as const) {
    reset();
    mail.instead = ({ method }) => (method === 'PUT' ? new Response('zzmicrosoft', { status }) : undefined);
    const told = await ended(textOf(await press(keyOf(await bring({ files: HOME_FILES })), 'send')));
    expect(ownPart(told), String(status)).toMatch(words);
    expect(wrapped(told)).toContain(`zzhome.pdf: ${state}`);
    expect(told).not.toContain('zzmicrosoft');
    expect(puts()).toHaveLength(1);
    expect(rowsOf(between, 'cec_share_files').at(-1)).toMatchObject({ outcome: 'failed', itemIds: ['to'] });
  }
  for (const wrong of [HOME.subarray(1), Buffer.concat([HOME, HOME])]) {
    reset();
    stub.contents.set('home', wrong);
    expect(ownPart(await ended(textOf(await press(keyOf(await bring()), 'send'))))).toMatch(/could not be fetched whole/);
    expect(puts()).toEqual([]);
  }
  expect(left(between)).toEqual([]);
});

test('K5-2: the job holds the one place on the disk until it ends: saving, replacing and another job are refused meanwhile', async () => {
  quiet();
  const { bring, press, share, save, saveAttachments, holdPut, ended, names } = await connectedBetween();
  let text = '';
  const finish = await holdPut(async () => (text = textOf(await press(keyOf(await bring({ files: HOME_FILES })), 'send'))));
  expect(await save(HOME, { name: 'other.bin' })).toEqual({ isError: true, text: expect.stringMatching(/on its way/) });
  expect(await saveAttachments()).toEqual({ isError: true, text: expect.stringMatching(/on its way/) });
  const again = await press(keyOf(await bring({ files: [HOME_FILES[1]] })), 'send');
  expect(cardIn(again)).toMatchObject({ title: 'Not copied', detail: expect.stringMatching(/on its way/) });
  const replacing = await press(keyOf(await share({ action: 'replace', files: [`${WORK_DRIVE}/a`], replaces: `${LIBRARY}/lib-a` })), 'send');
  expect(cardIn(replacing)).toMatchObject({ title: 'Not replaced', detail: expect.stringMatching(/on its way/) });
  finish();
  expect(await ended(text)).toContain('All 2 files are saved');
  // The first one was answered by the test itself.
  expect(names('to')).toEqual(['zzsecond.pdf']);
  await vi.waitFor(async () => expect((await saveAttachments()).isError).toBe(false));
});

// ---- T-K19: attachments ----

test('T-K19: the attachments of an email of work are saved as new files in its own OneDrive, without a card', async () => {
  quiet();
  const between = await connectedBetween();
  const { mail, saveAttachments, ended, names, saved, puts, asked } = between;
  mail.attachments.push(
    { ...file('zzmail'), '@odata.type': '#microsoft.graph.itemAttachment' },
    { ...file('zzcloud.docx'), '@odata.type': '#microsoft.graph.referenceAttachment' },
    file('zzlogo.png', 30, true),
    file('zz: bad?.pdf'),
  );
  const { text, isError } = await saveAttachments();
  expect(isError).toBe(false);
  expect(ownPart(text)).toMatch(/2 files.*4 .*not saved/s);
  expect(ownPart(text)).not.toContain('zz');
  for (const line of ['zzmail: an attached email', 'zzcloud.docx: a link to a file', 'zzlogo.png: a picture shown in the text', 'zz: bad?.pdf: OneDrive does not take this name']) {
    expect(wrapped(text)).toContain(line);
  }
  const told = await ended(text);
  expect(ownPart(told)).toContain('All 2 files are saved as new files');
  expect(names('to')).toEqual(['zzoffer.pdf', 'zznotes.txt']);
  expect(saved('zzoffer.pdf').content.toString()).toBe('content of zzoffer.pdf');
  // Exchange counts more than there is: the length that Microsoft is told is the true one.
  expect(puts().map(({ headers }) => headers.get('content-length'))).toEqual(['22', '22']);
  for (const { url } of puts()) expect(url).toMatch(/:\/content\?@microsoft\.graph\.conflictBehavior=fail$/);
  // The email is only read.
  expect(asked().filter((each) => each.includes('/me/messages/') && !each.startsWith('GET '))).toEqual([]);
  expect(rowsOf(between, 'cec_save_attachments')).toMatchObject([
    { alias: 'work', outcome: 'done', approval: 'none', itemIds: [MESSAGE, 'to'] },
    { alias: 'work', outcome: 'done', approval: 'none', itemIds: [saved('zzoffer.pdf').id, saved('zznotes.txt').id, 'to'] },
  ]);
  expect(left(between)).toEqual([]);
});

test('T-K19: where mail is not read there is no tool for attachments', async () => {
  const { h, token } = await connectedBetween({ mailReadEnabled: false });
  expect(await (await newer(h, 'tools/list', {}, token, CARD)).text()).not.toContain('cec_save_attachments');
});

test('K5-1: only those that Claude names are saved, a picture in the text among them, and each must be there once', async () => {
  quiet();
  const { mail, saveAttachments, ended, names, puts } = await connectedBetween();
  mail.attachments.push(file('zzlogo.png', 30, true), { ...file('zzmail'), '@odata.type': '#microsoft.graph.itemAttachment' }, file('zztwice.pdf'), file('zztwice.pdf'));
  mail.contents.set('id-of-zzlogo.png', Buffer.from('picture'));
  expect(await ended((await saveAttachments({ names: ['zzlogo.png', 'zznotes.txt'] })).text)).toContain('All 2 files');
  expect(names('to')).toEqual(['zzlogo.png', 'zznotes.txt']);
  const before = puts().length;
  for (const [args, why] of [
    [{ names: ['zzmissing'] }, /no file/],
    [{ names: ['zztwice.pdf'] }, /several files/],
    [{ names: ['zzmail'] }, /None .*can be saved/],
    [{}, /same name/],
  ] as const) {
    const { text, isError } = await saveAttachments(args);
    expect(isError, String(why)).toBe(true);
    expect(ownPart(text)).toMatch(why);
    expect(ownPart(text)).not.toContain('zz');
  }
  expect(puts()).toHaveLength(before);
});

test('T-K19: attachments go nowhere but into a private folder of work, over no file, at most 10 at once', async () => {
  const { h, mail, stub, saveAttachments, changes, setReadOnly, reset } = await connectedBetween();
  const refused = async (args: Record<string, unknown>, why: RegExp) => {
    const { text, isError } = await saveAttachments(args);
    expect(isError, String(why)).toBe(true);
    expect(text).toMatch(why);
    return text;
  };
  for (const wrong of [
    { message_id: 'zz/../mark?' },
    { message_id: undefined },
    { folder: 'zzmark' },
    { folder: undefined },
    { names: [] },
    { names: 'zzmark' },
    { names: [''] },
    { names: ['zzmark', 'zzmark'] },
    { names: Array.from({ length: 11 }, (_, i) => `zz${i}`) },
    { zzmark: 1 },
  ]) {
    expect(await refused(wrong, /Nothing was done\.$/), JSON.stringify(wrong)).not.toContain('zz');
  }
  await refused({ alias: 'personal' }, /OneDrive files only/);
  expect(h.calls).toEqual([]);

  await refused({ folder: `${WORK_DRIVE}/shared` }, /cec_share_files/);
  for (const drive of [LIBRARY, OTHER_DRIVE, PERSONAL_DRIVE]) await refused({ folder: `${drive}/lib-to` }, /own OneDrive/);
  await refused({ message_id: 'missing' }, /no message/);
  stub.children.set('to', [folder(WORK_DRIVE, 'old', 'ZZOFFER.pdf')]);
  await refused({}, /same name/);
  mail.attachments = Array.from({ length: 11 }, (_, i) => file(`zz${i}.pdf`));
  await refused({}, /at most 10/);
  mail.attachments = [];
  await refused({}, /has no files/);
  reset();
  await setReadOnly('work', 'on');
  await refused({}, /read-only/);
  expect(changes()).toEqual([]);
});

test('T-K19: no file name or content is in the log, the audit log or the state folder', async () => {
  const logs = quiet();
  const { h, bring, press, ended, saveAttachments, mail, reset } = await connectedBetween();
  await ended(textOf(await press(keyOf(await bring()), 'send')));
  await vi.waitFor(async () => expect((await saveAttachments()).isError).toBe(false));
  reset();
  mail.contents.clear();
  await vi.waitFor(async () => expect(await ended((await saveAttachments()).text)).toMatch(/could not be fetched whole/));
  expect(writtenState(h) + JSON.stringify([auditRows(h), logs.map((log) => log.mock.calls)])).not.toMatch(/zz(?:home|offer|notes|content)|content of/);
});

// ---- T-K19: an email from work with a file from personal ----

const NAMED = 'from the OneDrive of sample personal sign-in name (personal)';

test('T-K19: an email from work takes a personal file, its card names the account that it comes from, and it goes only after the press', async () => {
  const { h, prepare, prepareReply, prepareForward, open, box, attached } = await connectedPersonalFile();
  const card = await open(await prepare({ attachments: [FROM_HOME, { work_area: 'offer.pdf' }] }));
  expect(card.text()).toContain('zzhome.pdf');
  expect(card.text()).toContain(NAMED);
  expect(h.calls.filter(({ method, url }) => url.startsWith(GRAPH) && method !== 'GET')).toEqual([]);
  expect(h.calls.filter(({ url }) => url.includes('/content'))).toEqual([]);
  await card.press('Send');
  expect(box.sent).toBe(true);
  expect(attached()).toEqual(['zzhome.pdf', 'offer.pdf']);
  const content = box.draft?.attachments.find(({ name }) => name === 'zzhome.pdf')?.contentBytes;
  expect(Buffer.from(String(content), 'base64')).toEqual(HOME);
  // Only read, and only with the pass of personal.
  const there = h.calls.filter(({ url }) => url.includes(PERSONAL_DRIVE));
  expect(there.length).toBeGreaterThan(0);
  for (const { method, headers } of there) expect([method, headers.get('authorization')?.endsWith('-personal')]).toEqual(['GET', true]);
  expect(auditRows(h).filter(({ approval }) => approval === 'card').at(-1)).toMatchObject({ tool: 'cec_card_press', alias: 'work', fromAlias: 'personal', outcome: 'done' });

  // A reply and a forward take one too.
  for (const ask of [prepareReply, prepareForward]) {
    const shown = await open(await ask({ attachments: [FROM_HOME] }));
    expect(shown.text()).toContain(NAMED);
    await shown.press('Send');
    expect(attached()).toContain('zzhome.pdf');
  }
});

test('T-K19: a personal file never goes as a link, and what does not fit in 25 MB is refused', async () => {
  const { h, token, prepare, home } = await connectedPersonalFile();
  const refused = async (args: object) => {
    const answer = await prepare(args);
    expect(answer.isError).toBe(true);
    expect(keyOf(answer)).toBe('no-key');
    return textOf(answer);
  };
  expect(await refused({ attachments: [{ ...FROM_HOME, as: 'link' }] })).toContain('always goes as a copy');
  // Not by a choice on the card either.
  const key = keyOf(await prepare({ attachments: [FROM_HOME] }));
  expect((await callCard(h, token, 'cec_card_press', { key, button: 'file', file: 1, as: 'link' })).isError).toBe(true);
  (home.files[0] as Item).size = 26 * MB;
  expect(await refused({ attachments: [FROM_HOME], share_large_files: true })).toMatch(/At most 25 MB/);
  expect(h.calls.filter(({ url }) => url.includes('createLink'))).toEqual([]);
});

test('T-K19: without the card, in a draft that nobody approves and from work itself no such file is taken, before anything is read', async () => {
  const { h, token, prepare } = await connectedPersonalFile();
  const email = { alias: 'work', to: ['new@sample.test'], subject: 'x', body: 'x', attachments: [FROM_HOME] };
  const answers = [
    await callCard(h, token, 'cec_send_mail', email, {}),
    await callCard(h, token, 'cec_draft_mail', { ...email, kind: 'new' }),
  ];
  for (const entry of [
    { ...FROM_HOME, from_alias: 'work' },
    { ...FROM_HOME, from_alias: 'zzother' },
    { ...FROM_HOME, from_alias: 7 },
    { ...FROM_HOME, file: 'zzmark' },
    { ...FROM_HOME, file: `${PERSONAL_DRIVE}/..` },
    { file: FROM_HOME.file },
    { from_alias: 'personal', work_area: 'offer.pdf' },
  ]) {
    answers.push(await prepare({ attachments: [entry] }));
  }
  for (const answer of answers) {
    expect(answer.isError).toBe(true);
    expect(textOf(answer)).toMatch(/Nothing was done\.$/);
    expect(textOf(answer)).not.toContain('zz');
  }
  // One that names the file in another way, or no account, is told the way that is taken here.
  for (const answer of answers.slice(-2)) expect(textOf(answer)).toMatch(/name and text, or from_alias and file/);
  expect([h.calls, h.vaultCalls]).toEqual([[], []]);
  // One that is not in the personal OneDrive itself: no other place is asked.
  expect((await prepare({ attachments: [{ ...FROM_HOME, file: `${WORK_DRIVE}/a` }] })).isError).toBe(true);
  expect(h.calls.filter(({ url }) => url.startsWith(GRAPH)).map(({ url }) => new URL(url).pathname)).toEqual(['/v1.0/me/drive']);
});

test('T-K19: only the tools whose card shows it name a second account, and none does without the switch', async () => {
  const listed = async ({ h, token }: Emailing) => {
    const { result } = (await (await newer(h, 'tools/list', {}, token, CARD)).json()) as { result: { tools: { name: string }[] } };
    return result.tools.filter((tool) => JSON.stringify(tool).includes('from_alias')).map(({ name }) => name).toSorted();
  };
  expect(await listed(await connectedPersonalFile())).toEqual(['cec_forward_mail', 'cec_reply_mail', 'cec_send_mail', 'cec_share_files']);
  const off = await connectedPersonalFile({ filesEnabled: false });
  expect(await listed(off)).toEqual([]);
  expect(textOf(await off.prepare({ attachments: [FROM_HOME] }))).toMatch(/it must hold work_area alone, link alone, message_id and name, or name and text\./);
});

test('T-K19: a personal file that changed, or whose account is gone, stops the email at the press', async () => {
  quiet();
  for (const change of [
    ({ home }: Emailing) => Object.assign(home.files[0] as Item, { cTag: '"other"' }),
    ({ browser }: Emailing) => browser.post('/accounts/unlink', { alias: 'personal' }),
  ]) {
    const mail = await connectedPersonalFile();
    const key = keyOf(await mail.prepare({ attachments: [FROM_HOME] }));
    await change(mail);
    expect(await mail.press(key, 'send')).toMatchObject({ isError: true, structuredContent: { card: { title: 'Not sent' } } });
    expect(mail.box.draft).toBeUndefined();
  }
  // "Save as draft" is a press as well, on a card that names both.
  const mail = await connectedPersonalFile();
  expect((await mail.press(keyOf(await mail.prepare({ attachments: [FROM_HOME] })), 'draft')).isError).toBeUndefined();
  expect([mail.box.sent, mail.attached()]).toEqual([false, ['zzhome.pdf']]);
});
