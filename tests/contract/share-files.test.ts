import { afterEach, expect, test, vi } from 'vitest';
import { writtenState } from '../browser.js';
import { harness } from '../helpers.js';
import { FORM_AND_LINK, newer } from '../sample-box.js';
import { CARD, cardOf, keyOf, textOf, type Answer } from '../sample-card.js';
import { folder, WORK_DRIVE, item, jobIn, LIBRARY, LIBRARY_2, opener, OTHER_DRIVE, owner, PERSONAL_DRIVE, type Item } from '../sample-finding.js';
import { connectedSharing } from '../sample-sharing.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const quiet = () => vi.spyOn(console, 'error').mockImplementation(() => undefined);
const later = (minutes: number) => vi.useFakeTimers({ toFake: ['Date'], now: Date.now() + minutes * 60_000 });
const TOOL = 'cec_share_files';
const own = (...ids: string[]) => ids.map((id) => `${WORK_DRIVE}/${id}`);
const inLibrary = (...ids: string[]) => ids.map((id) => `${LIBRARY}/${id}`);
/** One right call of each kind, with what it shows and what Microsoft is asked for after the press. */
const KINDS = [
  { action: 'copy', button: 'Copy', not: 'Not copied', args: { files: own('a'), folder: `${LIBRARY}/lib-to` }, change: `POST /drives/${WORK_DRIVE}/items/a/copy` },
  { action: 'move', button: 'Move', not: 'Not moved', args: { files: inLibrary('lib-a'), folder: `${LIBRARY}/lib-to` }, change: `PATCH /drives/${LIBRARY}/items/lib-a` },
  { action: 'replace', button: 'Replace', not: 'Not replaced', args: { files: own('a'), replaces: `${LIBRARY}/lib-a` }, change: `PUT /drives/${LIBRARY}/items/lib-a/content` },
] as const;
const [COPY, MOVE, REPLACE] = KINDS;
const cardIn = ({ structuredContent }: Answer) => structuredContent?.card;

test('T-K16: no kind of change is made without the press, whatever Claude calls, and one press makes it once', async () => {
  const { h, share, show, press, changes, reset } = await connectedSharing();
  for (const { action, args, change, not } of KINDS) {
    reset();
    h.calls.length = 0;
    const given = { action, ...args };
    const prepared = await share(given);
    const key = keyOf(prepared);
    expect(key, action).toMatch(/^[\w-]{43}$/);
    expect(textOf(prepared)).toMatch(/card is waiting.*Nothing was done yet/s);
    expect(textOf(prepared)).not.toMatch(/sent|draft|\.pdf/i);
    expect(JSON.stringify([prepared.content, prepared.structuredContent])).not.toContain(key);
    await show(key);
    expect((await share({ ...given, confirm_code: 'AAAA-AA' })).isError).toBe(true);
    expect((await share({ ...given, approved: true })).isError).toBe(true);
    // There is no draft of it, and nothing on it to choose.
    for (const button of ['draft', 'signature', 'file', 'copy', 'made-up']) expect((await press(key, button)).isError, button).toBe(true);
    expect((await press('made-up', 'send')).isError).toBe(true);
    expect(changes(), action).toEqual([]);

    const discarded = await press(key, 'discard');
    expect(cardIn(discarded)).toMatchObject({ title: not, detail: 'Nothing was done.', buttons: [] });
    expect(textOf(discarded)).toBe("The person pressed Don't on the card. Nothing was done. Do not ask again unless the person says so.");
    expect((await press(key, 'send')).isError).toBe(true);

    const old = keyOf(await share(given));
    later(31);
    expect((await press(old, 'send')).isError).toBe(true);
    vi.useRealTimers();
    expect(changes(), action).toEqual([]);

    const last = keyOf(await share(given));
    const pressed = await Promise.all([press(last, 'send'), press(last, 'send')]);
    expect(pressed.filter(({ isError }) => !isError), action).toHaveLength(1);
    expect(changes(), action).toEqual([change]);
    expect(auditRows(h).filter(({ approval }) => approval === 'card').at(-1)).toMatchObject({ tool: 'cec_card_press', alias: 'work', outcome: 'done' });
  }
});

test('T-K16: where no card can be shown it is the approval page, and no box or code takes its place', async () => {
  const { h, token, share, changes } = await connectedSharing();
  for (const capabilities of [{}, FORM_AND_LINK]) {
    const answer = await newer(h, 'tools/list', {}, token, capabilities);
    const { result } = (await answer.json()) as { result: { tools: { name: string }[] } };
    expect(result.tools.map(({ name }) => name)).toContain(TOOL);
    for (const { action, args } of KINDS) {
      const asked = await share({ action, ...args }, capabilities);
      expect(textOf(asked)).toContain('/approvals/');
      expect(textOf(asked)).not.toMatch(/code/);
      expect(auditRows(h).at(-1)).toMatchObject({ tool: TOOL, outcome: 'asked', approval: 'none' });
    }
  }
  expect(changes()).toEqual([]);
});

test('T-K16: the tool has the title, the labels and a first sentence of its own, with the scope after it', async () => {
  const { h, token } = await connectedSharing();
  const answer = await newer(h, 'tools/list', {}, token, CARD);
  const { result } = (await answer.json()) as { result: { tools: { name: string; title: string; description: string; annotations: object; inputSchema: { required: string[] } }[] } };
  const tool = result.tools.find(({ name }) => name === TOOL);
  expect(tool).toMatchObject({
    title: 'Files: copy, move or replace with approval',
    annotations: { readOnlyHint: false, destructiveHint: true, openWorldHint: false },
    inputSchema: { required: ['alias', 'action', 'files'] },
  });
  const [first, scope] = tool?.description.split('\n') ?? [];
  expect(first).toBe('Prepares a card on which the person approves copying, moving or replacing files.');
  expect(scope).toMatch(/^This connector serves only/);
});

/** What may be different by the time of the press, each as somebody else would do it. */
type Sharing = Awaited<ReturnType<typeof connectedSharing>>;
const newVersion = (each: Item) => Object.assign(each, { eTag: '"another"', cTag: '"c:another"' });
const CHANGED: Record<string, [kinds: readonly (typeof KINDS)[number][], change: (sharing: Sharing) => unknown]> = {
  'the version of the file': [[COPY, REPLACE], ({ itemOf }) => newVersion(itemOf('a'))],
  'the version of a file in the library': [[MOVE, REPLACE], ({ itemOf }) => newVersion(itemOf('lib-a'))],
  'only the size': [[COPY, REPLACE], ({ itemOf }) => Object.assign(itemOf('a'), { size: 1 })],
  'the name of the file': [[COPY, REPLACE], ({ itemOf }) => Object.assign(itemOf('a'), { name: 'other.pdf' })],
  'the name of a file in the library': [[MOVE, REPLACE], ({ itemOf }) => Object.assign(itemOf('lib-a'), { name: 'other.pdf' })],
  'the place of the file': [[COPY, REPLACE], ({ itemOf }) => Object.assign(itemOf('a').parentReference as Item, { id: 'to', path: `/drives/${WORK_DRIVE}/root:/To` })],
  'the file, which is gone': [[COPY, REPLACE], ({ stub }) => stub.children.delete('from')],
  'the name of the folder': [[COPY, MOVE], ({ itemOf }) => Object.assign(itemOf('lib-to'), { name: 'Other folder' })],
  'the folder, which is gone': [[COPY, MOVE], ({ stub }) => (stub.known = stub.known.filter(({ id }) => id !== 'lib-to'))],
  'a name in use': [[COPY, MOVE], ({ stub }) => stub.children.set('lib-to', [item(LIBRARY, 'late', 'A.PDF'), item(LIBRARY, 'late-2', 'LIB A.pdf')])],
  'who can open the folder': [[COPY, MOVE], ({ stub }) => stub.access.set('lib-to', [owner(LIBRARY), opener('somebody new', 'read')])],
  'who can open the file': [[REPLACE], ({ stub }) => stub.access.set('lib-a', [owner(LIBRARY), { id: 'l', roles: ['read'], link: { type: 'view', scope: 'anonymous' } }])],
  'the read-only switch': [KINDS, ({ setReadOnly }) => setReadOnly('work', 'on')],
};

test('T-K16: nothing is done, and the card says so, when anything that it showed is different at the press', async () => {
  quiet();
  const sharing = await connectedSharing();
  const { h, share, press, show, changes, reset, setReadOnly } = sharing;
  for (const [what, [kinds, change]] of Object.entries(CHANGED)) {
    for (const { action, args, not } of kinds) {
      reset();
      h.calls.length = 0;
      const key = keyOf(await share({ action, ...args }));
      expect(key, `${what}, ${action}`).toMatch(/^[\w-]{43}$/);
      await change(sharing);
      const answer = await press(key, 'send');
      expect(answer, `${what}, ${action}`).toMatchObject({ isError: true, structuredContent: { card: { title: not, buttons: [] } } });
      expect(cardIn(answer)?.detail).toContain('Nothing was done.');
      expect(cardIn(await show(key))).toMatchObject({ title: not });
      expect(changes(), `${what}, ${action}`).toEqual([]);
      await setReadOnly('work', 'off');
    }
  }
});

test('K3-1: the card names the account, each file, where from and where to, and its buttons say what they do', async () => {
  const { share, open, reset, changes } = await connectedSharing();
  const shown = {
    copy: ['Copy this file?', 'sample work sign-in name (work)', 'a.pdf', '2 KB', 'OneDrive: /from', 'SharePoint: /sites/Sales/Shared Documents/Offers/Lib to', 'People there will be able to open it', 'Only the latest version', 'access of the new folder'],
    move: ['Move this file?', 'lib a.pdf', 'SharePoint: /sites/Sales/Shared Documents/Offers', 'Lib to', 'People there will be able to open it', 'may no longer'],
    replace: ['Replace the content of this file?', 'lib a.pdf', 'a.pdf', 'gets the new content', 'gives the new content', 'stays where it is', 'earlier version'],
  };
  for (const { action, args, button } of KINDS) {
    reset();
    const before = changes().length;
    const card = await open(await share({ action, ...args }));
    for (const words of shown[action]) expect(card.text(), action).toContain(words);
    expect(card.live().filter((label) => label !== 'Open')).toEqual([button, "Don't"]);
    expect(card.text()).not.toMatch(/\bsen[dt]\b|draft|discard|signature|\(empty\)|Subject/i);
    expect(card.text()).not.toContain('From');
    await card.press(button);
    expect(changes().length - before).toBe(1);
    expect(card.live()).not.toContain(button);
    expect(card.text()).not.toMatch(/\bsen[dt]\b|draft|Not finished/i);
    expect(card.told).toEqual([expect.stringMatching(new RegExp(`^The person pressed ${button} on the card\\. `))]);
  }
});

test('K3-1: what became of the card is known after a new start, in words for files', async () => {
  const first = await connectedSharing();
  const keys: Record<string, string> = {};
  for (const { action, args } of KINDS) {
    first.reset();
    keys[action] = keyOf(await first.share({ action, ...args }));
    await first.press(keys[action], 'send');
  }
  first.reset();
  const waiting = keyOf(await first.share({ action: 'copy', ...COPY.args }));
  const restarted = cardOf(await harness({ stateDir: first.h.stateDir, filesEnabled: true, approvalBoxEnabled: true, approvalCardEnabled: true }), first.token);
  for (const [action, title] of [['copy', 'Being copied'], ['move', 'Moved'], ['replace', 'Replaced']] as const) {
    expect(cardIn(await restarted.show(keys[action])), action).toMatchObject({ title, buttons: [] });
  }
  expect(cardIn(await restarted.press(waiting, 'send'))).toMatchObject({ title: 'Expired', detail: expect.stringMatching(/^Nothing was done\./) });
});

test('K3-2: up to 50 files go with one press, and more are refused before Microsoft is asked', async () => {
  const { h, stub, share, press, changes, tool } = await connectedSharing();
  const many = Array.from({ length: 51 }, (_, i) => item(WORK_DRIVE, `n${i}`, `n${i}.pdf`));
  stub.children.set('many', many);
  const files = many.map(({ id }) => `${WORK_DRIVE}/${String(id)}`);
  const refused = await share({ action: 'copy', files, folder: `${WORK_DRIVE}/to` });
  expect(refused.isError).toBe(true);
  expect(textOf(refused)).toContain('50');
  expect(h.calls).toEqual([]);

  const prepared = await share({ action: 'copy', files: files.slice(0, 50), folder: `${WORK_DRIVE}/to` });
  expect(changes()).toEqual([]);
  const done = await press(keyOf(prepared), 'send');
  expect(done.isError).toBeUndefined();
  expect(changes()).toHaveLength(50);
  expect(auditRows(h).at(-1)?.itemIds).toHaveLength(51);
  stub.finishCopies();
  expect((await tool('cec_file_job', { alias: 'work', job: jobIn(textOf(done)) })).text).toContain('All 50 files are in the folder');
});

test('K3-2: moving out of a shared folder, into one and from the top work on both accounts, by one PATCH each', async () => {
  const { share, press, reset, changes, names, h } = await connectedSharing();
  for (const [alias, drive] of [['work', WORK_DRIVE], ['personal', PERSONAL_DRIVE]] as const) {
    for (const [id, folderId] of [['s', 'to'], ['a', 'shared'], ['a', 'top']] as const) {
      reset(alias);
      h.calls.length = 0;
      const args = { alias, action: 'move', files: [`${drive}/${id}`], folder: folderId === 'top' ? 'top' : `${drive}/${folderId}` };
      const answer = await press(keyOf(await share(args)), 'send');
      expect(cardIn(answer), `${alias} ${id}`).toMatchObject({ title: 'Moved' });
      expect(changes()).toEqual([`PATCH /drives/${drive}/items/${id}`]);
      expect(names(folderId)).toContain(`${id}.pdf`);
    }
  }
});

test('K3-2: a name in use is refused before any card, and so is a place that is not for the account', async () => {
  const { h, stub, share, reset, asked, changes } = await connectedSharing();
  stub.children.set('lib-to', [folder(LIBRARY, 'old', 'A.pdf')]);
  const taken = await share({ action: 'copy', ...COPY.args });
  expect(taken).toMatchObject({ isError: true });
  expect(textOf(taken)).toContain('Nothing is replaced');
  reset();
  stub.known.push(item(OTHER_DRIVE, 'foreign', 'foreign.pdf'), folder(OTHER_DRIVE, 'foreign-to', 'Foreign'), folder(WORK_DRIVE, 'notebook', 'n', { package: { type: 'oneNote' } }));
  for (const args of [
    { files: [`${OTHER_DRIVE}/foreign`], folder: `${WORK_DRIVE}/to` },
    { files: own('a'), folder: `${OTHER_DRIVE}/foreign-to` },
    { files: own('from'), folder: `${LIBRARY}/lib-to` },
    { files: own('notebook'), folder: `${LIBRARY}/lib-to` },
    { files: own('missing'), folder: `${LIBRARY}/lib-to` },
    { files: own('a'), folder: `${LIBRARY}/lib-a` },
  ]) {
    for (const action of ['copy', 'move']) {
      const refused = await share({ action, ...args });
      expect(refused, JSON.stringify(args)).toMatchObject({ isError: true });
      expect(textOf(refused)).toMatch(/Nothing was done\.$/);
    }
  }
  // On personal nothing is asked of any place but its own OneDrive, and nothing comes from work.
  reset('personal');
  h.calls.length = 0;
  for (const args of [
    { files: own('a'), folder: `${PERSONAL_DRIVE}/shared` },
    { files: [`${PERSONAL_DRIVE}/a`], folder: `${LIBRARY}/lib-to` },
    { files: [`${PERSONAL_DRIVE}/a`], folder: `${WORK_DRIVE}/to` },
  ]) {
    expect(await share({ alias: 'personal', action: 'copy', ...args })).toMatchObject({ isError: true });
  }
  for (const path of asked()) expect(path).toMatch(new RegExp(`^GET (?:/me/drive$|/drives/${PERSONAL_DRIVE}/)`));
  expect(changes()).toEqual([]);
});

test('K3-3: a move to another library becomes the offer of a copy, which says that the original stays', async () => {
  const { h, share, open, press, reset, names, stub } = await connectedSharing();
  for (const [files, target] of [
    [inLibrary('lib-a'), `${LIBRARY_2}/lib2-to`],
    [own('a'), `${LIBRARY}/lib-to`],
    [inLibrary('lib-a'), `${WORK_DRIVE}/to`],
  ] as const) {
    reset();
    h.calls.length = 0;
    const args = { action: 'move', files, folder: target };
    const card = await open(await share(args));
    for (const words of ['Copy this file', 'Microsoft cannot move a file to another library', 'original stays', 'delete it yourself']) expect(card.text()).toContain(words);
    expect(card.live().filter((label) => label !== 'Open')).toEqual(['Copy', "Don't"]);
    await card.press('Copy');
    const sent = h.calls.filter(({ url, method }) => method !== 'GET' && url.includes('graph.microsoft.com'));
    expect(sent.map(({ method }) => method)).toEqual(['POST']);
    expect(sent[0]?.url).toMatch(/\/copy\?@microsoft\.graph\.conflictBehavior=fail$/);
    const [drive, id] = target.split('/');
    expect(JSON.parse(sent[0]?.body ?? '')).toEqual({ parentReference: { driveId: drive, id } });
    stub.finishCopies();
    expect(names(id ?? '')).toHaveLength(1);
    expect([...names('from'), ...names('lib-from')]).toHaveLength(4);
  }
  // Some that can be moved and some that cannot are not mixed on one card.
  reset();
  const mixed = await share({ action: 'move', files: [...own('a'), ...inLibrary('lib-a')], folder: `${LIBRARY}/lib-to` });
  expect(mixed.isError).toBe(true);
  expect(keyOf(mixed)).toBe('no-key');
  expect((await press('no-key', 'send')).isError).toBe(true);
});

test('K3-2: when Microsoft fails half way the card says what is not certain, and when it refuses the first one that nothing was done', async () => {
  quiet();
  const { stub, share, press, show, reset, changes, h } = await connectedSharing();
  const args = { action: 'move', files: inLibrary('lib-a', 'lib-b'), folder: `${LIBRARY}/lib-to` };
  for (const [failing, status, title, words] of [
    ['lib-a', 403, 'Not moved', /0 of 2/],
    ['lib-a', 409, 'Not moved', /in use/],
    ['lib-a', 503, 'Not finished', /did not say/],
    ['lib-b', 403, 'Not finished', /1 of 2.*lib a\.pdf: moved.*lib b\.pdf: Microsoft refused it/s],
  ] as const) {
    reset();
    h.calls.length = 0;
    stub.instead = ({ method }, path) => (method === 'PATCH' && path.endsWith(failing) ? new Response('zzmicrosoft', { status }) : undefined);
    const key = keyOf(await share(args));
    const answer = await press(key, 'send');
    expect(answer.isError).toBe(true);
    expect(cardIn(answer), `${failing} ${status}`).toMatchObject({ title, detail: expect.stringMatching(words) });
    // Names are for the person alone.
    expect(textOf(answer)).not.toMatch(/pdf|zzmicrosoft/);
    expect(cardIn(await show(key))).toMatchObject({ title });
    expect(changes()).toHaveLength(failing === 'lib-a' ? 1 : 2);
  }
});

test('K3-1: page code in a name shows as text, and no name is in the log, the audit log or the state folder', async () => {
  const logs = (['log', 'warn', 'error'] as const).map((level) => vi.spyOn(console, level).mockImplementation(() => undefined));
  const { h, share, open, itemOf } = await connectedSharing();
  const code = '<img src=x onerror=alert(1)>';
  itemOf('a').name = `zzfile ${code}\u202e.pdf`;
  itemOf('lib-to').name = `zzfolder ${code}`;
  const card = await open(await share({ action: 'copy', ...COPY.args }));
  for (const words of [`zzfile ${code}[U+202E].pdf`, `zzfolder ${code}`]) expect(card.text()).toContain(words);
  expect(card.main.all('img')).toEqual([]);
  await card.press('Copy');
  expect(card.told.join()).not.toContain('zz');
  expect(writtenState(h) + JSON.stringify([auditRows(h), logs.map((log) => log.mock.calls)])).not.toMatch(/zzf|\.pdf/);
});

test('K3-2: what the arguments cannot be is refused before Microsoft is asked anything', async () => {
  const { h, share } = await connectedSharing();
  const good = { action: 'copy', ...COPY.args };
  const replacing = { action: 'replace', ...REPLACE.args };
  for (const wrong of [
    { ...good, action: undefined },
    { ...good, action: 'zzmark' },
    { ...good, files: [] },
    { ...good, files: ['zzmark'] },
    { ...good, files: [...own('a', 'a')] },
    { ...good, folder: undefined },
    { ...good, folder: 'zzmark' },
    { ...good, replaces: `${LIBRARY}/lib-a` },
    { ...good, zzmark: 1 },
    { ...good, from_alias: 'zzmark' },
    { ...good, from_alias: 'work' },
    { ...replacing, from_alias: 'personal' },
    { ...replacing, folder: 'top' },
    { ...replacing, replaces: undefined },
    { ...replacing, replaces: 'zzmark' },
    { ...replacing, replaces: own('a')[0] },
    { ...replacing, files: own('a', 'b') },
  ]) {
    const refused = await share(wrong);
    expect(refused, JSON.stringify(wrong)).toMatchObject({ isError: true });
    expect(textOf(refused)).toMatch(/ Nothing was done\.$/);
    expect(textOf(refused)).not.toContain('zzmark');
  }
  expect(h.calls).toEqual([]);
});
