import { execFileSync } from 'node:child_process';
import { chmodSync, cpSync, mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, expect, test, vi } from 'vitest';
import { connectClaude, listAccounts, openBrowser } from '../browser.js';
import { config, harness, OBJECT_ID, PERSONAL_OBJECT_ID, PERSONAL_TENANT, TENANT } from '../helpers.js';
import { textOf } from '../sample-card.js';
import { connectedFinding, folder, forThoseWithAccess, WORK_DRIVE, item, LIBRARY, owner, PERSONAL_DRIVE, sharingLink } from '../sample-finding.js';
import { connectedLinks } from '../sample-links.js';
import { connectedReading, ownPart, sampleMessage, wrapped } from '../sample-reading.js';
import { auditRows, callTool, codeIn, connectedMailbox, sampleMailbox } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const quiet = () => vi.spyOn(console, 'error').mockImplementation(() => undefined);
const WORK_ID = `${TENANT}.${OBJECT_ID}`;
const PERSONAL_ID = `${PERSONAL_TENANT}.${PERSONAL_OBJECT_ID}`;

test('T-M16: the four messages that Claude shows are word for word those of AD-129', async () => {
  quiet();
  const { h, box, tool } = await connectedMailbox();
  expect((await tool('cec_test_read', {})).text).toBe(
    `No account alias was given.\n${config.connectorScope}\nLinked: work, personal. Nothing was done.`,
  );
  const send = { alias: 'work', draft: 'sample-draft-1' };
  const confirm_code = codeIn((await tool('cec_test_send', send)).text);
  await tool('cec_test_send', { ...send, confirm_code });
  expect((await tool('cec_test_send', { ...send, confirm_code })).text).toBe(
    'From: sample work sign-in name (work)\nThat confirm code was used, has expired or is not for this exact action. Call again without a code for a new preview. Nothing was done.',
  );
  box.failure = new Error('zzfailure');
  expect((await tool('cec_test_read', { alias: 'work' })).text).toBe(
    'The tool failed. If it was making a change, part of it may be done: check before trying again.',
  );
  const audit = join(h.stateDir, 'audit');
  const day = join(audit, new Date().toISOString().slice(0, 10));
  for (const each of [day, audit]) chmodSync(each, 0o500);
  try {
    expect(await tool('cec_test_read', { alias: 'work' })).toEqual({ isError: true, text: 'The audit log cannot be written. Nothing was done.' });
  } finally {
    for (const each of [audit, day]) chmodSync(each, 0o700);
  }
});

test('T-M16: an unlink that fails at the place of the sign-in says so on a page of its own, and the account stays as it was', async () => {
  const errors = quiet();
  let isDown = true;
  const vault = new Map<string, string>();
  const h = await harness({
    sendEnabled: true,
    secrets: {
      get: async (name) => vault.get(name) ?? '',
      set: async (name, value) => void vault.set(name, value),
      delete: async (name) => (isDown ? Promise.reject(new Error('zzvault words')) : void vault.delete(name)),
    },
  });
  const browser = openBrowser(h);
  const token = await connectClaude(h, browser, 'work');
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'off' });
  const before = await listAccounts(h, token);

  const failed = await browser.post('/accounts/unlink', { alias: 'work' });
  expect(failed.status).toBe(500);
  expect(failed.headers.get('content-type')).toMatch(/^text\/html/);
  const page = await failed.text();
  expect(page).toContain('<title>The account is still linked</title>');
  expect(page).toContain('<h1>The account is still linked</h1>');
  expect(page).toContain(
    '<p>The place where its sign-in is kept did not answer, so "work" was not unlinked. Its signatures and settings are as they were. Try again in a few minutes.</p>',
  );
  expect(page).toMatch(/<a class="button primary" href="\/accounts">Back to Linked accounts<\/a>/);
  expect(page + JSON.stringify(errors.mock.calls)).not.toContain('zzvault');
  expect(errors).toHaveBeenCalledTimes(1);
  expect(await listAccounts(h, token)).toBe(before);
  expect(vault.size).toBe(1);

  isDown = false;
  const done = await browser.post('/accounts/unlink', { alias: 'work' });
  expect([done.status, done.headers.get('location')]).toEqual([303, '/accounts']);
  expect(vault.size).toBe(0);
});

test('T-M16: how much a folder on personal holds is asked of the folder itself where the list gives no number or none', async () => {
  quiet();
  const { stub, find, asked } = await connectedFinding();
  const lookedUp = () => asked().filter((path) => path.endsWith('/items/home-folder')).length;
  const real = folder(PERSONAL_DRIVE, 'home-folder', 'Home', { folder: { childCount: 7 } });
  const listed = (childCount?: number) => ({ ...real, folder: { childCount } });
  const holds = async (args: Record<string, unknown>) => /^Holds: (.*) · Changed/m.exec(wrapped((await find({ alias: 'personal', ...args })).text))?.[1];
  stub.known.push(real);
  for (const [childCount, looks] of [[undefined, 1], [0, 1], [7, 0]] as const) {
    for (const args of [{ words: 'home' }, { folder: 'top' }]) {
      stub.found.personal = [listed(childCount)];
      stub.children.set('top', 'folder' in args ? [listed(childCount)] : []);
      const before = lookedUp();
      expect(await holds(args), `${childCount} ${JSON.stringify(args)}`).toBe('7');
      expect(lookedUp() - before).toBe(looks);
    }
  }
  // Without an answer the folder is listed all the same.
  stub.children.set('top', [listed()]);
  for (const answer of [() => new Response('zzmicrosoft', { status: 503 }), () => Response.json(listed()), () => new Response(null, { status: 404 })]) {
    stub.instead = (_, path) => (path.endsWith('/items/home-folder') ? answer() : undefined);
    expect(await holds({ folder: 'top' })).toBe('Microsoft does not say');
  }
});

test('T-M16: an Office file in SharePoint is told with its site, though its address only opens it', async () => {
  const { stub, find } = await connectedFinding();
  stub.found.work = [];
  const opens = (address: string, path: string | undefined = `/drives/${LIBRARY}/root:/Offers/New%20ones`) =>
    item(LIBRARY, 'office', 'offer.docx', {
      webUrl: `https://sample.sharepoint.com${address}`,
      parentReference: { driveId: LIBRARY, driveType: 'documentLibrary', id: 'p', path },
    });
  const query = '?sourcedoc=%7Bsample%7D&file=offer.docx&action=default';
  for (const [entry, place] of [
    [opens(`/sites/Sales%20team/_layouts/15/Doc.aspx${query}`), 'SharePoint: /sites/Sales team, folder /Offers/New ones'],
    [opens(`/:w:/r/sites/Sales/_layouts/15/Doc.aspx${query}`), 'SharePoint: /sites/Sales, folder /Offers/New ones'],
    [opens(`/_layouts/15/Doc.aspx${query}`), 'SharePoint: /, folder /Offers/New ones'],
    [{ ...opens(`/sites/Sales/_layouts/15/Doc.aspx${query}`), parentReference: { driveId: LIBRARY, driveType: 'documentLibrary' } }, 'SharePoint: /sites/Sales'],
    // An address that names the folder already is told as before.
    [item(LIBRARY, 'plain', 'offer.pdf'), 'SharePoint: /sites/Sales/Shared Documents/Offers'],
  ] as const) {
    stub.children.set('library-folder', [entry]);
    stub.known = [folder(LIBRARY, 'library-folder', 'Contracts')];
    const { text } = await find({ alias: 'work', folder: `${LIBRARY}/library-folder` });
    expect(/^Place: (.*)$/m.exec(wrapped(text))?.[1]).toBe(place);
    expect(ownPart(text)).not.toContain('Sales');
  }
});

test('T-M16: a folder that Microsoft does not name is told in words that make a sentence', async () => {
  const { stub, access, endLink, linksOf } = await connectedLinks();
  const file = `${WORK_DRIVE}/a`;
  const unnamed = 'comes from a folder above the file, which Microsoft does not name';
  for (const list of [
    [owner(WORK_DRIVE, { inheritedFrom: {} }), forThoseWithAccess({ scope: 'organization' })],
    [owner(WORK_DRIVE), sharingLink('link-above', { inheritedFrom: {} })],
  ]) {
    stub.access.set('a', list);
    expect(wrapped((await access({ file })).text)).toMatch(new RegExp(`2\\. Sharing link .* · ${unnamed} · Link ID: `));
    const [link] = await linksOf({ file });
    expect(wrapped(textOf(await endLink({ file, link })))).toBe(`This link ${unnamed}.`);
  }
  stub.access.set('a', [owner(WORK_DRIVE), sharingLink('link-above', { inheritedFrom: { path: `/drives/${WORK_DRIVE}/root:/Above` } })]);
  expect(wrapped((await access({ file })).text)).toContain('comes from the folder "/Above"');
  const [link] = await linksOf({ file });
  expect(wrapped(textOf(await endLink({ file, link })))).toBe('This link comes from the folder "/Above".');
});

test('T-M16: in a conversation a sender given as an internal code comes out as name and address, and no form of the code is shown', async () => {
  quiet();
  const from = (name: unknown, address: unknown) => ({ from: { emailAddress: { name, address } } });
  const codes = [
    '/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP/CN=RECIPIENTS/CN=SAMPLE-CODE',
    "'/o=ExchangeLabs/ou=Exchange Administrative Group/cn=Recipients/cn=sample-code'",
    'EX:/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP/CN=RECIPIENTS/CN=SAMPLE-CODE',
    'IMCEAEX-_O=EXCHANGELABS_OU=EXCHANGE+20ADMINISTRATIVE+20GROUP_CN=RECIPIENTS_CN=SAMPLE-CODE@own.test',
  ];
  const senders = (text: string) => [...text.matchAll(/^From: (.*)$/gm)].map(([, sender]) => sender);
  for (const code of codes) {
    let known = true;
    const { search, read, asked } = await connectedReading([1, 2].map((number) => sampleMessage(number, from('Sample Inside', code))), {
      graph: ({ url }) => {
        // Only the sender by itself, as the second look asks for it.
        if (!decodeURIComponent(url).includes('$select=id,from')) return undefined;
        return Response.json({ id: 'x', ...from('Sample Inside', known ? 'inside@own.test' : code) });
      },
    });
    const answers = [() => search({ words: 'offer' }), () => read({ conversation: true })];
    for (const answer of answers) {
      const before = asked().length;
      expect(senders((await answer()).text), code).toEqual(Array(2).fill('Sample Inside <inside@own.test>'));
      // The same code only once.
      expect(asked().slice(before).filter(({ query }) => query.$select === 'id,from')).toHaveLength(1);
    }
    known = false;
    for (const answer of [...answers, () => read()]) {
      const { text } = await answer();
      expect(new Set(senders(text)), code).toEqual(new Set(['Sample Inside (address not given)']));
      expect(text).not.toMatch(/sample-code|exchangelabs/i);
    }
  }
});

test('T-M16: every new audit row has the Microsoft account ID of the person, whatever the call was and however it ended', async () => {
  quiet();
  const { h, browser, token, box, tool } = await connectedMailbox();
  await listAccounts(h, token);
  await tool('cec_test_read', { alias: 'work' });
  await tool('cec_test_read', { alias: 'personal' });
  await tool('cec_test_read', { alias: 'zzother' });
  await tool('zztool', {});
  await tool('cec_test_send', { alias: 'personal', draft: 'x' });
  box.failure = new Error('sample');
  await tool('cec_test_read', { alias: 'work' });
  const rows = auditRows(h);
  expect(rows).toHaveLength(7);
  // The work account ties a row to somebody in the firm's directory, also a row about the personal one.
  expect(new Set(rows.map(({ microsoftAccount }) => microsoftAccount))).toEqual(new Set([WORK_ID]));

  box.failure = undefined;
  // Without the work account it is the one that is left, and without any there is none to give.
  await browser.post('/accounts/unlink', { alias: 'work' });
  await tool('cec_test_read', { alias: 'personal' });
  expect(auditRows(h).at(-1)).toMatchObject({ alias: 'personal', microsoftAccount: PERSONAL_ID });
  await browser.post('/accounts/unlink', { alias: 'personal' });
  await tool('cec_test_read', { alias: 'personal' });
  expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'refused-alias', microsoftAccount: null });
});

test('T-M16: another person has their own ID in the row', async () => {
  const { tools } = sampleMailbox();
  const h = await harness({ tools });
  const first = await connectClaude(h, openBrowser(h), 'work');
  const other = '55555555-5555-4555-8555-555555555555';
  Object.assign(h.idToken, { oid: other });
  const second = await connectClaude(h, openBrowser(h), 'work');
  for (const token of [first, second]) await callTool(h, token, 'cec_test_read', { alias: 'work' });
  expect(auditRows(h).map(({ microsoftAccount }) => microsoftAccount)).toEqual([WORK_ID, `${TENANT}.${other}`]);
});

test('T-M16: the export in the runbook reads an old row as before, next to a new one', async () => {
  const { h, tool } = await connectedMailbox();
  await tool('cec_test_read', { alias: 'work' });
  const runbook = readFileSync(new URL('../../docs/runbook.md', import.meta.url), 'utf8');
  const script = /node -e '\n(\s*const \{ readdirSync[^']*)'/.exec(runbook)?.[1] ?? '';
  const folder = mkdtempSync(join(tmpdir(), 'cec-export-'));
  cpSync(join(h.stateDir, 'audit'), join(folder, 'audit'), { recursive: true });
  mkdirSync(join(folder, 'audit', '2026-01-02'));
  const old = { time: '2026-01-02T03:04:05.000Z', user: 'sample-user', tool: 'cec_send_mail', alias: 'work', itemIds: ['a', 'b'], outcome: 'done', confirmCodeUsed: true, approval: 'code' };
  writeFileSync(join(folder, 'audit', '2026-01-02', '03-04-05.000Z-sample.json'), JSON.stringify(old));
  expect(execFileSync(process.execPath, ['-e', script], { cwd: folder, encoding: 'utf8' })).toBe('2 rows\n');
  const [head, first, second] = readFileSync(join(folder, 'audit.csv'), 'utf8').split('\n');
  // The columns that were there keep their places.
  expect(head).toBe('"time","user","alias","fromAlias","tool","itemIds","outcome","confirmCodeUsed","approval","microsoftAccount"');
  expect(first).toBe('"2026-01-02T03:04:05.000Z","sample-user","work","","cec_send_mail","a,b","done","true","code",""');
  expect(second).toMatch(new RegExp(`"cec_test_read","sample-item-1","done","false","none","${WORK_ID}"$`));
});
