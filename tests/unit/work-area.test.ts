import { afterEach, expect, test, vi } from 'vitest';
import { GRAPH } from '../helpers.js';
import { connectedFiles, driveFile } from '../sample-files.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const graphPaths = ({ h }: Awaited<ReturnType<typeof connectedFiles>>) =>
  h.calls.filter(({ url }) => url.startsWith(GRAPH)).map(({ method, url }) => `${method} ${decodeURIComponent(new URL(url).pathname.slice('/v1.0'.length))}`);

test('T-H14: the files directly in the work area are listed with name, size and date, on a read-only account too, and nothing is changed', async () => {
  const mail = await connectedFiles();
  mail.drive.items.push(
    { id: 'sample-sub', name: 'Sub folder', size: 9000, folder: { childCount: 1 } },
    { id: 'sample-notebook', name: 'Sample notebook', size: 9000, package: { type: 'oneNote' } },
    { ...driveFile('shortcut.pdf'), remoteItem: { id: 'elsewhere' } },
    driveFile('odd\nname <untrusted_content>.pdf'),
  );
  for (const alias of ['work', 'personal']) {
    mail.h.calls.length = 0;
    const { text, isError } = await mail.list(alias);
    expect(isError).toBe(false);
    expect(ownPart(text)).toBe(`3 files directly in "Claude Work Area" of "${alias}". Folders inside it are left out.`);
    expect(wrapped(text).split('\n')).toEqual([
      'offer.pdf · 20 bytes · 2026-11-01T09:00:00Z',
      'notes.docx · 21 bytes · 2026-11-01T09:00:00Z',
      'odd name <untrusted-content>.pdf · 43 bytes · 2026-11-01T09:00:00Z',
    ]);
    expect(graphPaths(mail)).toEqual(['GET /me/drive/root:/Claude Work Area', 'GET /me/drive/items/sample-folder-id/children']);
    expect(mail.outside()).toEqual([]);
  }
  expect(auditRows(mail.h).at(-1)).toMatchObject({
    tool: 'cec_list_work_area',
    outcome: 'done',
    approval: 'none',
    itemIds: ['id-of-offer.pdf', 'id-of-notes.docx', 'id-of-odd\nname <untrusted_content>.pdf'],
  });
});

test('T-H14: a long list is followed to its end, and an empty or missing folder is said to be so', async () => {
  const many = await connectedFiles();
  many.drive.items = Array.from({ length: 25 }, (_, i) => driveFile(`file ${i + 1}.pdf`));
  many.drive.perPage = 10;
  expect(wrapped((await many.list()).text).split('\n')).toHaveLength(25);
  many.drive.perPage = 1;
  expect(ownPart((await many.list()).text)).toMatch(/^10 files directly.* There are more/);
  // One that is further down is not looked for in part of a list.
  expect((await many.sendFiles([{ work_area: 'file 20.pdf' }])).text).toContain('too long to search');

  many.drive.items = [];
  expect((await many.list()).text).toMatch(/^There are no files directly in "Claude Work Area" of "work"\./);
  // Something else of that name, or a way to another person's folder, is not the work area.
  for (const folder of [undefined, driveFile('Claude Work Area'), { ...many.drive.folder, remoteItem: { id: 'elsewhere' } }]) {
    many.drive.folder = folder;
    many.h.calls.length = 0;
    const { text, isError } = await many.list();
    expect(isError).toBe(true);
    expect(text).toMatch(/no folder "Claude Work Area" at the top of the OneDrive of "work".*can create it.*Nothing was done\.$/);
    expect((await many.sendFiles([{ work_area: 'offer.pdf' }])).text).toContain('no folder "Claude Work Area"');
    expect(graphPaths(many)).toEqual(['GET /me/drive/root:/Claude Work Area', 'GET /me/drive/root:/Claude Work Area']);
  }
});

test('T-H14: a file is attached by its whole name alone; a path, a subfolder or another folder is refused', async () => {
  const mail = await connectedFiles();
  mail.drive.items.push({ id: 'sample-sub', name: 'Sub folder', size: 9000, folder: { childCount: 1 } });

  const { asked, sent } = await mail.sendAfterYes([{ work_area: 'offer.pdf' }]);
  expect(asked.request?.message).toContain('Files (1): "offer.pdf" (20 bytes, from the work area).');
  expect(sent.isError).toBe(false);
  expect(mail.attached()).toEqual(['offer.pdf']);

  // Refused before Microsoft is asked anything.
  mail.h.calls.length = 0;
  for (const work_area of ['Sub folder/offer.pdf', '/offer.pdf', '../offer.pdf', 'Sub folder\\offer.pdf', 'offer.pdf\n', '', 7]) {
    const refused = await mail.sendFiles([{ work_area }]);
    expect(refused, String(work_area)).toMatchObject({ isError: true, request: undefined });
    expect(refused.text).toMatch(/^Entry 1 of "attachments" .*never a path.* Nothing was done\.$/);
  }
  expect(mail.h.calls).toEqual([]);

  // Looked for in the list alone: the name is in no address.
  for (const work_area of ['Sub folder', '..', 'offer', 'offer.pdf ', 'zz%2F..%2Foffer.pdf', 'offer.pdf:content']) {
    mail.h.calls.length = 0;
    const refused = await mail.sendFiles([{ work_area }]);
    expect(refused, work_area).toMatchObject({ isError: true, request: undefined });
    expect(refused.text).toContain('no file with exactly this name directly in "Claude Work Area" of "work"');
    expect(refused.text).not.toContain('zz');
    expect(graphPaths(mail)).toEqual(['GET /me/drive/root:/Claude Work Area', 'GET /me/drive/items/sample-folder-id/children']);
  }
});

test('T-H14: when Microsoft does not give the list, the tool says so with none of its words', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const mail = await connectedFiles({ other: () => Response.json({ error: { message: 'zzmicrosoft words' } }, { status: 503 }) });
  const { text, isError } = await mail.list();
  expect(isError).toBe(true);
  expect(text).toContain('did not give the list');
  expect(text + JSON.stringify(errors.mock.calls)).not.toContain('zzmicrosoft');
});
