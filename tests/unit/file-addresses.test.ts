import { afterEach, expect, test, vi } from 'vitest';
import { connectedFiles, DOWNLOAD, driveFile, LINK, manyBytes, MB, UPLOAD } from '../sample-files.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const quiet = () => vi.spyOn(console, 'error').mockImplementation(() => undefined);

test('T-H22: files are fetched and uploaded without our pass, over https, and never sent on to another address', async () => {
  const mail = await connectedFiles();
  mail.drive.items = [driveFile('large.bin', {}, manyBytes(4 * MB))];
  const { sent } = await mail.sendAfterYes([{ work_area: 'large.bin' }, { link: LINK }]);
  expect(sent.isError).toBe(false);
  const outside = mail.outside();
  expect(outside.map(({ method, url }) => `${method} ${new URL(url).hostname}`)).toEqual([
    'GET sample-my.sharepoint.com',
    'PUT outlook.office.com',
    'PUT outlook.office.com',
    'GET sample-my.sharepoint.com',
  ]);
  for (const { headers, redirect, limited, url } of outside) {
    expect(headers.has('authorization')).toBe(false);
    expect(headers.has('cookie')).toBe(false);
    expect(JSON.stringify([...headers]) + url).not.toContain('sample-microsoft');
    expect(redirect).toBe('error');
    expect(limited).toBe(true);
  }
});

test('T-H22: each of the listed hosts is used for a download', async () => {
  for (const host of ['sample.sharepoint.com', 'a.b.1drv.com', 'public.sample.files.onedrive.com', 'my.microsoftpersonalcontent.com']) {
    const mail = await connectedFiles();
    mail.drive.items = [driveFile('offer.pdf', { [DOWNLOAD]: `https://${host}/sample` })];
    expect((await mail.sendAfterYes([{ work_area: 'offer.pdf' }])).sent.isError, host).toBe(false);
    expect(mail.outside().map(({ url }) => url)).toEqual([`https://${host}/sample`]);
  }
});

const WRONG = [
  ['https://files.sample.test/x', 'files.sample.test'],
  ['https://sharepoint.com/x', 'sharepoint.com'],
  ['https://samplesharepoint.com/x', 'samplesharepoint.com'],
  ['https://x.sharepoint.com.sample.test/x', 'x.sharepoint.com.sample.test'],
  ['https://sample.test/x.sharepoint.com', 'sample.test'],
  ['https://x.sharepoint.com@sample.test/zzpath', 'sample.test'],
  ['https://user:word@x.sharepoint.com/zzpath', 'x.sharepoint.com'],
  ['http://x.sharepoint.com/zzpath', 'x.sharepoint.com'],
  ['https://x.sharepoint.com:8443/zzpath', 'x.sharepoint.com'],
  ['https://127.0.0.1/zzpath', '127.0.0.1'],
  ['zzpath', undefined],
  [undefined, undefined],
] as const;

test('T-H22: another download address is refused before any request to it, nothing is sent, and the host name alone is logged', async () => {
  // Outlook's own addresses are for uploads alone. Microsoft names the address only once the file is asked for, which
  // is after the yes. An empty address stands for none.
  for (const [address, host] of [...WRONG.map(([wrong, name]) => [wrong ?? '', name] as const), [UPLOAD, 'outlook.office.com']] as const) {
    const errors = quiet();
    const mail = await connectedFiles();
    mail.drive.items = [driveFile('offer.pdf', { [DOWNLOAD]: address })];
    const { sent } = await mail.sendAfterYes([{ work_area: 'offer.pdf' }]);
    expect(sent.isError, address).toBe(true);
    expect(sent.text).toContain('File 1 of 1 is missing');
    expect(mail.box.sent).toBe(false);
    expect(mail.outside()).toEqual([]);
    const log = JSON.stringify(errors.mock.calls);
    if (host) expect(log).toContain(host);
    expect(log + sent.text).not.toMatch(/zzpath|word|sample=1|https?:/);
    errors.mockRestore();
  }
});

test('T-H22: another upload address is refused before any request to it, and nothing is sent', async () => {
  const errors = quiet();
  // OneDrive's addresses are for downloads alone.
  for (const address of [...WRONG.map(([wrong]) => wrong), 'https://x.sharepoint.com/zzpath', 'https://x.outlook.office.com/zzpath']) {
    const mail = await connectedFiles();
    mail.drive.items = [driveFile('large.bin', {}, manyBytes(3 * MB))];
    mail.drive.uploadUrl = address;
    const { sent } = await mail.sendAfterYes([{ work_area: 'large.bin' }]);
    expect(sent.isError, String(address)).toBe(true);
    expect(sent.text).toContain('File 1 of 1 is missing');
    expect(mail.outside().map(({ method }) => method)).toEqual(['GET']);
    expect(mail.box.sent).toBe(false);
  }
  const log = JSON.stringify(errors.mock.calls);
  expect(log).toContain('files.sample.test');
  expect(log).not.toMatch(/zzpath|word|https?:/);
}, 20_000);
