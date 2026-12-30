import { expect, test } from 'vitest';
import { driveFile, LINK, MB } from '../sample-files.js';
import { BY_CLAUDE, COPY, INSIDE, LIBRARY, LINKED, OF_EMAIL, ONE_DRIVE, OUTSIDE, OWN_LINK, withLinked } from '../sample-ways.js';

const PLACES = [
  [LIBRARY, 'from SharePoint'],
  [ONE_DRIVE, 'from OneDrive'],
  [{ ...ONE_DRIVE, driveType: 'personal' }, 'from OneDrive'],
  [{ driveId: 'sample-drive-id' }, 'from Microsoft 365'],
  [{ driveId: 'sample-drive-id', driveType: 'something new' }, 'from Microsoft 365'],
  [undefined, 'from Microsoft 365'],
] as const;

/**
 * What stands beside the name of a file in the list, and the words on how it goes. Not the buttons, and not why it goes
 * that way. The text of the email above the list can name it too.
 */
const labelIn = (text: string, name: string) =>
  text.slice(text.lastIndexOf(name) + name.length).split(/Attached copy|Link to the file \(|Link to the file|Goes as: |Recommended: /)[0];

test('T-U6: the card says where a file is kept, however it was named to the connector', async () => {
  for (const [place, label] of PLACES) {
    const mail = await withLinked(place);
    mail.drive.items = [driveFile('offer.pdf', { parentReference: place })];
    const card = await mail.open(await mail.prepare({ attachments: [LINKED, { work_area: 'offer.pdf' }] }));
    expect(labelIn(card.text(), 'linked.xlsx')).toMatch(new RegExp(`^ \\d+ bytes, ${label}$`));
    expect(labelIn(card.text(), 'offer.pdf')).toMatch(new RegExp(`^ \\d+ bytes, ${label}$`));
    expect(card.text()).not.toMatch(/a link\b(?!:)|Claude Work Area/);
  }
});

test('T-U6: a file of an email and one by Claude are named as before', async () => {
  const mail = await withLinked(LIBRARY);
  const card = await mail.open(await mail.prepare({ attachments: [OF_EMAIL, BY_CLAUDE] }));
  expect(labelIn(card.text(), 'contract.pdf')).toContain(', an earlier email');
  expect(labelIn(card.text(), 'note.txt')).toContain(', written by Claude');
});

test('T-U6: the word link is in the label only when the file goes as one, before and after a switch', async () => {
  for (const { to, starts, other } of [
    { to: [OUTSIDE], starts: 'copy', other: OWN_LINK },
    { to: [INSIDE], starts: 'link', other: COPY },
  ]) {
    const mail = await withLinked(LIBRARY);
    const card = await mail.open(await mail.prepare({ to, attachments: [LINKED] }));
    const expectWay = (way: string) => {
      const label = labelIn(card.text(), 'linked.xlsx') ?? '';
      expect(label).toMatch(/^ \d+ bytes, from SharePoint/);
      expect(/link/i.test(label), way).toBe(way === 'link');
      expect(card.text().includes('Goes as a link')).toBe(way === 'link');
    };
    expectWay(starts);
    await card.press(starts === 'copy' ? other : `${other} (recommended)`);
    if (starts === 'link') await card.press(COPY);
    expectWay(starts === 'copy' ? 'link' : 'copy');
    await card.press('Send');
    expect(mail.box.sent).toBe(true);
    expect(mail.attached().includes('linked.xlsx')).toBe(starts === 'link');
  }
});

test('T-U6: a file that is too large says that it goes as a sharing link, and where it is kept', async () => {
  const mail = await withLinked(ONE_DRIVE, { size: 60 * MB });
  const card = await mail.open(await mail.prepare({ attachments: [{ link: LINK }], share_large_files: true }));
  expect(labelIn(card.text(), 'linked.xlsx')).toMatch(/^ 60\.0 MB, from OneDriveSent as a link: /);
});
