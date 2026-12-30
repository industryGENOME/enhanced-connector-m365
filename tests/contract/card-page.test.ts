import { expect, test } from 'vitest';
import { cardPage, connectedCardFiles } from '../sample-card.js';
import { driveFile } from '../sample-files.js';
import { file, original } from '../sample-reply.js';
import { saveSignature } from '../sample-signature.js';

/** Any way for a page to reach another address, or to turn text into page code. */
const NEVER =
  /https?:|\/\/[a-z]|fetch\(|src=|href|XMLHttpRequest|WebSocket|sendBeacon|innerHTML|outerHTML|insertAdjacent|document\.write|eval\(|createContextualFragment/;

test('T-J10: the page names no outside address, and page code from anywhere shows as plain text', async () => {
  const code = '<img src=x onerror=alert(1)><script>alert(2)</script>';
  const message = original({
    subject: `subject ${code}`,
    from: { emailAddress: { name: `name ${code}`, address: 'sender@sample.test' } },
    body: { contentType: 'text', content: `earlier ${code}` },
    attachments: [file(`forwarded ${code}.pdf`)],
  });
  const mail = await connectedCardFiles({ message });
  expect(await cardPage(mail.h, mail.token)).not.toMatch(NEVER);

  await saveSignature(mail.browser, { text: `signed ${code}` });
  mail.drive.linked = driveFile(`linked ${code}.pdf`);
  const attachments = [{ link: mail.link }, { name: 'note.txt', text: `written ${code}` }];
  const forward = await mail.open(await mail.prepareForward({ text: `new ${code}`, attachments, signature: 'Default' }));
  await forward.press('Show');
  await forward.press('View');
  for (const words of ['new', 'subject', 'name', 'earlier', 'forwarded', 'linked', 'written', 'signed']) {
    expect(forward.text()).toContain(`${words} ${code}`);
  }
  const email = await mail.open(await mail.prepare({ subject: `typed ${code}` }));
  expect(email.text()).toContain(`typed ${code}`);
  for (const { main } of [forward, email]) {
    for (const tag of ['script', 'img', 'a', 'iframe', 'form']) expect(main.all(tag)).toEqual([]);
  }
});
