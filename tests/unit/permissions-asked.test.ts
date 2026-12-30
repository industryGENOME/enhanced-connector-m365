import { expect, test } from 'vitest';
import { PERMISSION_ROWS } from '../../src/microsoft/permissions.js';
import { pathOfPage, SENDING } from '../sample-box.js';
import { connectedFiles, LINK } from '../sample-files.js';
import { file, original, ORIGINAL_ID } from '../sample-reply.js';
import { callTool, codeIn } from '../sample-tools.js';

const SEND = 'Mail.ReadWrite Mail.Send';
const MAIL = 'Mail.ReadWrite';
/** For the mailbox's time zone, which an answer needs. */
const SETTINGS = 'MailboxSettings.ReadWrite';

test('T-H24: each pass asks for mail for mail, for files only when a file in OneDrive is involved, and for nothing else', async () => {
  for (const [alias, files] of [
    ['work', 'Files.ReadWrite.All'],
    ['personal', 'Files.ReadWrite'],
  ] as const) {
    const mail = await connectedFiles({ message: original({ attachments: [file('earlier.pdf')] }) });
    await mail.setReadOnly('personal', 'off');
    const { h, browser, scopes, sendFiles, reply, forward, list } = mail;
    const asked = async (work: () => Promise<unknown>) => {
      h.calls.length = 0;
      await work();
      return scopes();
    };
    const both = (ask: (answer?: { action: string; state?: string }) => ReturnType<typeof sendFiles>) => async () => {
      const first = await ask();
      // A file that Claude wrote is approved on the page.
      if (first.request?.url) await browser.post(pathOfPage(first), { answer: 'send' });
      const answer = await ask({ action: 'accept', state: first.state });
      expect(answer.isError).toBe(false);
    };
    const email = (attachments: unknown) => both((answer) => sendFiles(attachments, answer, { alias }));
    const read = (tool: string, args: object) => () => callTool(h, mail.token, tool, { alias, ...args });

    expect(await asked(read('cec_search_mail', {}))).toEqual([MAIL]);
    expect(await asked(read('cec_read_mail', { message_id: ORIGINAL_ID }))).toEqual([MAIL]);
    expect(await asked(() => list(alias))).toEqual([files]);
    expect(await asked(email(undefined))).toEqual([SEND]);
    expect(await asked(email([{ name: 'sample.txt', text: 'x' }]))).toEqual([SEND]);
    expect(await asked(email([{ message_id: ORIGINAL_ID, name: 'earlier.pdf' }]))).toEqual([MAIL, MAIL, SEND]);
    // Once before the box, and after the yes once to look again and once to fetch it. Never mail and files in one.
    for (const attachment of [{ work_area: 'offer.pdf' }, { link: LINK }]) {
      expect((await asked(email([attachment]))).toSorted()).toEqual([files, files, files, SEND]);
    }
    expect(await asked(both((answer) => reply({ alias }, answer)))).toEqual([MAIL, MAIL, SEND, SETTINGS]);
    expect(await asked(both((answer) => forward({ alias }, answer)))).toEqual([MAIL, MAIL, SEND, SETTINGS]);
    expect((await asked(both((answer) => forward({ alias, attachments: [{ work_area: 'offer.pdf' }] }, answer)))).toSorted()).toEqual(
      [files, files, files, MAIL, MAIL, SEND, SETTINGS].toSorted(),
    );
    // A draft needs no permission to send.
    expect((await asked(() => sendFiles([{ work_area: 'offer.pdf' }], { capabilities: {} }, { alias }))).toSorted()).toEqual([files, files, MAIL]);
  }
});

test('T-H24: no tool asks for a permission outside the approved list, and none but those with a file asks for files', async () => {
  const approved = PERMISSION_ROWS.map(({ scope }) => scope);
  for (const { tool, args, connect } of SENDING) {
    const { h, token } = await connect();
    const { text } = await callTool(h, token, tool, args);
    await callTool(h, token, tool, { ...args, confirm_code: codeIn(text) });
    const asked = h.calls
      .filter(({ url }) => url.startsWith('https://login.microsoftonline.com/'))
      .flatMap(({ body }) => (new URLSearchParams(body).get('scope') ?? '').split(' '))
      .map((scope) => scope.replace('https://graph.microsoft.com/', ''));
    expect(asked.length, tool).toBeGreaterThan(0);
    for (const scope of asked) {
      expect(approved).toContain(scope);
      expect(scope).not.toMatch(/^(Files|Sites)\./);
    }
  }
});
