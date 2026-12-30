import { readdirSync, readFileSync } from 'node:fs';
import { join, sep } from 'node:path';
import { afterEach, expect, test, vi } from 'vitest';
import type { Harness } from '../helpers.js';
import { callNewer, FORM_AND_LINK, pathOfPage } from '../sample-box.js';
import { connectedAnswering, file, original, people } from '../sample-reply.js';
import { png, saveSignature } from '../sample-signature.js';
import { auditRows, callTool, codeIn } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

/** In every subject, text, name, address, file name and search word below. */
const MARK = /zzmark/i;

/** Everything in the state folder but the saved signatures. */
const keptState = (h: Harness) =>
  readdirSync(h.stateDir, { recursive: true, withFileTypes: true })
    .filter((entry) => entry.isFile() && !entry.parentPath.split(sep).includes('signatures'))
    .map((entry) => `${entry.name}\n${readFileSync(join(entry.parentPath, entry.name), 'utf8')}`)
    .join('\n');

test('T-H7: no subject, text, name, address, file name or search word is in the audit rows, the log or the state folder', async () => {
  const logs = (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) =>
    vi.spyOn(console, level).mockImplementation(() => undefined),
  );
  const message = original({
    subject: 'zzmark subject',
    from: people('zzmark.sender@sample.test')[0],
    toRecipients: people('zzmark.other@sample.test'),
    body: { contentType: 'text', content: 'zzmark earlier words' },
    attachments: [file('zzmark-file.pdf')],
  });
  const attachments = [{ name: 'zzmark notes.txt', text: 'zzmark written by Claude' }];
  const own = { alias: 'work', cc: ['zzmark.copy@sample.test'], bcc: ['zzmark.hidden@sample.test'], attachments };
  const calls = [
    ['cec_send_mail', { ...own, to: ['zzmark.to@sample.test'], subject: 'zzmark new', body: 'zzmark new words' }],
    ['cec_reply_mail', { ...own, message_id: message.id, all: true, text: 'zzmark reply words' }],
    ['cec_forward_mail', { ...own, message_id: message.id, to: ['zzmark.to@sample.test'], text: 'zzmark forward words' }],
  ] as const;
  let states = 0;
  for (const approvalBoxEnabled of [true, false]) {
    for (const spoiled of [false, true]) {
      const { h, token, browser } = await connectedAnswering(message, {
        approvalBoxEnabled,
        tamper: (draft) => void (spoiled && (draft.toRecipients = people('zzmark.extra@sample.test'))),
      });
      await saveSignature(browser, { text: 'zzmark signature', links: [['zzmark', 'https://zzmark.sample.test']], logo: png() });
      // One that is refused must not reach the log either.
      await saveSignature(browser, { text: 'zzmark', links: [['zzmark', 'javascript:zzmark']] });

      await callTool(h, token, 'cec_search_mail', { alias: 'work', words: 'zzmark', sender: 'zzmark.sender@sample.test' });
      await callTool(h, token, 'cec_read_mail', { alias: 'work', message_id: message.id });
      for (const [tool, args] of calls) {
        if (!approvalBoxEnabled) {
          const preview = await callTool(h, token, tool, args);
          expect(preview.text).toMatch(MARK);
          await callTool(h, token, tool, { ...args, confirm_code: codeIn(preview.text) });
          continue;
        }
        const ask = (reply = {}, more = {}) => callNewer(h, token, tool, { ...args, ...more }, reply);
        for (const action of ['accept', 'decline', 'cancel']) {
          // A file that Claude wrote never uses the box: it is in the draft and on the page below.
          const inBox = { attachments: [] };
          const asked = await ask({}, inBox);
          expect(asked.request?.message).toMatch(MARK);
          await ask({ action, state: asked.state }, inBox);
        }
        await ask({ capabilities: {} });
        const long = { [tool === 'cec_send_mail' ? 'body' : 'text']: 'zzmark long '.repeat(500) };
        const page = pathOfPage(await ask({ capabilities: FORM_AND_LINK }, long));
        expect(await (await browser.get(page)).text()).toMatch(MARK);
        await browser.post(page, { answer: 'send' });
      }
      expect(auditRows(h).some(({ outcome }) => outcome === 'done')).toBe(true);
      expect(auditRows(h).some(({ outcome }) => outcome === 'failed')).toBe(spoiled);
      expect(keptState(h)).not.toMatch(MARK);
      expect(JSON.stringify(auditRows(h))).not.toMatch(MARK);
      states += 1;
    }
  }
  expect(states).toBe(4);
  expect(JSON.stringify(logs.map((log) => log.mock.calls))).not.toMatch(MARK);
});
