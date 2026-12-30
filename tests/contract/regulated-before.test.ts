import { afterEach, expect, test, vi } from 'vitest';
import { GRAPH } from '../helpers.js';
import { callNewer, changesAt, FORM_AND_LINK, SENDING } from '../sample-box.js';
import { CARD } from '../sample-card.js';
import { TEXT_SENT } from '../sample-chat.js';
import { connectedRegulated, OLD_SWITCHES, onSampleAccounts, toolsFor } from '../sample-regulated.js';
import { quiet } from '../sample-hostile.js';
import { auditRows, callTool, codeIn } from '../sample-tools.js';

// The files in `snapshots` were written by the code at the end of fix round 2, 082747b. They change only with a ruling: the body of a Teams message with AD-159, and the words of the email tools with AD-163.

afterEach(() => {
  vi.restoreAllMocks();
});

const asFile = (value: unknown) => `${JSON.stringify(value, null, 2)}\n`;
/** No text of an email or a message goes into a snapshot, not even a made-up one. */
const withoutText = (text: string, args: object) =>
  Object.entries(args)
    .filter(([name]) => name === 'body' || name === 'text')
    .flatMap(([, words]) => [JSON.stringify(words).slice(1, -1), String(words)])
    // That of a Teams message goes to Microsoft as HTML, and has a name of its own, so that it shows wherever else it would be.
    .reduce((rest, words) => rest.replaceAll(words, 'TEXT'), text.replaceAll(TEXT_SENT, 'TEXT AS HTML'));
const withoutCode = (text: string) => text.replace(codeIn(text), 'CODE');

test('T-X2: with every new switch off the regulated copy lists the same tools with the same words, to every client', async () => {
  for (const [name, switches] of [['none', []], ['all', OLD_SWITCHES]] as const) {
    const { h, token } = await connectedRegulated(switches);
    const lists = { older: await toolsFor(h, token), card: await toolsFor(h, token, CARD), box: await toolsFor(h, token, FORM_AND_LINK) };
    await expect(asFile(lists)).toMatchFileSnapshot(`snapshots/regulated-tools-${name}.json`);
    expect(h.calls).toEqual([]);
  }
});

test('T-X2: it takes the same two approvals, with the same words and the same requests to Microsoft, whatever the client can show', async () => {
  quiet();
  const told: unknown[] = [];
  for (const { kind, tool, args, connect, made } of SENDING) {
    const { h, token } = await connect(onSampleAccounts(...OLD_SWITCHES));
    h.calls.length = 0;
    const asked = () =>
      h.calls
        .splice(0)
        .map(({ method, url, body }) => (url.startsWith(GRAPH) ? `${method} ${url.slice(GRAPH.length)} ${body}` : `pass for ${new URLSearchParams(body).get('scope')}`));
    const preview = await callTool(h, token, tool, args);
    expect(changesAt(h), kind).toEqual([]);
    const looks = asked();
    // Neither a box nor a card nor a page, also for a client that could show each.
    for (const capabilities of [FORM_AND_LINK, CARD]) {
      const again = await callNewer(h, token, tool, args, { capabilities });
      expect(again.request, kind).toBeUndefined();
      expect(withoutCode(again.text), kind).toBe(withoutCode(preview.text));
    }
    asked();
    const done = await callTool(h, token, tool, { ...args, confirm_code: codeIn(preview.text) });
    expect(changesAt(h), kind).toHaveLength(made);
    expect(auditRows(h).at(-1), kind).toMatchObject({ outcome: 'done', approval: 'code', confirmCodeUsed: true });
    // An invite carries an ID of its own each time.
    const masked = (all: string[]) => all.map((each) => withoutText(each, args).replace(/("transactionId":)"[\w-]{36}"/, '$1"ID"'));
    told.push({ kind, preview: withoutText(withoutCode(preview.text), args), looks: masked(looks), done, requests: masked(asked()) });
  }
  await expect(asFile(told)).toMatchFileSnapshot('snapshots/regulated-approvals.json');
});
