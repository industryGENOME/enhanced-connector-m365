import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { connectClaude, openBrowser } from '../browser.js';
import type { Harness } from '../helpers.js';
import { callNewer } from '../sample-box.js';
import { callCard, CARD, cardOf, keyOf, textOf, type Answer } from '../sample-card.js';
import { everyTool, running } from '../sample-copy.js';
import { toolsFor } from '../sample-regulated.js';
import { told } from '../sample-dishonest.js';
import { WORK_DRIVE } from '../sample-finding.js';
import { quiet } from '../sample-hostile.js';
import { pathIn, requestIn, wordsOf } from '../sample-page.js';
import { connectedSaving, shaOf } from '../sample-saving.js';
import { NEEDS_PRESS } from '../sample-press.js';

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.parse('2026-11-02T09:00:00Z') });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const FILE = Buffer.from('sample content');

/** Somebody else who uses the same copy, with the same alias for an account of their own. */
async function otherPerson(h: Harness) {
  h.idToken.oid = '66666666-6666-4666-8666-666666666666';
  const browser = openBrowser(h);
  const token = await connectClaude(h, browser, 'work');
  delete h.idToken.oid;
  return { browser, token };
}

describe('T-X13: one person and one account at a time', () => {
  test('T-X13: for every tool an unknown or wrong account name ends in an error, before Microsoft or a stored sign-in is asked', async () => {
    quiet();
    const { h, token } = await running(everyTool());
    const tools = (await toolsFor(h, token, CARD)).map(({ name }) => name).filter((name) => !['cec_list_accounts', 'cec_card_press', 'cec_card_show'].includes(name));
    expect(tools.length).toBeGreaterThan(30);
    for (const name of tools) {
      for (const alias of ['work', 'the regulated copy', 'regulated ', '', '__proto__', 'constructor', '*', null, 0, true, ['regulated'], { alias: 'regulated' }, undefined]) {
        const { isError, content } = (await running(callCard(h, token, name, { alias }))) as Answer;
        expect([isError, content[0]?.text], `${name} ${JSON.stringify(alias)}`).toEqual([true, expect.stringMatching(/^No account .*Nothing was done\.$/s)]);
      }
    }
    expect([h.calls, h.vaultCalls]).toEqual([[], []]);
  });

  test.each(NEEDS_PRESS)('T-X13: $what: the card, the page, the request and its outcome are of one person and one account', async ({ tool, ready }) => {
    quiet();
    const { h, token, call } = await running(ready());
    const other = await running(otherPerson(h));
    h.calls.length = 0;
    const key = keyOf(await running(callCard(h, token, tool, call)));
    const asked = await running(callNewer(h, token, tool, call, { capabilities: {} }));
    h.calls.length = 0;
    const theirs = cardOf(h, other.token);
    for (const answer of [await running(theirs.show(key)), ...(await Promise.all(['send', 'draft', 'discard'].map((button) => running(theirs.press(key, button)))))]) {
      expect([textOf(answer), answer.isError]).toEqual(['This did not come from a card that is waiting for this person. Nothing was done.', true]);
      expect([answer.structuredContent, answer._meta?.['cec/key']]).toEqual([undefined, undefined]);
    }
    const path = pathIn(asked);
    for (const by of [other.browser, openBrowser(h)]) {
      for (const page of [await by.get(path), await by.post(path, { answer: 'send' }), await by.post(path, { answer: 'dont-send' })]) {
        expect(wordsOf(await page.text())).not.toMatch(/sample\.test|Subject|sample work sign-in name/);
      }
    }
    const status = (as: string, alias: string, more = {}) => running(callNewer(h, as, 'cec_approval_status', { alias, request: requestIn(asked), ...more }, { capabilities: {} }));
    const unknown = (await status(other.token, 'work')).text;
    // The same words as for one that was never there, and another account of the person does not know it either.
    expect(unknown).toBe((await running(callNewer(h, token, 'cec_approval_status', { alias: 'work', request: 'sample-never-there' }, { capabilities: {} }))).text);
    for (const [as, alias] of [[other.token, 'work'], [token, 'personal']] as const) expect((await status(as, alias, { withdraw: true })).text).not.toContain('was withdrawn');
    expect(h.calls).toEqual([]);
    // It is all still there for the person themselves.
    expect((await running(cardOf(h, token).show(key))).isError).toBeUndefined();
    expect((await status(token, 'work')).text).not.toBe(unknown);
  });

  test('T-X13: a job and an upload are of one person and one account', async () => {
    quiet();
    const files = await running(connectedSaving());
    const { h, token, tool } = files;
    const other = await running(otherPerson(h));
    const { job } = await running(files.addressFor(FILE));
    const copied = await running(tool('cec_copy_files', { alias: 'work', files: [`${WORK_DRIVE}/a`], folder: `${WORK_DRIVE}/to` }));
    const copyJob = /"job" ([\w-]{36})/.exec(copied.text)?.[1];
    h.calls.length = 0;
    for (const each of [job, copyJob]) {
      const own = await running(told(h, token, 'cec_file_job', { alias: 'work', job: each }));
      h.calls.length = 0;
      const never = await running(told(h, token, 'cec_file_job', { alias: 'work', job: '00000000-0000-4000-8000-000000000000' }));
      expect(own).not.toBe(never);
      expect(await running(told(h, other.token, 'cec_file_job', { alias: 'work', job: each }))).toBe(never);
      expect(await running(told(h, token, 'cec_file_job', { alias: 'personal', job: each }))).toBe(never);
      expect(h.calls).toEqual([]);
    }
    // Another person's new upload does not end this one.
    await running(callCard(h, other.token, 'cec_save_file', { alias: 'work', folder: `${WORK_DRIVE}/to`, name: 'new.bin', size: FILE.length, sha256: shaOf(FILE) }));
    expect(await running(told(h, token, 'cec_file_job', { alias: 'work', job }))).toContain('0 of ');
  });
});
