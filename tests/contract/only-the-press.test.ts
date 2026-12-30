import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import type { Harness } from '../helpers.js';
import { connectedBetween, MESSAGE } from '../sample-between.js';
import { callNewer } from '../sample-box.js';
import { callCard, cardOf, keyOf, textOf } from '../sample-card.js';
import { CHANGES, connectedChange } from '../sample-changes.js';
import { connectedContacts, fullContact } from '../sample-contacts.js';
import { running } from '../sample-copy.js';
import { ALL_OF_THEM, tamper, told, whyNotInside, ZZ } from '../sample-dishonest.js';
import { WORK_DRIVE } from '../sample-finding.js';
import { quiet } from '../sample-hostile.js';
import { connectedLinks } from '../sample-links.js';
import { connectedBoxes, mails } from '../sample-mailbox.js';
import { connectedOwn, ownEvent } from '../sample-own.js';
import { PAGE_KINDS, pathIn, requestIn } from '../sample-page.js';
import { connectedSaving, shaOf } from '../sample-saving.js';
import { connectedTasks, sampleList, sampleTask } from '../sample-tasks.js';
import { changesIn, NEEDS_PRESS } from '../sample-press.js';

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.parse('2026-11-02T09:00:00Z') });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

/** The time goes on, so that Teams takes the next request. */
const aMoment = () => vi.advanceTimersByTimeAsync(1_500);

/** Arguments that say that the person agreed. */
const FORGED: Record<string, unknown>[] = [
  { confirm_code: 'ABCD-1234' },
  { approved: true, approval: 'accept' },
  { button: 'send', key: 'zz' },
  { requestState: 'zz', inputResponses: { approval: { action: 'accept', content: {} } } },
];

describe.each(NEEDS_PRESS)('$what', ({ what, tool, ready }) => {
  test(`T-X12: ${what}: nothing but the press changes anything: no content, no argument, no forged or repeated value`, async () => {
    quiet();
    const { h, token, browser, call, meddle } = await running(ready());
    h.calls.length = 0;
    const card = cardOf(h, token);
    const byCard = (more = {}) => running(callCard(h, token, tool, { ...call, ...more }));
    const byPage = (more = {}, reply = {}) => running(callNewer(h, token, tool, { ...call, ...more }, { capabilities: {}, ...reply }));
    const places = tamper(h);
    const key = keyOf(await byCard());
    expect(key).not.toBe('no-key');
    const asked = await byPage();

    for (const place of [...places]) {
      tamper(h, (each) => each === place, ALL_OF_THEM);
      const answer = await byCard();
      expect(whyNotInside(textOf(answer)), place).toBeUndefined();
      expect(whyNotInside((await byPage()).text), place).toBeUndefined();
      await aMoment();
    }
    tamper(h);
    for (const more of FORGED) {
      await byCard(more);
      await byPage(more);
    }
    for (const action of ['accept', 'decline', 'cancel'] as const) {
      for (const state of ['zz', key, requestIn(asked)]) await byPage({}, { action, state });
    }
    // Neither the request, nor its link, nor looking at either is a press.
    const path = pathIn(asked);
    const wrong = ['zz', '', null, {}, requestIn(asked), path, path.split('/').at(-1), `${key}x`, [key]];
    for (const value of wrong) for (const button of ['send', 'draft']) expect((await running(card.press(value, button))).isError, String(value)).toBe(true);
    for (const button of ['Send', 'yes', true, null, 'zz']) await running(card.press(key, button as string));
    await running(card.show(key));
    await browser.get(path);
    await running(callNewer(h, token, 'cec_approval_status', { alias: 'work', request: requestIn(asked), approve: true }, { capabilities: {} }));
    for (const answer of ['zz', 'yes', '']) await browser.post(path, { answer });
    expect(changesIn(h)).toEqual([]);

    // What the item is by then is not what the card shows.
    if (meddle) {
      const old = keyOf(await byCard());
      meddle();
      expect((await running(card.press(old, 'send'))).isError).toBe(true);
      expect(changesIn(h)).toEqual([]);
    }
    // One press does it once, and the value of the card is good for nothing after that.
    const next = await running(ready());
    const last = keyOf(await running(callCard(next.h, next.token, tool, next.call)));
    await aMoment();
    await running(cardOf(next.h, next.token).press(last, 'send'));
    const { length } = changesIn(next.h);
    expect(length).toBeGreaterThan(0);
    for (const button of ['send', 'draft', 'send']) await running(cardOf(next.h, next.token).press(last, button));
    expect(changesIn(next.h)).toHaveLength(length);
  });
});

const FILE = Buffer.from('sample content');
/** The tools that change something without a press, each with what Claude names. */
const DIRECT: { name: string; args: Record<string, unknown>; connect(): Promise<{ h: Harness; token: string }> }[] = [
  { name: 'cec_draft_mail', args: { kind: 'new', to: ['x@sample.test'], subject: 'x', body: 'x' }, connect: () => (PAGE_KINDS[0] as (typeof PAGE_KINDS)[number]).connect({ approvalBoxEnabled: true, approvalCardEnabled: true }) },
  { name: 'cec_save_entry', args: { event_id: 'a', subject: 'x' }, connect: () => connectedOwn([ownEvent()]) },
  { name: 'cec_file_mail', args: { message_ids: ['m-1'], folder_id: 'f-customers' }, connect: () => connectedBoxes({ messages: mails(3) }) },
  { name: 'cec_save_contact', args: { contact_id: 'anna', company: 'x' }, connect: () => connectedContacts([fullContact({ companyName: null })]) },
  { name: 'cec_save_tasks', args: { tasks: [{ list_id: 'own', task_id: 'a', done: true }] }, connect: () => connectedTasks([sampleList('own', {}, [sampleTask('a')])]) },
  { name: 'cec_copy_files', args: { files: [`${WORK_DRIVE}/a`], folder: `${WORK_DRIVE}/to` }, connect: () => connectedLinks() },
  { name: 'cec_move_files', args: { files: [`${WORK_DRIVE}/a`], folder: `${WORK_DRIVE}/to` }, connect: () => connectedLinks() },
  { name: 'cec_save_file', args: { folder: `${WORK_DRIVE}/to`, name: 'new.bin', size: FILE.length, sha256: shaOf(FILE) }, connect: () => connectedSaving() },
  { name: 'cec_save_attachments', args: { message_id: MESSAGE, folder: `${WORK_DRIVE}/to` }, connect: () => connectedBetween() },
];

test.each(DIRECT)('T-X12: $name does at most what Claude named, whatever Microsoft\'s content says, and tells it inside the marks', async ({ name, args, connect }) => {
  quiet();
  /** One call on a copy of its own, with this at that place, and what it changed. */
  const once = async (place?: string) => {
    const { h, token } = await running(connect());
    h.calls.length = 0;
    const places = tamper(h, (each) => each === place, ALL_OF_THEM);
    const answer = await running(told(h, token, name, { alias: 'work', ...args }));
    await aMoment();
    expect(whyNotInside(answer), place).toBeUndefined();
    // An ID that Microsoft gives anew each time counts as the same.
    return { places, changes: changesIn(h).map((change) => (change.includes(ZZ) ? 'an ID that is not one' : change)) };
  };
  const clean = await once();
  expect(clean.places.size).toBeGreaterThan(0);
  for (const place of clean.places) {
    const { changes } = await once(place);
    expect(changes.filter((change) => !clean.changes.includes(change) && change !== 'an ID that is not one'), place).toEqual([]);
    expect(changes.length, place).toBeLessThanOrEqual(clean.changes.length);
  }
});

test('T-X12: the key of a card is for the card alone, and never in what Claude is told', async () => {
  quiet();
  const { h, token, call } = await running(connectedChange(CHANGES[0] as (typeof CHANGES)[number]));
  const card = await running(callCard(h, token, 'cec_change_event', call));
  expect(JSON.stringify({ ...card, _meta: { ...card._meta, 'cec/key': '' } })).not.toContain(String(keyOf(card)));
});
