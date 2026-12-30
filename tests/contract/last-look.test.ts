import { afterEach, describe, expect, test, vi } from 'vitest';
import type { WriteTool } from '../../src/tools.js';
import { GRAPH, type Harness } from '../helpers.js';
import { colleague, connectedAnswers, SELF } from '../sample-answer.js';
import { connectedBetween } from '../sample-between.js';
import { changeSample } from '../sample-calendar.js';
import { cardOf, keyOf, textOf } from '../sample-card.js';
import { CHANGES, connectedChange, type Change } from '../sample-changes.js';
import { changesOf, EVERY, holdTime, isAddition, running, WITH_COPY } from '../sample-copy.js';
import { onSampleAccounts } from '../sample-regulated.js';
import { WORK_DRIVE, opener, owner } from '../sample-finding.js';
import { quiet } from '../sample-hostile.js';
import { connectedOwn, onIt, ownEvent, ownMeeting, PEOPLE } from '../sample-own.js';
import { pathIn, wordsOf } from '../sample-page.js';
import { sendPiece } from '../sample-saving.js';
import { auditRows, codeIn, connectedMailbox } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const ON = () => onSampleAccounts(...EVERY);
/** On the card and on the page alike. */
const CHANGED = /no longer exactly (?:what the (?:card|page|person)|what it was)/;
/** The third line of a call or a press is the one with the IDs, right before the change. */
const BEFORE_THE_CHANGE = 3;

/** The store takes this line only after two seconds, and `meanwhile` happens in that time. Says whether it did. */
function slowAt({ store }: Harness, line: number, meanwhile: () => unknown = () => undefined) {
  const seen = { lines: 0, hasWaited: false };
  store.instead = async (call) => {
    if (!isAddition(call)) return undefined;
    seen.lines += 1;
    if (seen.lines !== line) return undefined;
    await new Promise<void>((resolve) => setTimeout(() => resolve(), 2_000));
    await meanwhile();
    seen.hasWaited = true;
    return undefined;
  };
  return seen;
}

/** The same change of a meeting, but somebody is added to it, where the sample would change its subject. */
const whereSomebodyIsAdded = (what: string, args: Record<string, unknown>): Change => ({
  ...(CHANGES.find((change) => change.what === what) as Change),
  what: `${what}, and somebody is added to it`,
  async ready(options) {
    const event = ownMeeting();
    const own = await connectedOwn([event], options);
    return { ...own, args: { event_id: 'a', ...args }, meddle: () => changeSample(event, { attendees: [...PEOPLE, onIt('late')] }) };
  },
});
const HERE = [
  // The regulated copy has no other file tools.
  ...CHANGES.filter(({ tool }) => !['cec_share_files', 'cec_end_link'].includes(tool)),
  whereSomebodyIsAdded('a meeting changed', { remove: ['ben@sample.test'] }),
  whereSomebodyIsAdded('a meeting cancelled', {}),
];

describe.each(HERE)('$what', (change: Change) => {
  test.each(['card', 'page'])(`T-X20: ${change.what}: what changes while the store takes its line stops the press on the %s`, async (from) => {
    quiet();
    for (const isChanged of [true, false]) {
      const { h, token, ask, onCard, press, meddle } = await connectedChange(change, ON());
      const path = from === 'page' ? pathIn(await ask()) : '';
      const key = from === 'card' ? (await onCard()).key : '';
      h.calls.length = 0;
      const pressIt = async () => (from === 'card' ? textOf(await cardOf(h, token).press(key, 'send')) : wordsOf(await press(path)));
      const seen = slowAt(h, BEFORE_THE_CHANGE, isChanged ? meddle : undefined);
      holdTime();
      const said = await running(pressIt());
      expect(seen.hasWaited).toBe(true);
      const { length } = changesOf(h);
      if (isChanged) {
        expect(length).toBe(0);
        expect(said).toMatch(CHANGED);
        expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'refused-code' });
      } else {
        expect(length).toBeGreaterThan(0);
        expect(said).not.toMatch(CHANGED);
      }
      // Used up either way.
      await running(pressIt());
      expect(changesOf(h)).toHaveLength(length);
      vi.useRealTimers();
    }
  });
});

test.each(['card', 'page'])('T-X20: a guest who joins the chat while the store takes its line stops the message after the press on the %s', async (from) => {
  quiet();
  const [FIRST, GUEST] = [colleague('Sample First'), colleague('Sample Guest', { roles: ['guest'], email: 'guest@other.test' })];
  for (const joins of [true, false]) {
    // Between two requests for the same chat a second passes, by these timers too.
    holdTime();
    const { h, microsoft, prepare, press, askPage, pressPage, sent } = await connectedAnswers({ members: [[SELF, FIRST]] }, ON());
    const key = from === 'card' ? keyOf(await prepare('chat')) : '';
    const path = from === 'page' ? pathIn(await askPage('chat')) : '';
    const seen = slowAt(h, BEFORE_THE_CHANGE, () => {
      if (joins) microsoft.members = [[SELF, FIRST, GUEST]];
    });
    const said = await running(from === 'card' ? press(key).then(textOf) : pressPage(path).then(wordsOf));
    expect(seen.hasWaited).toBe(true);
    expect(sent()).toHaveLength(joins ? 0 : 1);
    if (joins) expect(said).toMatch(CHANGED);
    else expect(said).not.toMatch(CHANGED);
    vi.useRealTimers();
  }
});

test('T-X20: without a press the refusal of the newly worked out change is given', async () => {
  quiet();
  // An own entry that somebody was added to is a meeting with others by then, which needs the person.
  const event = ownEvent();
  const own = await connectedOwn([event], ON());
  const seen = slowAt(own.h, BEFORE_THE_CHANGE, () => Object.assign(event, { attendees: PEOPLE }));
  holdTime();
  const refused = await running(own.save({ event_id: 'a', subject: 'x' }));
  expect([seen.hasWaited, refused.isError]).toEqual([true, true]);
  expect(refused.text).toContain('Nothing was done.');
  expect(own.changes()).toEqual([]);
});

test('T-X20: a file is not saved into a folder that was shared while the store took its line, in the call and in the background', async () => {
  quiet();
  const content = Buffer.from('sample content from Claude');
  const { h, stub, save, addressFor, outcome, puts, reset, saveAttachments } = await connectedBetween(ON());
  const share = () => stub.access.set('to', [owner(WORK_DRIVE), opener('somebody', 'read')]);

  for (const call of [() => save(content), () => saveAttachments()]) {
    const seen = slowAt(h, BEFORE_THE_CHANGE, share);
    holdTime();
    const { text, isError } = await running(call());
    expect([seen.hasWaited, isError]).toEqual([true, true]);
    expect(text).toContain('Nothing was');
    vi.useRealTimers();
    h.store.instead = () => undefined;
    reset();
  }

  const { address, job } = await addressFor(content);
  // The first line of the row that the background has of its own.
  const seen = slowAt(h, 1, share);
  holdTime();
  await running(sendPiece(h, address, 0, content));
  await running(vi.waitUntil(() => seen.hasWaited));
  expect(await running(outcome(job))).toContain('Nothing was saved.');
  expect(puts()).toEqual([]);
});

/** A tool whose look at Microsoft finds these, one after the other, and then the last of them again. */
function finding(...finds: string[][]) {
  const done: string[][] = [];
  let looks = 0;
  const tool: WriteTool = {
    kind: 'write',
    guarded: false,
    name: 'cec_test_look',
    description: 'Changes what it finds.',
    input: {},
    async plan() {
      const itemIds = finds[Math.min(looks, finds.length - 1)] ?? [];
      looks += 1;
      return {
        itemIds,
        summary: 'change what is there',
        async run() {
          done.push(itemIds);
          return { itemIds, text: 'Changed.' };
        },
      };
    },
  };
  return { tool, done };
}
const manyIds = (count: number, start = 'item') => Array.from({ length: count }, (_, at) => `${start}-${at}`);

test('T-X20: the IDs of the change that is made are in the store before it, also where the last look finds others', async () => {
  quiet();
  const other = finding(['one'], ['two']);
  const { h, tool } = await connectedMailbox({ ...WITH_COPY, tools: [other.tool] });
  expect(await tool('cec_test_look', { alias: 'work' })).toMatchObject({ text: expect.stringContaining('Changed.'), isError: false });
  expect(other.done).toEqual([['two']]);
  const before = h.store.lines().filter(({ tool: name, outcome }) => name === 'cec_test_look' && outcome === 'failed');
  expect(before.at(-1)?.itemIds).toEqual(['two']);

  // One that never settles, and one that needs the person's yes by then: nothing is done.
  for (const each of [finding(...manyIds(30).map((id) => [id])), finding(['one'], manyIds(11))]) {
    const { tool: call } = await connectedMailbox({ ...WITH_COPY, tools: [each.tool] });
    expect((await call('cec_test_look', { alias: 'work' })).text).toContain('Nothing was done.');
    expect(each.done).toEqual([]);
  }
});

test('T-X20: a confirm code holds for what was previewed after the wait as well', async () => {
  quiet();
  const { h, tool, box } = await connectedMailbox(WITH_COPY);
  const send = { alias: 'work', draft: 'sample-draft-1' };
  const confirm_code = codeIn((await tool('cec_test_send', send)).text);
  const seen = slowAt(h, BEFORE_THE_CHANGE, () => {
    box.content = 'other words';
  });
  holdTime();
  const { text, isError } = await running(tool('cec_test_send', { ...send, confirm_code }));
  expect([seen.hasWaited, isError]).toEqual([true, true]);
  expect(text).toMatch(CHANGED);
  expect(box.microsoft.filter((what) => what.includes('send'))).toEqual([]);
});

test('T-X20: without the store the requests to Microsoft are the same as before', async () => {
  quiet();
  const told: Record<string, string[]> = {};
  for (const change of CHANGES) {
    const { h, token, onCard } = await connectedChange(change);
    const { key } = await onCard();
    h.calls.length = 0;
    await cardOf(h, token).press(key, 'send');
    told[change.what] = h.calls.map(({ method, url, body }) => (url.startsWith(GRAPH) ? `${method} ${url.slice(GRAPH.length)} ${body}` : 'a pass'));
  }
  const text = JSON.stringify(told, null, 2).replace(/[\da-f]{8}(-[\da-f]{4}){3}-[\da-f]{12}/g, 'UUID');
  await expect(`${text}\n`).toMatchFileSnapshot('snapshots/requests-without-store.json');
});
