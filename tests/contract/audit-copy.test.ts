import { afterEach, expect, test, vi } from 'vitest';
import { connectClaude, openBrowser } from '../browser.js';
import { mcp, type Harness, type OutboundCall } from '../helpers.js';
import { connectedBetween } from '../sample-between.js';
import { callNewer } from '../sample-box.js';
import { callCard, CARD, connectedCard, keyOf, textOf } from '../sample-card.js';
import { CHANGES, changesOf, EVERY, everyTool, holdTime, isAddition, NOT_WRITTEN, running, takesOnly, WITH_COPY } from '../sample-copy.js';
import { onSampleAccounts, toolsFor } from '../sample-regulated.js';
import { WORK_DRIVE } from '../sample-finding.js';
import { quiet } from '../sample-hostile.js';
import { EMAIL } from '../sample-mail.js';
import { connectedBoxes, mails } from '../sample-mailbox.js';
import { connectedPage, pathIn, wordsOf } from '../sample-page.js';
import { sendPiece } from '../sample-saving.js';
import { connectedSharing } from '../sample-sharing.js';
import { mend, STORE_PASS, STORE_WORDS, TROUBLES } from '../sample-store.js';
import { connectedTasks, sampleList } from '../sample-tasks.js';
import { auditRows, callTool, codeIn, connectedMailbox } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const ON = () => onSampleAccounts(...EVERY);
const small = Buffer.from('sample content from Claude');

/** Does this, and gives how long it took from when the app first turned to the store, and how often it tried. */
async function timed<T>({ store }: Harness, work: () => Promise<T>) {
  const { givesPass, passes } = store;
  let began: number | undefined;
  store.givesPass = () => {
    began ??= Date.now();
    return givesPass();
  };
  const answer = await running(work());
  store.givesPass = givesPass;
  return { answer, ms: Date.now() - (began ?? Number.NaN), tries: store.passes - passes };
}

for (const [trouble, make] of Object.entries(TROUBLES)) {
  test(`T-X4: when ${trouble}, no tool does anything: the fixed answer, after three tries within 10 seconds`, async () => {
    const logs = quiet();
    const { h, token } = await everyTool();
    make(h.store);
    holdTime();
    for (const name of ['cec_list_accounts', 'cec_search_mail', 'cec_save_contact']) {
      const { answer, ms, tries } = await timed(h, () => callTool(h, token, name, { alias: 'regulated' }));
      expect(answer, name).toEqual({ text: NOT_WRITTEN, isError: true });
      expect(tries, name).toBe(3);
      expect(ms, name).toBeLessThanOrEqual(10_000);
    }
    expect(h.calls).toEqual([]);
    expect(h.vaultCalls).toEqual([]);
    expect(h.store.wrong).toEqual([]);
    // Only the kind of failure is in the log.
    const said = JSON.stringify(logs.map((log) => log.mock.calls));
    expect(said).toMatch(/locked copy of the audit log/);
    for (const secret of [STORE_WORDS, STORE_PASS, 'samplecopy', 'audit-copy', 'elsewhere', ...auditRows(h).map(({ user }) => String(user))]) expect(said).not.toContain(secret);
    expect(said).not.toMatch(/[\da-f]{8}-[\da-f]{4}|AuthorizationPermission|InternalError|\b[45]\d\d\b/);
  });
}

test('T-X4: that holds for every tool of the copy with every switch on, those of the card included, and all work again after', async () => {
  quiet();
  const { h, token } = await everyTool();
  const tools = await toolsFor(h, token, CARD);
  expect(tools.length).toBeGreaterThan(35);
  TROUBLES['it fails']?.(h.store);
  holdTime();
  for (const { name } of [...tools, { name: 'cec_no_such_tool' }]) {
    const { result } = (await (await running(mcp(h, 'tools/call', { name, arguments: { alias: 'regulated' } }, token))).json()) as {
      result: { content: { text: string }[]; isError: boolean };
    };
    expect(result.content.map(({ text }) => text), name).toEqual([NOT_WRITTEN]);
    expect(result.isError, name).toBe(true);
  }
  expect(h.calls).toEqual([]);
  expect(h.vaultCalls).toEqual([]);
  mend(h.store);
  expect(await running(callTool(h, token, 'cec_list_accounts', {}))).toMatchObject({ isError: false });
});

/** The store is in this trouble from the row of a background job on, and only that row, and the job is not begun. */
async function notBegun(make: (store: Harness['store']) => void = () => undefined) {
  quiet();
  const { h, addressFor, outcome, puts, saveAttachments } = await connectedBetween(ON());
  const { store } = h;
  const isRowOf = (tool: string) => ({ body }: OutboundCall) => body.includes(`"tool":"${tool}"`) && body.includes('"number":0,');
  const fromRow = (tool: string) => {
    const { instead } = store;
    make(store);
    const broken = store.instead;
    store.instead = (call, take) => (isRowOf(tool)(call) ? broken(call, take) : instead(call, take));
  };
  /** Until the third try has ended, however many turns that takes. Half a minute of the app's own time is far more than it has. */
  const thirdTryOf = async (tool: string) => {
    const last = Date.now() + 30_000;
    while (store.ended.filter(isRowOf(tool)).length < 3) {
      if (Date.now() > last) throw new Error('There was no third try');
      await new Promise((resolve) => setImmediate(resolve));
    }
  };
  const { address, job } = await addressFor(small);
  h.calls.length = 0;
  fromRow('cec_save_file');
  holdTime();
  const pieces = sendPiece(h, address, 0, small);
  expect((await running(pieces)).status).toBe(200);
  await running(thirdTryOf('cec_save_file'));
  expect(h.calls).toEqual([]);
  mend(store);
  expect(await running(outcome(job))).toContain('The audit log cannot be written. Nothing was saved.');
  expect(puts()).toEqual([]);

  h.calls.length = 0;
  fromRow('cec_save_attachments');
  const { text } = await running(saveAttachments());
  const jobId = /[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}/.exec(text)?.[0] ?? '';
  await running(thirdTryOf('cec_save_attachments'));
  mend(store);
  expect(await running(outcome(jobId))).toContain('the audit log cannot be written.');
  expect(h.calls.filter(({ url }) => url.includes('$value'))).toEqual([]);
  expect(puts()).toEqual([]);
}

test('T-B8: T-X4 holds when the third try ends late, and fails when the job is begun all the same', async () => {
  await notBegun((store) => {
    let tries = 0;
    store.instead = async () => {
      tries += 1;
      // Many more turns than the first two take, and still within the time of one try.
      for (let turn = 0; tries % 3 === 0 && turn < 300; turn += 1) await new Promise((resolve) => setImmediate(resolve));
      return new Response(null, { status: 500 });
    };
  });
  vi.useRealTimers();
  await expect(notBegun()).rejects.toThrow('There was no third try');
});

for (const trouble of ['it fails', 'it is slow', 'it refuses the app']) {
  test(`T-X4: when ${trouble}, a press on the card does nothing, and the card still waits for one press`, async () => {
    quiet();
    const { h, prepare, press } = await connectedCard(ON());
    for (const button of ['send', 'draft', 'discard']) {
      const key = keyOf(await prepare({ subject: button }));
      h.calls.length = 0;
      TROUBLES[trouble]?.(h.store);
      holdTime();
      const { answer, ms, tries } = await timed(h, () => press(key, button));
      expect([textOf(answer), answer.isError]).toEqual([NOT_WRITTEN, true]);
      expect([tries, ms <= 10_000]).toEqual([3, true]);
      expect(h.calls).toEqual([]);
      mend(h.store);
      if (button === 'send') {
        expect((await running(press(key, 'send'))).isError).toBeUndefined();
        expect(changesOf(h)).toHaveLength(2);
        expect((await running(press(key, 'send'))).isError).toBe(true);
        expect(changesOf(h)).toHaveLength(2);
      }
      vi.useRealTimers();
    }
  });

  test(`T-X4: when ${trouble}, a press on the page does nothing, says so, and cannot send later either`, async () => {
    quiet();
    const { h, ask, press, open } = await connectedPage('email', ON());
    const path = pathIn(await ask());
    h.calls.length = 0;
    TROUBLES[trouble]?.(h.store);
    holdTime();
    const { answer, ms, tries } = await timed(h, () => press(path));
    expect(wordsOf(answer)).toMatch(/Not sent.*The audit log cannot be written\. Nothing was done\./s);
    expect([tries, ms <= 10_000]).toEqual([3, true]);
    mend(h.store);
    await running(press(path));
    expect(wordsOf(await open(path))).toContain('Not sent');
    expect(changesOf(h)).toEqual([]);
    expect(h.calls).toEqual([]);
  });

  test(`T-X4: when ${trouble}, a file that is saved in the background is not begun, and cec_file_job says why`, () => notBegun(TROUBLES[trouble]));

  test(`T-X4: when ${trouble}, a file is not given for Claude's workspace, and its address is used up`, async () => {
    quiet();
    const { h, tool } = await connectedSharing(WITH_COPY);
    const { text } = await tool('cec_open_file', { alias: 'work', file: `${WORK_DRIVE}/a` });
    const address = /https:[^"]+\/downloads\/[\w-]+/.exec(text)?.[0] ?? '';
    h.calls.length = 0;
    TROUBLES[trouble]?.(h.store);
    holdTime();
    const { answer, ms, tries } = await timed(h, async () => h.app.request(address));
    expect(answer.status).toBe(500);
    expect(await answer.text()).toContain('The audit log cannot be written.');
    expect([tries, ms <= 10_000]).toEqual([3, true]);
    mend(h.store);
    expect((await running(Promise.resolve(h.app.request(address)))).status).toBe(404);
    expect(h.calls).toEqual([]);
  });
}

for (const { name, ready, ids } of CHANGES) {
  test(`T-X5: ${name}: the IDs are in the store before the first request that changes something, and without that line there is none`, async () => {
    quiet();
    const good = await ready();
    const before = good.h.store.lines().length;
    good.h.calls.length = 0;
    await good.go();
    const lines = good.h.store.lines();
    const first = changesOf(good.h)[0];
    expect(first).toBeDefined();
    const count = first?.lines ?? 0;
    const last = lines[count - 1];
    expect(count).toBeGreaterThan(before);
    expect(last).toMatchObject({ outcome: 'failed', itemIds: expect.arrayContaining(ids) });
    // The end line, with what became of it, is there when the person is told.
    expect(lines.at(-1)).toMatchObject({ id: last?.id, outcome: 'done' });
    expect(good.h.store.wrong).toEqual([]);

    // The store stops at each of the lines before that request, one after the other.
    for (let taken = 0; taken < count - before; taken += 1) {
      const { h, go } = await ready();
      h.calls.length = 0;
      takesOnly(h.store, taken);
      holdTime();
      expect(await running(go()), `after ${taken}`).toContain(NOT_WRITTEN);
      expect(changesOf(h), `after ${taken}`).toEqual([]);
      vi.useRealTimers();
    }
  });
}

test('T-X5: where the line for a draft that was just made fails, the draft stays and nothing is sent', async () => {
  quiet();
  const { h, prepare, press } = await connectedCard(ON());
  const key = keyOf(await prepare());
  const before = h.calls.length;
  h.store.instead = (call) => (isAddition(call) && call.body.includes('sample-message-id-1') ? new Response(null, { status: 500 }) : undefined);
  holdTime();
  const answer = await running(press(key, 'send'));
  expect(answer.isError).toBe(true);
  expect(textOf(answer)).toContain('Nothing was sent: the audit log cannot be written. The draft stays in Drafts of "work"');
  expect(changesOf(h).map(({ url }) => url.split('/v1.0')[1])).toEqual(['/me/messages']);
  expect(h.calls.length).toBeGreaterThan(before);
});

test('T-X5: where the line for something that was just made fails, nothing more is begun, and what is there is told', async () => {
  quiet();
  const refuse = (h: Harness, words: string) => {
    h.store.instead = (call) => (isAddition(call) && call.body.includes(words) ? new Response(null, { status: 500 }) : undefined);
  };
  for (const [checklist, ended] of [
    [undefined, 'the task is there, but the audit log cannot be written.'],
    [[{ text: 'one' }], 'the task is there, without all of its checklist: the audit log cannot be written.'],
  ] as const) {
    const todo = await connectedTasks([sampleList('own', {}, [])], ON());
    // The ID that the stand-in for To Do gives the new task.
    refuse(todo.h, '"itemIds":["new-');
    holdTime();
    const { text, isError } = await running(todo.save([{ list_id: 'own', title: 'x', ...(checklist ? { checklist } : {}) }, { list_id: 'own', title: 'y' }]));
    expect(isError).toBe(true);
    expect(text).toContain(`0 of 2 tasks are saved. It ended at the next one: ${ended} Nothing is tried again by itself.`);
    expect(todo.changes().map(({ what }) => what)).toEqual(['POST own/tasks']);
    vi.useRealTimers();
  }

  // Microsoft gives each email another ID, so that each has a line. The third is not begun, and the two are named with their new IDs.
  const move = /\/me\/messages\/(m-\d+)\/move$/;
  const box = await connectedBoxes(
    { messages: mails(3) },
    { ...ON(), graph: ({ url }) => (move.test(url) ? Response.json({ id: `${move.exec(url)?.[1]}-moved` }, { status: 201 }) : undefined) },
  );
  refuse(box.h, 'm-2-moved');
  holdTime();
  const filed = await running(box.file({ message_ids: ['m-1', 'm-2', 'm-3'] }));
  expect(filed.isError).toBe(true);
  expect(filed.text).toContain('2 of 3 emails are moved. The next one was not begun: the audit log cannot be written.');
  expect(filed.text).toMatch(/State: moved\nMessage ID: m-1-moved.*State: moved\nMessage ID: m-2-moved.*State: not begun\nMessage ID: m-3/s);
  expect(box.changes()).toHaveLength(2);
  vi.useRealTimers();

  // Of two attachments the first is saved, and its line is not: the second is not begun.
  const { h, outcome, puts, saveAttachments } = await connectedBetween(ON());
  h.store.instead = (call) => (isAddition(call) && puts().length > 0 ? new Response(null, { status: 500 }) : undefined);
  holdTime();
  const { text } = await running(saveAttachments());
  await running(vi.waitUntil(() => puts().length === 1));
  await running(new Promise((resolve) => setTimeout(resolve, 10_000)));
  mend(h.store);
  const job = /[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}/.exec(text)?.[0] ?? '';
  expect(await running(outcome(job))).toContain('1 of 2 files is saved in the OneDrive of "work". It ended at the next one: the audit log cannot be written. Nothing is tried again by itself.');
  expect(puts()).toHaveLength(1);
});

test('T-X5: an account that was unlinked or made read-only while the line was on its way is not changed', async () => {
  quiet();
  for (const what of ['read-only', 'unlink'] as const) {
    const { h, prepare, press, browser } = await connectedCard(ON());
    const key = keyOf(await prepare());
    h.calls.length = 0;
    let additions = 0;
    h.store.instead = async (call) => {
      // The third of a press is the line right before the change.
      if (isAddition(call) && ++additions === 3) await browser.post(`/accounts/${what}`, { alias: 'work', ...(what === 'read-only' ? { readOnly: 'on' } : {}) });
      return undefined;
    };
    const answer = await press(key, 'send');
    expect(additions, what).toBeGreaterThanOrEqual(3);
    expect(answer.isError, what).toBe(true);
    expect(textOf(answer), what).toContain('Nothing was done.');
    expect(changesOf(h), what).toEqual([]);
  }
});

/** Each request to the store takes a while, so that calls overlap at every line. */
function slowly({ store }: Harness): void {
  store.instead = async () => {
    for (let turn = 0; turn < 5; turn += 1) await new Promise((resolve) => setImmediate(resolve));
    return undefined;
  };
}

test('T-X4: two presses at once on one card, one page or with one code still make the change once', async () => {
  quiet();
  const card = await connectedCard(ON());
  const key = keyOf(await card.prepare());
  slowly(card.h);
  card.h.calls.length = 0;
  const pressed = await Promise.all([card.press(key, 'send'), card.press(key, 'send'), card.press(key, 'discard')]);
  expect(pressed.filter(({ isError }) => !isError)).toHaveLength(1);
  expect(changesOf(card.h).length).toBeLessThanOrEqual(2);
  expect(auditRows(card.h).filter(({ approval }) => approval === 'card').length).toBeLessThanOrEqual(1);

  const page = await connectedPage('email', ON());
  const path = pathIn(await page.ask());
  slowly(page.h);
  page.h.calls.length = 0;
  await Promise.all([page.press(path), page.press(path)]);
  expect(changesOf(page.h)).toHaveLength(2);
  // Whichever of the two answers comes first counts, and the page says which.
  const other = pathIn(await page.ask({ subject: 'other subject' }));
  page.h.calls.length = 0;
  await Promise.all([page.press(other), page.press(other, 'dont-send')]);
  expect(changesOf(page.h)).toHaveLength(wordsOf(await page.open(other)).includes('Not sent') ? 0 : 2);

  const code = await connectedMailbox(WITH_COPY);
  const send = { alias: 'work', draft: 'sample-draft-1' };
  const confirm_code = codeIn((await code.tool('cec_test_send', send)).text);
  slowly(code.h);
  const sent = await Promise.all([1, 2, 3].map(() => code.tool('cec_test_send', { ...send, confirm_code })));
  expect(sent.filter(({ isError }) => !isError)).toHaveLength(1);
  expect(code.box.microsoft.filter((what) => what.includes('send'))).toHaveLength(1);
});

test('T-X4: the same call twice at once gives one page, and what one person began stops nobody else', async () => {
  quiet();
  const page = await connectedPage('email', ON());
  slowly(page.h);
  const [one, two] = await Promise.all([page.ask(), page.ask()]);
  expect(pathIn(one)).toMatch(/^\/approvals\//);
  expect(pathIn(two)).toBe(pathIn(one));

  page.h.idToken.oid = '66666666-6666-4666-8666-666666666666';
  const other = await connectClaude(page.h, openBrowser(page.h), 'work');
  delete page.h.idToken.oid;
  page.h.calls.length = 0;
  const [mine, theirs] = await Promise.all([page.press(pathIn(one)), callNewer(page.h, other, 'cec_send_mail', EMAIL, { capabilities: CARD })]);
  expect(wordsOf(mine)).toContain('Sent');
  expect(theirs.isError).toBe(true);
  expect(changesOf(page.h)).toHaveLength(2);
  expect((await callCard(page.h, other, 'cec_card_press', { key: 'x', button: 'send' })).isError).toBe(true);
});
