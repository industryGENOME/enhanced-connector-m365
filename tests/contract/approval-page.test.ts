import { afterEach, expect, test, vi } from 'vitest';
import { connectClaude, openBrowser } from '../browser.js';
import { harness, mcp, ORIGIN, type Harness } from '../helpers.js';
import { callNewer, changesAt, connectedBox, connectedMailBox, FORM, FORM_AND_LINK, LONG_BODY, newer, SENDING } from '../sample-box.js';
import { callCard, CARD, CARD_AND_BOX, cardOf, keyOf, textOf } from '../sample-card.js';
import { quiet } from '../sample-hostile.js';
import { connectedMail, EMAIL } from '../sample-mail.js';
import { CARD_ON, connectedPage, MINUTE, PAGE_KINDS, pathIn, requestIn, wordsOf } from '../sample-page.js';
import { saveSignature } from '../sample-signature.js';
import { auditRows, callTool } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const VALUE = /^[\w-]{43}$/;
const SENT = ['/me/messages', '/me/messages/sample-message-id-1/send'];
/** The page once its time is up, whatever it was for. */
const LEFT_ALONE = /Not sent, and nothing was saved\s+The time was up\. Ask Claude for it again if you still want it\./;
const CARD_ONLY_TOOLS = ['cec_share_files', 'cec_end_link', 'cec_change_event', 'cec_cancel_event', 'cec_answer_invite', 'cec_file_many_mails', 'cec_out_of_office', 'cec_change_contact', 'cec_save_shared_tasks'];

interface Listed {
  name: string;
  title?: string;
  description: string;
}
const toolsFor = async (h: Harness, token: string, capabilities: object = {}) =>
  ((await (await newer(h, 'tools/list', {}, token, capabilities)).json()) as { result: { tools: Listed[] } }).result.tools;

/** Time stands still until a test moves it, and the timer of a request goes by it. */
const holdTime = () => vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'] });
const pass = (milliseconds: number) => vi.advanceTimersByTimeAsync(milliseconds);
/** The clock alone goes on, as if no timer had come yet. */
const later = (minutes: number) => vi.useFakeTimers({ toFake: ['Date'], now: Date.now() + minutes * MINUTE });

/** Somebody else who uses the same copy, with a sign-in of their own. */
async function otherPerson(h: Harness) {
  h.idToken.oid = '66666666-6666-4666-8666-666666666666';
  const browser = openBrowser(h);
  const token = await connectClaude(h, browser, 'work');
  delete h.idToken.oid;
  return { browser, token };
}

for (const { kind, tool, args, sent } of PAGE_KINDS) {
  test(`T-P1: ${kind}: an app that declares the card gets the card, and any other the plain link, whatever it declares`, async () => {
    quiet();
    const { h, token, ask, press } = await connectedPage(kind);
    for (const capabilities of [CARD, CARD_AND_BOX]) {
      const card = await callCard(h, token, tool, args, capabilities);
      expect(keyOf(card)).toMatch(VALUE);
      expect(textOf(card)).toContain('A card is waiting');
      expect(textOf(card)).not.toContain('/approvals/');
    }
    const first = await ask();
    expect(first.isError).toBe(false);
    const [, link = '', request = ''] =
      /^From: .+ \(work\)\nWaiting for the person's approval on the connector's page\. Nothing was sent\. Give the person this link as it is: (\S+)\. It is good for 10 minutes\. Only the person may press Send there: never open the page or press for them, and do not send this another way\. Request: ([\w-]+)\./.exec(first.text) ?? [];
    expect(link.startsWith(`${ORIGIN}/approvals/`)).toBe(true);
    expect(link.slice(`${ORIGIN}/approvals/`.length)).toMatch(VALUE);
    expect(link).not.toContain(request);
    expect(first.text.endsWith(' If nobody answers in that time, nothing is sent and nothing is saved.')).toBe(true);
    expect(first.text).not.toMatch(/draft/i);
    for (const capabilities of [{}, FORM, FORM_AND_LINK, { elicitation: {} }, { elicitation: { url: {} } }, { extensions: { 'io.modelcontextprotocol/ui': {} } }]) {
      const asked = await ask({}, capabilities);
      expect(asked.request, JSON.stringify(capabilities)).toBeUndefined();
      expect(asked.state).toBeUndefined();
      expect([pathIn(asked), requestIn(asked)]).toEqual([link.slice(ORIGIN.length), request]);
    }
    // An app of an older version, which declares nothing with a call.
    expect(pathIn(await callTool(h, token, tool, args))).toBe(link.slice(ORIGIN.length));
    expect(changesAt(h)).toEqual([]);
    expect(wordsOf(await press(link.slice(ORIGIN.length)))).toContain('Microsoft accepted it. That does not mean it was delivered.');
    expect(changesAt(h)).toHaveLength(sent);
  });
}

test('T-P1: a long message and one with a file that Claude wrote get the same plain link', async () => {
  quiet();
  const { ask } = await connectedPage();
  for (const more of [{ body: LONG_BODY }, { attachments: [{ name: 'notes.txt', text: 'written words' }] }]) {
    const asked = await ask(more, FORM_AND_LINK);
    expect(asked.request).toBeUndefined();
    expect(pathIn(asked)).toMatch(/^\/approvals\//);
  }
});

test('T-P1: with the card switched off the box, the held-open link and the texts are as before, and there is no status tool', async () => {
  const log = vi.spyOn(console, 'log').mockImplementation(() => undefined);
  for (const sending of SENDING) {
    const { call } = await connectedBox(sending);
    expect((await call()).request?.mode, sending.kind).toBe('form');
  }
  const { h, token, call } = await connectedMailBox();
  expect((await call({ body: LONG_BODY })).request?.mode).toBe('url');
  const tools = await toolsFor(h, token, FORM_AND_LINK);
  expect(tools.map(({ name }) => name)).not.toContain('cec_approval_status');
  expect(tools.find(({ name }) => name === 'cec_send_mail')?.description).toContain('The person approves each one in a box or on a page that this connector shows');
  expect((await callNewer(h, token, 'cec_approval_status', { alias: 'work', request: 'x' })).error?.message).toContain('Unknown tool');
  expect(await (await openBrowser(h).get('/approvals/none')).text()).toContain('Then open the link in Claude again.');
  // The regulated copy has neither box nor card.
  const regulated = await connectedMail();
  expect((await regulated.send()).text).toContain('Confirm code');
  expect((await toolsFor(regulated.h, regulated.token)).map(({ name }) => name)).not.toContain('cec_approval_status');
  expect(log).not.toHaveBeenCalled();
});

test('T-P1: the tools name the link and the page to an app without the card, and to one with it the card', async () => {
  const { h, token } = await connectedMail({ ...CARD_ON, invitesEnabled: true, teamsEnabled: true, mailReadEnabled: true });
  const [plain, card] = [await toolsFor(h, token, FORM_AND_LINK), await toolsFor(h, token, CARD)];
  for (const { tool } of PAGE_KINDS) {
    const { description } = plain.find(({ name }) => name === tool) ?? { description: '' };
    expect(description, tool).toMatch(/link/);
    expect(description, tool).toMatch(/page/);
    expect(description, tool).not.toMatch(/\bbox\b/);
    expect(description, tool).toContain('Without an answer nothing is sent and nothing is saved.');
    expect(description, tool).not.toMatch(/saved as a draft|in Drafts/);
    expect(card.find(({ name }) => name === tool)?.description, tool).toContain('a card in the chat shows it');
  }
});

test('T-P2: a tool that needs the card is listed for an app that declares a form and a link, and gives it neither of them', async () => {
  quiet();
  const { h, token } = await connectedMail({
    ...CARD_ON,
    ...{ invitesEnabled: true, teamsEnabled: true, mailReadEnabled: true, sharingLinksEnabled: true },
    ...{ filesEnabled: true, calendarEnabled: true, cancelEnabled: true, mailboxEnabled: true },
    ...{ teamsReadEnabled: true, contactsEnabled: true, tasksEnabled: true },
  });
  const names = (await toolsFor(h, token, FORM_AND_LINK)).map(({ name }) => name);
  expect(names).toContain('cec_approval_status');
  expect((await toolsFor(h, token, CARD)).map(({ name }) => name)).toEqual(expect.arrayContaining(CARD_ONLY_TOOLS));
  for (const name of CARD_ONLY_TOOLS) {
    expect(names).toContain(name);
    const refused = await callNewer(h, token, name, { alias: 'work' }, { capabilities: FORM_AND_LINK });
    // Without its arguments, so it ends before Microsoft is asked. With them it gets the page: T-X9.
    expect(refused, name).toMatchObject({ isError: true, text: expect.stringMatching(/Nothing was done\.$/) });
    expect(refused.request).toBeUndefined();
    expect(refused.text).not.toContain('/approvals/');
  }
  expect(h.calls).toEqual([]);
});

test('T-P4: nobody else can open or press it, and a second press does nothing', async () => {
  quiet();
  const { h, browser, ask, open, press, status } = await connectedPage();
  const asked = await ask();
  const path = pathIn(asked);
  const other = await otherPerson(h);
  h.calls.length = 0;
  for (const html of [await open(path, other.browser), await press(path, 'send', other.browser), await press(path, 'dont-send', other.browser)]) {
    expect(wordsOf(html)).toMatch(/This approval is not there any more\s+Ask Claude for it again if you still want it\./);
    expect(html).not.toContain(EMAIL.subject);
  }
  // Without a sign-in, and from a form on another site.
  expect((await openBrowser(h).post(path, { answer: 'send' })).status).toBe(401);
  expect((await browser.post(path, { answer: 'send' }, { 'sec-fetch-site': 'cross-site' })).status).toBe(403);
  // Loading the page again and again is no press, and neither is a form without a button.
  await browser.post(path, { answer: 'other' });
  for (let times = 0; times < 3; times += 1) expect(await open(path)).toContain('<h1>Send this email?</h1>');
  expect(changesAt(h)).toEqual([]);

  // Which press comes first is open, so all of these are the same one.
  await Promise.all([press(path), press(path), press(path)]);
  await press(path);
  await press(path, 'dont-send');
  expect(changesAt(h)).toEqual(SENT);
  expect((await status(requestIn(asked))).text).toContain('Microsoft accepted the message');
});

test('T-P4: a press on a page that was open before the request was withdrawn, refused or ended sends nothing', async () => {
  quiet();
  const { h, ask, open, press, status } = await connectedPage('invite');
  const withdrawn = await ask({ subject: 'one' });
  const refused = await ask({ subject: 'two' });
  const ended = await ask({ subject: 'three' });
  for (const asked of [withdrawn, refused, ended]) expect(await open(pathIn(asked))).toContain('value="send"');
  await status(requestIn(withdrawn), { withdraw: true });
  expect(wordsOf(await press(pathIn(withdrawn)))).toMatch(/Not sent\s+This was called off in the chat\./);
  expect(wordsOf(await press(pathIn(refused), 'dont-send'))).toMatch(/Not sent\s+Nothing was saved\./);
  expect(wordsOf(await press(pathIn(refused)))).toMatch(/Not sent\s+Nothing was saved\./);
  later(10);
  expect(wordsOf(await press(pathIn(ended)))).toMatch(LEFT_ALONE);
  for (const asked of [withdrawn, refused, ended]) expect(await open(pathIn(asked))).not.toContain('value="send"');
  expect(changesAt(h)).toEqual([]);
});

test('T-P4: the action is worked out again at the press, and another one than was shown is not sent', async () => {
  quiet();
  const { h, browser, ask, press, status } = await connectedPage();
  const asked = await ask();
  await saveSignature(browser, { text: 'a new signature' });
  expect(wordsOf(await press(pathIn(asked)))).toMatch(/Not sent.*no longer exactly what the person was shown/s);
  expect((await status(requestIn(asked))).text).toContain('no longer exactly what the person was shown');
  expect(changesAt(h)).toEqual([]);
});

for (const { kind } of PAGE_KINDS) {
  test(`T-N6: ${kind}: a page that is left alone asks nothing of Microsoft, sends and saves nothing, and says so`, async () => {
    quiet();
    holdTime();
    const { h, ask, open, press, status } = await connectedPage(kind);
    const asked = await ask();
    await pass(10 * MINUTE - 1000);
    expect(await open(pathIn(asked))).toContain('value="send"');
    h.calls.length = 0;
    const rows = auditRows(h).length;
    await pass(1000);
    await pass(5 * MINUTE);
    // Neither at Microsoft nor in the vault, and there is no call that could have a row.
    expect(h.calls).toEqual([]);
    expect(auditRows(h)).toHaveLength(rows);
    for (const html of [await open(pathIn(asked)), await press(pathIn(asked)), await press(pathIn(asked), 'dont-send')]) {
      expect(wordsOf(html)).toMatch(LEFT_ALONE);
      expect(html).not.toMatch(/Draft|value="send"|http-equiv="refresh"/);
    }
    const told = (await status(requestIn(asked))).text;
    expect(told).toMatch(/The time was up, and the person did not press Send\. Nothing was sent and nothing was saved\./);
    expect(told).not.toMatch(/draft/i);
    expect(h.calls).toEqual([]);
    // It is remembered for 60 minutes from its start.
    await pass(43 * MINUTE);
    expect(wordsOf(await open(pathIn(asked)))).toMatch(LEFT_ALONE);
    expect(h.calls).toEqual([]);
  });
}

type PageOf = Awaited<ReturnType<typeof connectedPage>>;
type AskedOf = Awaited<ReturnType<PageOf['ask']>>;
const ACTS: Record<string, (page: PageOf, asked: AskedOf) => Promise<unknown>> = {
  press: ({ press }, asked) => press(pathIn(asked)),
  'page load': ({ open }, asked) => open(pathIn(asked)),
  withdrawal: ({ status }, asked) => status(requestIn(asked), { withdraw: true }),
  question: ({ status }, asked) => status(requestIn(asked)),
};
for (const [name, act] of Object.entries(ACTS)) {
  test(`T-N6: a ${name} at that very moment leads to one send at most, and never to a draft that stays`, async () => {
    quiet();
    for (const isUp of [true, false]) {
      for (const isTimerFirst of [true, false]) {
        holdTime();
        const page = await connectedPage();
        const asked = await page.ask();
        await pass(10 * MINUTE - 1);
        // The clock says so already, and the timer has not come yet.
        if (isUp) vi.setSystemTime(Date.now() + 1);
        const both = [() => act(page, asked), () => pass(1)];
        await Promise.all((isTimerFirst ? both.toReversed() : both).map((begin) => begin()));
        await vi.waitFor(async () => expect((await page.status(requestIn(asked))).text).not.toMatch(/now\. Ask again/));
        await pass(MINUTE);
        const what = `${name}, up: ${isUp}, timer first: ${isTimerFirst}`;
        const made = changesAt(page.h);
        // All of one send, or nothing at all.
        expect([0, SENT.length], what).toContain(made.length);
        if (isUp || name !== 'press') expect(made, what).toEqual([]);
        expect(auditRows(page.h).map(({ outcome }) => outcome), what).not.toContain('saved-as-draft');
        const { text } = await page.status(requestIn(asked));
        expect(text, what).toMatch(made.length > 0 ? /Microsoft accepted/ : /Nothing was sent and nothing was saved/);
        vi.useRealTimers();
      }
    }
  });
}

test("T-P5: Don't send, or a withdrawal, saves no draft, also when the time is up", async () => {
  quiet();
  holdTime();
  const { h, ask, press, status } = await connectedPage();
  await press(pathIn(await ask()), 'dont-send');
  await status(requestIn(await ask({ subject: 'other' })), { withdraw: true });
  await pass(15 * MINUTE);
  expect(changesAt(h)).toEqual([]);
});

test('T-P7: the same call while it waits gives the same request and link, with the time that is left', async () => {
  quiet();
  const { h, ask, press } = await connectedPage();
  const [one, two] = await Promise.all([ask(), ask()]);
  expect(pathIn(one)).toMatch(/^\/approvals\//);
  expect([pathIn(two), requestIn(two)]).toEqual([pathIn(one), requestIn(one)]);
  later(4);
  const again = await ask();
  expect([pathIn(again), requestIn(again)]).toEqual([pathIn(one), requestIn(one)]);
  expect(again.text).toMatch(/It is good for [56] minutes\./);
  expect(pathIn(await ask({ subject: 'other' }))).not.toBe(pathIn(one));
  await press(pathIn(one));
  await press(pathIn(two));
  expect(changesAt(h)).toEqual(SENT);
});

test('T-P7: the same message within 60 minutes after it was sent carries the warning, by card and by page, and needs a press of its own', async () => {
  quiet();
  const { h, browser, token, ask, open, press } = await connectedPage();
  const { show, press: pressCard } = cardOf(h, token);
  const WARNING = /This same message was already sent, \w{3} \d+, \d+:\d\d\s[AP]M, UTC\./;
  const first = await ask();
  expect(first.text).not.toMatch(WARNING);
  expect(wordsOf(await open(pathIn(first)))).not.toMatch(WARNING);
  await press(pathIn(first));
  expect(changesAt(h)).toHaveLength(2);

  const second = await ask();
  expect(pathIn(second)).not.toBe(pathIn(first));
  expect(second.text).toMatch(WARNING);
  expect(wordsOf(await open(pathIn(second)))).toMatch(WARNING);
  const key = keyOf(await callCard(h, token, 'cec_send_mail', EMAIL));
  expect((await show(key)).structuredContent?.card?.notice?.text).toBe('This same message was already sent,');
  expect(changesAt(h)).toHaveLength(2);
  await pressCard(key, 'send');
  expect(changesAt(h)).toHaveLength(4);

  // Sent by the card alone, it is told on the page too. After an hour it is not told any more.
  await pressCard(keyOf(await callCard(h, token, 'cec_send_mail', { ...EMAIL, subject: 'by card' })), 'send');
  const third = await ask({ subject: 'by card' });
  expect(third.text).toMatch(WARNING);
  await press(pathIn(third), 'dont-send');
  later(61);
  // By now Claude has a new token of the same person.
  const token2 = await connectClaude(h, browser, 'work');
  const late = await callNewer(h, token2, 'cec_send_mail', { ...EMAIL, subject: 'by card' }, { capabilities: {} });
  expect(late.text).toContain("Waiting for the person's approval");
  expect(late.text).not.toMatch(WARNING);
});

test('T-P7: a send that may have gone is told as that, on the page, in the chat and with the next request', async () => {
  quiet();
  const { ask, open, press, status } = await connectedPage('email', {
    graph: ({ url }) => (url.endsWith('/send') ? new Response(null, { status: 503 }) : undefined),
  });
  const asked = await ask();
  expect(wordsOf(await press(pathIn(asked)))).toMatch(/Sending did not finish\s+Look in Sent Items or the calendar before you try again\./);
  expect((await status(requestIn(asked))).text).toContain('may or may not have gone');
  const again = await ask();
  expect(again.text).toContain('A send of this same message had started, and it is not certain that it finished.');
  expect(wordsOf(await open(pathIn(again)))).toContain('A send of this same message had started');
});

test('T-P8: the status tool tells each state, and withdraws only what waits', async () => {
  quiet();
  const { h, ask, press, status } = await connectedPage('invite');
  const asked = await ask();
  const waiting = await status(requestIn(asked));
  expect(waiting).toMatchObject({ isError: false, text: expect.stringMatching(/^From: .* \(work\)\n.*waiting for the person's approval.*Nothing was sent/is) });
  expect(waiting.text).not.toContain(pathIn(asked));

  const withdrawn = await status(requestIn(asked), { withdraw: true });
  expect(withdrawn).toMatchObject({ isError: false, text: expect.stringMatching(/withdrawn.*Nothing was sent and nothing was saved/is) });
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_approval_status', alias: 'work', outcome: 'withdrawn', approval: 'none' });
  expect((await status(requestIn(asked))).text).toMatch(/withdrawn/i);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_approval_status', outcome: 'done' });

  const refused = await ask({ subject: 'two' });
  await press(pathIn(refused), 'dont-send');
  expect((await status(requestIn(refused))).text).toContain('The person declined this in the connector.');
  expect(changesAt(h)).toEqual([]);

  const sent = await ask({ subject: 'three' });
  await press(pathIn(sent));
  expect((await status(requestIn(sent))).text).toContain('Microsoft saved the event');
  expect((await status(requestIn(sent), { withdraw: true })).text).toMatch(/not withdrawn.*Microsoft saved the event/s);
  expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'done' });
  expect(changesAt(h)).toEqual(['/me/events']);
});

test('T-P8: while it is being sent that is told, and a withdrawal comes too late', async () => {
  quiet();
  let release: () => void = () => undefined;
  const held = new Promise<undefined>((resolve) => {
    release = () => resolve(undefined);
  });
  let holds = false;
  const { h, ask, open, press, status } = await connectedPage('email', { renewal: () => (holds ? held : undefined) });
  const asked = await ask();
  holds = true;
  const running = press(pathIn(asked));
  await vi.waitFor(async () => expect((await status(requestIn(asked))).text).toContain('is being done now'));
  expect((await status(requestIn(asked), { withdraw: true })).text).toMatch(/not withdrawn.*is being done now/s);
  const same = await ask();
  expect(same.text).toContain('is being done now');
  expect(same.text).not.toContain('/approvals/');
  const page = await open(pathIn(asked));
  expect(page).toContain('Being sent');
  expect(page).toContain('http-equiv="refresh"');
  // Another press while the first one is on its way.
  for (const answer of ['send', 'dont-send'] as const) expect(await press(pathIn(asked), answer)).toContain('Being sent');
  release();
  await running;
  expect(changesAt(h)).toEqual(SENT);
});

test('T-P8: it works on a read-only account, and takes nothing that would approve or lengthen a request', async () => {
  quiet();
  const { h, token, setReadOnly, ask, status } = await connectedPage();
  const asked = await ask();
  await setReadOnly('work', 'on');
  for (const more of [{ approve: true }, { send: true }, { answer: 'send' }, { minutes: 30 }, { withdraw: 'yes' }, { withdraw: false }]) {
    expect(await status(requestIn(asked), more), JSON.stringify(more)).toMatchObject({ isError: true, text: expect.stringMatching(/Nothing was done\.$/) });
  }
  expect((await status(requestIn(asked))).isError).toBe(false);
  expect((await status(requestIn(asked), { withdraw: true })).text).toMatch(/withdrawn/i);
  expect(changesAt(h)).toEqual([]);
  for (const capabilities of [{}, FORM_AND_LINK, CARD]) {
    const tool = (await toolsFor(h, token, capabilities)).find(({ name }) => name === 'cec_approval_status');
    expect(tool).toMatchObject({ title: 'Approval: outcome or withdraw' });
    expect(tool?.description).toMatch(/withdraw the request first/);
    expect(tool?.description).toMatch(/broke off, ask for the outcome before trying again/);
  }
});

test('T-P8: a request of another person or account, a made-up one, the link itself and one from before a restart are not known', async () => {
  quiet();
  const { h, browser, token, setReadOnly, ask, open, press, status } = await connectedPage();
  const asked = await ask();
  await setReadOnly('personal', 'off');
  const other = await otherPerson(h);
  const NOT_KNOWN = { isError: true, text: expect.stringMatching(/not known/) };
  for (const more of [{}, { withdraw: true }]) {
    expect(await status(requestIn(asked), more, other.token)).toMatchObject(NOT_KNOWN);
    expect(await status(requestIn(asked), { alias: 'personal', ...more })).toMatchObject(NOT_KNOWN);
    for (const wrong of ['made-up', '', undefined, 7, pathIn(asked).split('/').at(-1), 'constructor']) expect(await status(wrong, more)).toMatchObject(NOT_KNOWN);
  }
  expect((await status(requestIn(asked), { alias: 'nobody' })).text).toContain('No account "nobody"');
  // It still waits.
  expect(await open(pathIn(asked))).toContain('value="send"');

  const restarted = await harness({ stateDir: h.stateDir, sendEnabled: true, ...CARD_ON });
  const after = await callNewer(restarted, token, 'cec_approval_status', { alias: 'work', request: requestIn(asked) }, { capabilities: {} });
  expect(after).toMatchObject(NOT_KNOWN);
  expect(changesAt(restarted)).toEqual([]);
  // The end of one is remembered for an hour from its start.
  await press(pathIn(asked));
  later(58);
  expect((await status(requestIn(asked))).isError).toBe(false);
  later(3);
  // By now Claude has a new token of the same person.
  expect(await status(requestIn(asked), {}, await connectClaude(h, browser, 'work'))).toMatchObject(NOT_KNOWN);
});

test('T-P9: an answer to a box or a held-open link from before sends nothing, saves nothing and makes no request', async () => {
  quiet();
  const before = await connectedMailBox();
  const box = await before.call();
  const link = await before.call({ body: LONG_BODY });
  expect([box.request?.mode, link.request?.mode]).toEqual(['form', 'url']);
  // The same copy, with the card switched on since.
  const h = await harness({ stateDir: before.h.stateDir, sendEnabled: true, ...CARD_ON });
  for (const [name, value] of before.h.vault) h.vault.set(name, value);
  for (const capabilities of [{}, FORM_AND_LINK, CARD_AND_BOX]) {
    for (const [args, state] of [
      [EMAIL, box.state],
      [{ ...EMAIL, body: LONG_BODY }, link.state],
      [EMAIL, 'made-up'],
      [EMAIL, undefined],
    ] as const) {
      for (const action of ['accept', 'decline', 'cancel']) {
        const answer = await callNewer(h, before.token, 'cec_send_mail', args, { action, state, capabilities });
        expect(answer).toMatchObject({ isError: true, text: expect.stringContaining('Nothing was done.') });
        expect(answer.request).toBeUndefined();
        expect(answer.text).not.toContain('/approvals/');
      }
    }
  }
  expect(h.calls).toEqual([]);
  // The call without such an answer gets the link.
  const plain = await mcp(h, 'tools/call', { name: 'cec_send_mail', arguments: EMAIL }, before.token);
  expect(JSON.stringify(await plain.json())).toContain('/approvals/');
  expect(changesAt(h)).toEqual([]);
});
