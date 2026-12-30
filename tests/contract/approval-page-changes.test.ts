import { afterEach, describe, expect, test, vi } from 'vitest';
import { connectClaude, openBrowser } from '../browser.js';
import { filesOnlyConfig, GRAPH, ORIGIN, type Harness } from '../helpers.js';
import { connectedBetween } from '../sample-between.js';
import { callNewer, changesAt, FORM, FORM_AND_LINK, newer } from '../sample-box.js';
import { callCard, CARD, cardOf, keyOf, textOf } from '../sample-card.js';
import { CHANGES, connectedChange, type Change } from '../sample-changes.js';
import { changeContact, connectedContacts, fullContact } from '../sample-contacts.js';
import { WORK_DRIVE, PERSONAL_DRIVE } from '../sample-finding.js';
import { HOSTILE, quiet } from '../sample-hostile.js';
import { connectedBoxes, mailIn, mails, REPLY_ON } from '../sample-mailbox.js';
import { connectedOwn, onIt, ownMeeting, theirMeeting } from '../sample-own.js';
import { MINUTE, pathIn, requestIn, wordsOf } from '../sample-page.js';
import { onPlannerScreen, sampleDetails, samplePlan, samplePlanTask } from '../sample-plans.js';
import { connectedTasks } from '../sample-tasks.js';
import { auditRows, callTool } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const holdTime = () => vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'] });
const flat = (text: string) => text.replace(/\s+/g, ' ').trim();
const wordsOn = (html: string) => flat(wordsOf(html));
const buttonsOn = (html: string) => [...html.matchAll(/<button[^>]* value="([\w-]+)">([^<]*)</g)].map(([, value, label]) => [value, label?.replaceAll('&#39;', "'")]);
/** Every text in what the card is given, however deep. Not the marks and numbers beside them. */
const textsIn = (value: unknown): string[] =>
  typeof value === 'string' ? [value] : value !== null && typeof value === 'object' ? Object.entries(value).flatMap(([name, each]) => (name === 'look' ? [] : textsIn(each))) : [];
const byName = (tool: string): Change => {
  const found = CHANGES.find((change) => change.tool === tool);
  if (!found) throw new Error(`No sample for ${tool}`);
  return found;
};

/** Somebody else who uses the same copy, with a sign-in of their own. */
async function otherPerson(h: Harness) {
  h.idToken.oid = '66666666-6666-4666-8666-666666666666';
  const browser = openBrowser(h);
  const token = await connectClaude(h, browser, 'work');
  delete h.idToken.oid;
  return { browser, token };
}

describe.each(CHANGES)('$what', (change) => {
  const { what, tool, title, buttons, ends } = change;

  test(`T-X9: ${what}: an app without the card gets a link, and the page shows all that the card shows, with its title and buttons`, async () => {
    quiet();
    const { h, ask, open, onCard, args } = await connectedChange(change);
    const { view } = await onCard();
    const asked = await ask();
    expect(asked.text).toMatch(
      /^From: .+ \(work\)\nWaiting for the person's approval on the connector's page\. Nothing was done yet\. Give the person this link as it is: \S+\. It is good for 10 minutes\. Only the person may press a button there: never open the page or press for them, and do not do this another way\. Request: [\w-]+\. If nobody answers in that time, nothing is done\.$/,
    );
    expect([asked.isError, asked.request, asked.state]).toEqual([false, undefined, undefined]);
    for (const capabilities of [FORM, FORM_AND_LINK]) expect(pathIn(await ask({}, capabilities))).toBe(pathIn(asked));

    const html = await open(pathIn(asked));
    const page = wordsOn(html);
    expect(html).toContain(`<h1>${title}</h1>`);
    expect(view.title).toBe(title);
    expect(buttonsOn(html)).toEqual([['send', buttons[0]], ['dont-send', buttons[1]]]);
    expect([view.labels.send, view.labels.discard, view.buttons]).toEqual([...buttons, ['send', 'discard']]);
    const texts = textsIn(view.content);
    expect(texts.length).toBeGreaterThan(4);
    for (const text of texts) expect(text.startsWith('https://') ? html : page, text).toContain(flat(text));
    // Somebody outside is marked on both.
    expect(page.split('(outside)').length).toBe(JSON.stringify(view).split('"isOutside":true').length);
    expect(page).toContain(`Nothing is done until you press ${buttons[0]}.`);
    expect(page).not.toMatch(/draft|Send this|regular chat/i);
    expect(html).not.toMatch(/<script|<b>all|javascript:/i);
    expect(html).toContain('http-equiv="refresh"');
    expect(changesAt(h)).toEqual([]);
    expect(args).toBeDefined();
  });

  test(`T-X9: ${what}: one press does it once, as on the card, and the page and Claude hear what became of it`, async () => {
    quiet();
    const card = await connectedChange(change);
    await card.h.app.request('/');
    const { press: pressCard } = cardOf(card.h, card.token);
    const done = await pressCard((await card.onCard()).key, 'send');
    const mask = (paths: string[]) => paths.map((path) => path.replace(/[\da-f]{8}(-[\da-f]{4}){3}-[\da-f]{12}/g, 'UUID'));

    const { h, ask, open, press, status } = await connectedChange(change);
    const asked = await ask();
    await Promise.all([press(pathIn(asked)), press(pathIn(asked)), press(pathIn(asked))]);
    await press(pathIn(asked));
    await press(pathIn(asked), 'dont-send');
    expect(mask(changesAt(h))).toEqual(mask(changesAt(card.h)));
    expect(changesAt(h).length).toBeGreaterThan(0);

    const html = await open(pathIn(asked));
    expect(html).toContain(`<h1>${ends.done}</h1>`);
    const detail = done.structuredContent?.card?.detail ?? 'nothing';
    expect(wordsOn(html)).toContain(flat(detail).replace('the card showed', 'the page showed'));
    expect(wordsOn(html)).not.toMatch(/\bcard\b/);
    expect(buttonsOn(html)).toEqual([]);
    const { text, isError } = await status(requestIn(asked));
    expect(isError).toBe(false);
    expect(text).toContain(`The person pressed ${buttons[0]} on the connector's page.`);
    expect(text).not.toMatch(/\bcard\b/);
    const rows = auditRows(h).filter((row) => row.approval === 'page');
    expect(rows).toMatchObject([{ tool, alias: 'work', outcome: 'done' }]);
  });

  test(`T-X9: ${what}: the other button, time over, withdrawn, changed in between and a second person do nothing`, async () => {
    quiet();
    const { h, args, ask, open, press, status, meddle, call } = await connectedChange(change);
    expect(args).toBeDefined();
    holdTime();

    const refused = await ask();
    const other = await otherPerson(h);
    for (const html of [await open(pathIn(refused), other.browser), await press(pathIn(refused), 'send', other.browser), await press(pathIn(refused), 'dont-send', other.browser)]) {
      expect(wordsOn(html)).toContain('This approval is not there any more');
      expect(html).not.toContain(title);
    }
    expect((await status(requestIn(refused), { withdraw: true }, other.token)).isError).toBe(true);
    const no = await press(pathIn(refused), 'dont-send');
    expect(wordsOn(no)).toContain(`${ends.not} Nothing was done.`);
    await press(pathIn(refused));
    expect((await status(requestIn(refused))).text).toContain('The person declined this in the connector. Nothing was done');
    expect(auditRows(h).filter(({ outcome }) => outcome === 'declined')).toMatchObject([{ tool, alias: 'work' }]);

    const withdrawn = await ask();
    expect(pathIn(withdrawn)).not.toBe(pathIn(refused));
    expect((await status(requestIn(withdrawn))).text).toContain('Nothing was done yet.');
    expect((await status(requestIn(withdrawn), { withdraw: true })).text).toMatch(/This request was withdrawn\. Nothing was done\.$/);
    expect(wordsOn(await press(pathIn(withdrawn)))).toContain(`${ends.not} Nothing was done. This was called off in the chat.`);

    const late = await ask();
    h.calls.length = 0;
    await vi.advanceTimersByTimeAsync(10 * MINUTE);
    for (const html of [await open(pathIn(late)), await press(pathIn(late))]) {
      expect(wordsOn(html)).toContain('Expired Nothing was done. The time was up. Ask Claude for it again if you still want it.');
      expect(html).not.toMatch(/value="send"|refresh/);
    }
    const told = (await status(requestIn(late))).text;
    expect(told).toContain('The time was up, and the person did not press the button. Nothing was done.');
    expect(told).not.toMatch(/sent|saved|draft/i);
    expect(h.calls).toEqual([]);

    const changed = await callNewer(h, await connectClaude(h, openBrowser(h), 'work'), tool, call, { capabilities: {} });
    meddle();
    const after = await press(pathIn(changed));
    expect(after).toContain(`<h1>${ends.not}</h1>`);
    expect(wordsOn(after)).toContain('Nothing was done');
    expect(wordsOn(after)).toMatch(/no longer exactly what the person was shown|changed|not/);
    expect(changesAt(h)).toEqual([]);
  });
});

test('T-X9: what Microsoft leaves open is told as that, with where to look, on the page and with the next request', async () => {
  quiet();
  for (const [tool, isIt] of [
    ['cec_change_contact', (method: string) => method === 'PATCH'],
    ['cec_cancel_event', (method: string) => method === 'POST'],
  ] as const) {
    const change = byName(tool);
    const { ask, open, press, status } = await connectedChange(change, { graph: ({ method, url }) => (url.startsWith(GRAPH) && isIt(method) ? new Response(null, { status: 503 }) : undefined) });
    const asked = await ask();
    const html = await press(pathIn(asked));
    expect(html, tool).toContain('<h1>Not finished</h1>');
    expect(wordsOn(html)).toMatch(/did not finish|not certain/);
    expect((await status(requestIn(asked))).text).toMatch(/did not finish|not certain/);
    const again = await ask();
    const WARNING = 'This same change had started, and it is not certain that it finished. Look first whether it was made. It was started';
    expect(again.text).toContain(WARNING);
    expect(wordsOn(await open(pathIn(again)))).toContain(WARNING);
  }
});

test('T-X9: the same change within the hour says so by card and page, and needs a press of its own', async () => {
  quiet();
  const contact = fullContact();
  const { h, token, browser } = await connectedContacts([contact]);
  const call = { alias: 'work', contact_id: 'anna', company: 'new company' };
  const ask = () => callNewer(h, token, 'cec_change_contact', call, { capabilities: {} });
  await browser.post(pathIn(await ask()), { answer: 'send' });
  expect(changesAt(h)).toHaveLength(1);
  changeContact(contact, { companyName: 'theirs' });
  const again = await ask();
  expect(again.text).toMatch(/This same change was already made, \w{3} \d+, \d+:\d\d\s[AP]M, UTC\./);
  expect(wordsOn(await (await browser.get(pathIn(again))).text())).toMatch(/This same change was already made, \w{3} \d+/);
  const { show } = cardOf(h, token);
  expect((await show(keyOf(await callCard(h, token, 'cec_change_contact', call)))).structuredContent?.card?.notice?.text).toBe('This same change was already made,');
  expect(changesAt(h)).toHaveLength(1);
});

test("T-X9: new items of a checklist are on the page in the order in which Planner's screen shows them after the press", async () => {
  quiet();
  const plan = samplePlan('plan', [samplePlanTask('a')]);
  plan.details.a = sampleDetails('a', '', { s1: { title: 'there', orderHint: '8585' } });
  const { h, token, browser } = await connectedTasks([], { planner: { plans: [plan] } });
  const asked = await callNewer(h, token, 'cec_save_shared_tasks', { alias: 'work', tasks: [{ plan_id: 'plan', task_id: 'a', checklist: [{ text: 'one' }, { text: 'two' }, { text: 'three' }] }] }, { capabilities: {} });
  const page = wordsOn(await (await browser.get(pathIn(asked))).text());
  expect(page).toMatch(/"one".*"two".*"three"/);
  await browser.post(pathIn(asked), { answer: 'send' });
  expect(onPlannerScreen(plan.details.a)).toEqual(['there', 'one', 'two', 'three']);
});

test('T-X9: files of another account are copied after the press on the page, and their rows say that the page approved them', async () => {
  quiet();
  const { h, token, browser, ended, puts } = await connectedBetween({ config: filesOnlyConfig() });
  const asked = await callNewer(h, token, 'cec_share_files', { alias: 'work', action: 'copy', from_alias: 'personal', files: [`${PERSONAL_DRIVE}/home`], folder: `${WORK_DRIVE}/to` }, { capabilities: {} });
  expect(wordsOn(await (await browser.get(pathIn(asked))).text())).toMatch(/Copy this file from "personal" to "work"\?.*zzhome\.pdf/);
  expect(puts()).toEqual([]);
  await browser.post(pathIn(asked), { answer: 'send' });
  const { text } = await callNewer(h, token, 'cec_approval_status', { alias: 'work', request: requestIn(asked) }, { capabilities: {} });
  await ended(text);
  expect(puts()).toHaveLength(1);
  expect(auditRows(h).filter(({ approval }) => approval === 'page').length).toBeGreaterThan(1);
  expect(auditRows(h).map(({ approval }) => approval)).not.toContain('card');
});

test('T-X9: an account for files alone gets the page too, with its outcome and withdrawal, and nothing is asked of its mailbox', async () => {
  quiet();
  const files = await connectedBetween({ config: filesOnlyConfig() });
  files.reset();
  const { h, token, browser } = files;
  const { stub } = files;
  const ask = (file: string) => callNewer(h, token, 'cec_end_link', { alias: 'personal', file: `${PERSONAL_DRIVE}/${file}`, link: '0'.repeat(32) }, { capabilities: {} });
  expect(stub).toBeDefined();
  // No such link, which is found out in its OneDrive alone.
  expect((await ask('home')).text).toContain('no sharing link with this ID');
  // Its own OneDrive has nothing to copy into a shared place here, so moving out of one stands for the rest.
  const asked = await callNewer(h, token, 'cec_share_files', { alias: 'personal', action: 'copy', files: [`${PERSONAL_DRIVE}/home`], folder: 'top' }, { capabilities: {} });
  expect(h.calls.map(({ url }) => url).filter((url) => /mailbox/i.test(url))).toEqual([]);
  expect(asked.text).toContain('/approvals/');
  expect(wordsOn(await (await browser.get(pathIn(asked))).text())).toMatch(/It ends at \d+:\d\d\s[AP]M, UTC\./);
  const status = (more: object = {}) => callNewer(h, token, 'cec_approval_status', { alias: 'personal', request: requestIn(asked), ...more }, { capabilities: {} });
  expect(await status()).toMatchObject({ isError: false, text: expect.stringContaining('Still waiting') });
  expect((await status({ withdraw: true })).text).toMatch(/withdrawn\. Nothing was done\.$/);
});

const NINE = [...new Set(CHANGES.map(({ tool }) => tool))];

test('T-X10: the nine tools are listed for an app without the card, in words of the page, and for one with it as before', async () => {
  quiet();
  expect(NINE).toHaveLength(9);
  for (const change of CHANGES) {
    const { h, token } = await connectedChange(change);
    const listFor = async (capabilities: object) =>
      ((await (await newer(h, 'tools/list', {}, token, capabilities)).json()) as { result: { tools: { name: string; description: string; inputSchema: object; _meta?: object }[] } }).result.tools;
    const [plain, card] = [await listFor({}), await listFor(CARD)].map((tools) => tools.find(({ name }) => name === change.tool));
    expect(plain?.description, change.tool).toMatch(/link to a page of this connector, which you give the person/);
    expect(plain?.description, change.tool).toMatch(/Without an answer nothing is done\./);
    expect(JSON.stringify(plain), change.tool).not.toMatch(/\bcards?\b|regular chat/i);
    expect(plain?._meta).toBeUndefined();
    expect(card?.description, change.tool).toMatch(/\bcard\b/);
    expect(card?.description, change.tool).not.toMatch(/link to a page/);
    expect(JSON.stringify(await listFor({}))).not.toMatch(/on a card/);
  }
});

test.each(NINE)('T-X10: %s: with the card it is the card, and a code or an answer to a box from before does nothing', async (tool) => {
  quiet();
  const { h, token, call, onCard, ask } = await connectedChange(byName(tool));
  const { key } = await onCard();
  expect(key).toMatch(/^[\w-]{43}$/);
  h.calls.length = 0;
  for (const code of ['ABCD-EF', '', null]) {
    expect(await ask({ confirm_code: code })).toMatchObject({ isError: true, text: expect.stringMatching(/takes no confirm_code: the person approves on a page of the connector\. Nothing was done\.$/) });
  }
  for (const capabilities of [{}, FORM_AND_LINK, CARD]) {
    for (const action of ['accept', 'decline', 'cancel']) {
      for (const state of ['made-up', undefined]) {
        const answer = await callNewer(h, token, tool, call, { action, state, capabilities });
        expect(answer).toMatchObject({ isError: true, text: expect.stringContaining('Nothing was done.') });
        expect([answer.request, answer.text.includes('/approvals/')]).toEqual([undefined, false]);
      }
    }
  }
  expect(h.calls).toEqual([]);
  // An app of an older version, which declares nothing with a call.
  const older = await callTool(h, token, tool, call);
  expect(older.text).toContain(`${ORIGIN}/approvals/`);
  expect(older.text).not.toContain('regular chat');
  expect(changesAt(h)).toEqual([]);
  // The card that waits is not touched by any of it.
  expect((await cardOf(h, token).press(key, 'send')).isError).toBeUndefined();
});

test('T-X10: an app without the card can look at the out-of-office reply, and gets no page for that', async () => {
  const { h, token } = await connectedBoxes({ reply: { ...REPLY_ON } });
  const shown = await callNewer(h, token, 'cec_out_of_office', { alias: 'work', action: 'show' }, { capabilities: {} });
  expect(shown).toMatchObject({ isError: false, text: expect.stringContaining('Nothing was changed.') });
  expect(shown.text).not.toContain('/approvals/');
});

test('T-X10: a read-only account gets no page, and one that is made read-only before the press changes nothing', async () => {
  quiet();
  const { h, browser, ask, press } = await connectedChange(byName('cec_change_contact'));
  const asked = await ask();
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'on' });
  expect(wordsOn(await press(pathIn(asked)))).toMatch(/Nothing was changed .*is read-only/);
  expect((await ask()).text).toContain('is read-only');
  expect(changesAt(h)).toEqual([]);
});

test('T-X10: hostile names and texts on the page stay text', async () => {
  quiet();
  const emailAddress = { name: HOSTILE, address: 'anna@sample.test' };
  const fields = { subject: HOSTILE, location: { displayName: HOSTILE }, attendees: [{ ...onIt('anna'), emailAddress }], organizer: { emailAddress } };
  const contacts = await connectedContacts([fullContact({ displayName: HOSTILE, companyName: HOSTILE, personalNotes: HOSTILE })]);
  const boxes = await connectedBoxes({ messages: [...mails(11), mailIn('bad', 'f-inbox', { subject: HOSTILE, from: { emailAddress } })], reply: { ...REPLY_ON, internalReplyMessage: HOSTILE.replaceAll('<', '&lt;') } });
  const plan = samplePlan('plan', [samplePlanTask('a', { title: HOSTILE })], { title: HOSTILE });
  plan.details.a = sampleDetails('a', HOSTILE);
  const tasks = await connectedTasks([], { planner: { plans: [plan] } });
  const files = await connectedBetween();
  Object.assign(files.itemOf('a'), { name: HOSTILE.replace(/[/\r\n]/g, ' '), webUrl: 'javascript:zz()' });
  const [mine, theirs] = [await connectedOwn([ownMeeting(fields)]), await connectedOwn([theirMeeting(fields)])];
  for (const [{ h, token, browser }, tool, args] of [
    [mine, 'cec_change_event', { event_id: 'a', subject: 'x' }],
    [mine, 'cec_cancel_event', { event_id: 'a', message: HOSTILE.replace(/\s+/g, ' ') }],
    [theirs, 'cec_answer_invite', { event_id: 'a', answer: 'accept' }],
    [contacts, 'cec_change_contact', { contact_id: 'anna', company: 'x', notes: 'x' }],
    [boxes, 'cec_file_many_mails', { message_ids: [...mails(11), { id: 'bad' }].map(({ id }) => id), folder_id: 'f-customers' }],
    [boxes, 'cec_out_of_office', { action: 'off', clear_texts: true }],
    [tasks, 'cec_save_shared_tasks', { tasks: [{ plan_id: 'plan', task_id: 'a', notes: 'x' }] }],
    [files, 'cec_share_files', { action: 'copy', files: [`${WORK_DRIVE}/a`], folder: `${WORK_DRIVE}/shared` }],
  ] as const) {
    const asked = await callNewer(h, token, tool, { alias: 'work', ...args }, { capabilities: {} });
    // Nothing from Microsoft in what Claude is told.
    expect(asked.text, tool).toMatch(/Waiting for the person's approval/);
    // The made-up words themselves: a random link can have any two letters in it.
    expect(asked.text, tool).not.toMatch(/zzevil|zzscript|b!zz/);
    const answer = await browser.get(pathIn(asked));
    const html = await answer.text();
    expect(wordsOf(html), tool).toContain('zzevil');
    expect(html, tool).not.toMatch(/<(?:img|script|iframe)|href="(?!https:\/\/)|\u202E/);
    expect(buttonsOn(html), tool).toHaveLength(2);
    expect(html.match(/<form/g), tool).toHaveLength(1);
    expect(answer.headers.get('content-security-policy'), tool).not.toContain('script-src');
  }
});

test('T-X10: with the card a press says what it said before', async () => {
  quiet();
  const { h, token, onCard } = await connectedChange(byName('cec_cancel_event'));
  const { key } = await onCard();
  const done = await cardOf(h, token).press(key, 'send');
  expect(textOf(done)).toMatch(/^The person pressed Cancel meeting on the card\. Microsoft accepted the cancelling/);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_card_press', approval: 'card' });
});
