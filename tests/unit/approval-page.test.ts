import { afterEach, expect, test, vi } from 'vitest';
import { Requests } from '../../src/guardrails/requests.js';
import { SentBefore } from '../../src/guardrails/sent-before.js';
import { writtenState } from '../browser.js';
import type { HarnessOptions } from '../helpers.js';
import { callNewer, FORM, FORM_AND_LINK, LONG_BODY } from '../sample-box.js';
import { callCard, CARD, CARD_AND_BOX, cardOf, keyOf } from '../sample-card.js';
import { HOSTILE, quiet } from '../sample-hostile.js';
import { BODY, EMAIL, SUBJECT } from '../sample-mail.js';
import { connectedPage, MINUTE, PAGE_KINDS, pathIn, requestIn, wordsOf } from '../sample-page.js';
import { connectedAnswering, EARLIER, original, ORIGINAL_ID } from '../sample-reply.js';
import { png, saveSignature } from '../sample-signature.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const inZone =
  (zone: string): HarnessOptions['graph'] =>
  ({ url }) => (url.endsWith('/me/mailboxSettings/timeZone') ? Response.json({ value: zone }) : undefined);

for (const { kind, title } of PAGE_KINDS) {
  test(`T-P3: ${kind}: the page has its title, its time, both buttons and no script, and loads itself anew while it waits`, async () => {
    quiet();
    vi.useFakeTimers({ toFake: ['Date'], now: Date.parse('2027-01-15T15:00:30Z') });
    const { browser, ask, press } = await connectedPage(kind);
    const path = pathIn(await ask());
    const response = await browser.get(path);
    expect(response.headers.get('content-security-policy')).toBe(
      "default-src 'none'; img-src 'self' data:; style-src 'unsafe-inline'; base-uri 'none'; frame-ancestors 'none'",
    );
    const html = await response.text();
    expect(html).toContain(`<h1>${title}</h1>`);
    const words = wordsOf(html);
    // The stub for answering gives "Eastern Standard Time", and the others give no zone.
    const end = ['reply', 'forward'].includes(kind) ? /ends at 10:10\sAM, America\/New_York\./ : /ends at 3:10\sPM, UTC\./;
    expect(words).toMatch(/Claude prepared this\. Nothing is sent until you press Send\. It ends at /);
    expect(words).toMatch(end);
    expect(words).toContain('10 minutes');
    expect(words).toContain('If nobody answers in that time, nothing is sent and nothing is saved.');
    expect(words).not.toMatch(/draft/i);
    expect(html).toMatch(/value="send">Send<\/button>.*value="dont-send">Don't send<\/button>/s);
    expect(html).toContain('<meta http-equiv="refresh" content="30">');
    expect(html).not.toMatch(/<script|src="http|url\(/i);
    const done = await press(path);
    expect(wordsOf(done)).toMatch(/Sent\s+Microsoft accepted it\. That does not mean it was delivered\./);
    expect(done).not.toMatch(/refresh|<button/);
  });
}

test('T-P3: an email is shown as it will look, also without a signature, with one, with a file and when it is long', async () => {
  quiet();
  const { browser, ask, open } = await connectedPage();
  const body = `${BODY} https://site.sample.test/a`;
  const plain = await open(pathIn(await ask({ body, cc: ['third.person@sample.test'] })));
  expect(plain).toContain('font-family:Calibri');
  expect(plain).toContain('sample body words<br>and a second line');
  expect(plain).toContain('<a href="https://site.sample.test/a">');
  const words = wordsOf(plain);
  for (const fact of [
    'From: sample work sign-in name (work)',
    'Send 1 email from "work"',
    'To (2): first.person@sample.test (outside), second.person@sample.test (outside)',
    'Cc (1): third.person@sample.test (outside)',
    `Subject: "${SUBJECT}"`,
    'Signature: none',
  ]) {
    expect(words).toContain(fact);
  }
  await saveSignature(browser, { text: 'Sample Owner', logo: png() });
  const signed = await open(pathIn(await ask({ attachments: [{ name: 'notes.txt', text: 'all of the written words' }] })));
  expect(signed).toContain('Sample Owner');
  expect(signed).toContain('src="data:image/png;base64,');
  expect(wordsOf(signed)).toMatch(/notes\.txt.*all of the written words/s);
  const long = wordsOf(await open(pathIn(await ask({ body: LONG_BODY }))));
  expect(long).toContain('first sample line');
  expect(long).toContain('last sample line');
});

test('T-P3: a reply shows the earlier message too', async () => {
  quiet();
  const { ask, open } = await connectedPage('reply');
  const words = wordsOf(await open(pathIn(await ask())));
  for (const part of ['our new words', EARLIER, 'sender@sample.test', 'Earlier messages: go along, below the text']) expect(words).toContain(part);
});

test('T-P3: an invite shows day, time, time zone and people, and a Teams message where it goes and who can read it', async () => {
  quiet();
  const expected: Record<string, RegExp[]> = {
    invite: [
      /Attendees \(2\): first\.person@sample\.test \(outside\), second\.person@sample\.test \(outside\)/,
      /Start: Wed, Mar 11, 2037, 3:00\sPM, America\/New_York/,
      /End: Wed, Mar 11, 2037, 3:45\sPM, America\/New_York/,
      /Subject: "sample subject words"/,
      /Microsoft sends the invitations as soon as the event is saved/,
      /sample body words\nand a second line/,
    ],
    'chat message': [
      /To \(2\): "Sample First <First\.Person@sample\.test>".*"Sample Second <second\.person@sample\.test>"/,
      /Chat: a new group chat/,
      /sample chat words\nand a second line/,
    ],
    'channel post': [
      /Team: "Sample Alpha Team"/,
      /Channel: "Sample Notices"/,
      /People: everyone who can read this channel/,
      /sample chat words\nand a second line/,
    ],
  };
  for (const [kind, facts] of Object.entries(expected)) {
    const { ask, open } = await connectedPage(kind);
    const words = wordsOf(await open(pathIn(await ask())));
    for (const fact of [/From: sample work sign-in name \(work\)/, ...facts]) expect(words, kind).toMatch(fact);
  }
});

test('T-P3: hostile names, subjects and texts are text alone on the page', async () => {
  quiet();
  const oneLine = HOSTILE.replace(/[\r\n]+/g, ' ');
  const pages: string[] = [];
  const mail = await connectedPage();
  pages.push(await mail.open(pathIn(await mail.ask({ subject: oneLine, body: HOSTILE, attachments: [{ name: 'zz notes.txt', text: HOSTILE }] }))));
  const invite = await connectedPage('invite');
  pages.push(await invite.open(pathIn(await invite.ask({ subject: oneLine, body: HOSTILE }))));
  const chat = await connectedPage('chat message');
  pages.push(await chat.open(pathIn(await chat.ask({ text: HOSTILE }))));
  const message = original({
    subject: HOSTILE,
    body: { contentType: 'text', content: HOSTILE },
    from: { emailAddress: { name: HOSTILE, address: 'sender@sample.test' } },
  });
  const { h, token, browser } = await connectedAnswering(message, { approvalCardEnabled: true });
  const args = { alias: 'work', message_id: ORIGINAL_ID, text: HOSTILE, all: false };
  pages.push(await (await browser.get(pathIn(await callNewer(h, token, 'cec_reply_mail', args, { capabilities: {} })))).text());
  for (const html of pages) {
    expect(html).toContain('<h1>Send this');
    expect(wordsOf(html)).toContain('zzevil');
    expect(html).not.toMatch(/<(?:script|img|iframe)/i);
    expect(html).not.toContain('\u202E');
    expect(html.match(/<form/g)).toHaveLength(1);
    expect(html.match(/<button/g)).toHaveLength(2);
  }
});

test('T-P3: the end is told in the time zone of the mailbox, and in UTC where that cannot be read', async () => {
  quiet();
  vi.useFakeTimers({ toFake: ['Date'], now: Date.parse('2027-07-15T15:00:30Z') });
  for (const [zone, end] of [
    ['Eastern Standard Time', /ends at 11:10\sAM, America\/New_York\./],
    ['W. Europe Standard Time', /ends at 5:10\sPM, Europe\/Berlin\./],
    ['Asia/Tokyo', /ends at 12:10\sAM, Asia\/Tokyo\./],
    ['Customized Time Zone', /ends at 3:10\sPM, UTC\./],
    ['constructor', /ends at 3:10\sPM, UTC\./],
    ['<b>evil</b>', /ends at 3:10\sPM, UTC\./],
  ] as const) {
    const { ask, open } = await connectedPage('email', { graph: inZone(zone) });
    expect(wordsOf(await open(pathIn(await ask()))), zone).toMatch(end);
  }
});

test('T-N6: a request that is left alone lets go of what it was to send by its timer, without a call, and its end is known for an hour', () => {
  vi.useFakeTimers();
  const requests = new Requests(new SentBefore());
  const question = { personId: 'p', call: 'c', action: 'a', tool: 't', alias: 'work', identity: 'i', sender: 's', args: { body: 'zzwords' }, zone: 'UTC' };
  const request = requests.ask(question, () => ({ facts: [], text: 'zzwords', look: undefined, earlier: undefined, written: [] }));
  expect(JSON.stringify(request)).toContain('zzwords');
  vi.advanceTimersByTime(10 * 60_000);
  expect(request.state).toBe('expired');
  expect(JSON.stringify(request)).not.toContain('zzwords');
  // The last timer, which forgets it, comes without a call.
  expect(vi.getTimerCount()).toBe(1);
  vi.advanceTimersByTime(51 * 60_000);
  expect(vi.getTimerCount()).toBe(0);
});

test('T-P10: each approval that is asked for has one line in the log that says yes or no three times and holds nothing else', async () => {
  const [log] = quiet();
  const { h, token, ask, tool, args, status, open, press } = await connectedPage();
  const lines = () => log?.mock.calls.splice(0).map((call) => call.join(' '));
  lines();
  for (const [capabilities, said] of [
    [{}, 'card no, form no, link no'],
    [FORM, 'card no, form yes, link no'],
    [FORM_AND_LINK, 'card no, form yes, link yes'],
  ] as const) {
    const more = { subject: `zzmark ${said}` };
    const asked = await ask(more, capabilities);
    expect(lines()).toEqual([`Approval asked for: ${said}`]);
    // The same request again, its page and its outcome are no new approval.
    await ask(more, capabilities);
    await open(pathIn(asked));
    await status(requestIn(asked));
    await press(pathIn(asked), 'dont-send');
    expect(lines()).toEqual([]);
  }
  await callCard(h, token, tool, args, CARD);
  await callCard(h, token, tool, args, CARD_AND_BOX);
  expect(lines()).toEqual(['Approval asked for: card yes, form no, link no', 'Approval asked for: card yes, form yes, link yes']);
  await ask({ alias: 'nobody' });
  expect(lines()).toEqual([]);
  // What the app declared, not what the copy takes for granted.
  const assumed = await connectedPage('email', { approvalCardAssumed: true });
  lines();
  await assumed.ask();
  expect(lines()).toEqual(['Approval asked for: card no, form no, link no']);
});

test('T-P10: no address, name, subject, text, link or ID of a request is in any log, audit row or file', async () => {
  const logs = quiet();
  let fails = false;
  const { h, token, ask, open, press, status } = await connectedPage('email', {
    graph: ({ url }) => (fails && url.endsWith('/send') ? new Response('zzmark', { status: 503 }) : undefined),
  });
  const own = (word: string) => ({ to: [`zzmark.${word}@sample.test`], subject: `zzmark ${word}`, body: 'zzmark words' });
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'] });
  const sent = await ask(own('sent'));
  const declined = await ask(own('declined'));
  const withdrawn = await ask(own('withdrawn'));
  const unsure = await ask(own('unsure'));
  const left = await ask(own('left'));
  const asked = [sent, declined, withdrawn, unsure, left];
  for (const each of asked) await open(pathIn(each));
  await press(pathIn(sent));
  await press(pathIn(declined), 'dont-send');
  await status(requestIn(withdrawn), { withdraw: true });
  fails = true;
  await press(pathIn(unsure));
  await status(`${requestIn(sent)}x`);
  await vi.advanceTimersByTimeAsync(10 * MINUTE);
  const key = keyOf(await callCard(h, token, 'cec_send_mail', { ...EMAIL, ...own('card') }));
  await cardOf(h, token).press(key, 'discard');

  const kept = writtenState(h) + JSON.stringify(auditRows(h)) + JSON.stringify(logs.map((log) => log.mock.calls));
  expect(kept).not.toMatch(/zzmark/);
  expect(kept).not.toContain('/approvals/');
  for (const each of asked) {
    expect(pathIn(each)).toMatch(/^\/approvals\/[\w-]{43}$/);
    expect(requestIn(each).length).toBeGreaterThanOrEqual(22);
    for (const secret of [pathIn(each).slice('/approvals/'.length), requestIn(each)]) expect(kept).not.toContain(secret);
  }
  const outcomes = auditRows(h).map(({ outcome }) => outcome);
  for (const outcome of ['asked', 'done', 'declined', 'withdrawn', 'failed']) expect(outcomes).toContain(outcome);
});
