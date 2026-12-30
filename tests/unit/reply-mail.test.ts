import { afterEach, expect, test, vi } from 'vitest';
import { mcp } from '../helpers.js';
import { changesAt, LONG_BODY, pathOfPage } from '../sample-box.js';
import { addresses, connectedMail } from '../sample-mail.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { connectedAnswering, EARLIER, file, original, ORIGINAL_ID, OWNER, people, peopleIn, REPLY_ID } from '../sample-reply.js';
import { png, saveSignature, SIGNATURE } from '../sample-signature.js';
import { auditRows, codeIn } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

type Answering = Awaited<ReturnType<typeof connectedAnswering>>;
const quiet = () => vi.spyOn(console, 'error').mockImplementation(() => undefined);

/** Asks, says yes, and gives the answer. */
async function approve({ reply, forward }: Answering, what: 'reply' | 'forward', args: Record<string, unknown> = {}) {
  const ask = what === 'reply' ? reply : forward;
  const asked = await ask(args);
  return { message: asked.request?.message ?? '', sent: await ask(args, { action: 'accept', state: asked.state }) };
}

test('T-H9: a reply, a reply to all and a forward reach exactly the people in the box, with the earlier message below', async () => {
  const files = [file('offer.pdf', 12_000), file('picture.png', 500, true)];
  for (const { what, args, step, to, cc, bcc, message } of [
    {
      what: 'reply',
      args: {},
      step: 'createReply',
      to: ['sender@sample.test'],
      cc: [],
      bcc: [],
      message:
        'From: owner@own.test (work). Reply from "work" to 1 message. To (1): sender@sample.test (outside). ' +
        'Message: from "Name of sender@sample.test <sender@sample.test>", 2026-11-01T09:01:00Z, "sample subject 1". ' +
        'Earlier messages: go along, below the text. Files (1): "picture.png" (500 bytes, shown in the text). Signature: none. Text: our new words',
    },
    {
      what: 'reply',
      args: { all: true, cc: ['near@own.test'], bcc: ['hidden@sample.test'] },
      step: 'createReplyAll',
      to: ['sender@sample.test', 'other@sample.test'],
      cc: ['copied@sample.test', 'near@own.test'],
      bcc: ['hidden@sample.test'],
      message:
        'From: owner@own.test (work). Reply to all from "work" to 1 message. To (2): sender@sample.test (outside), other@sample.test (outside). ' +
        'Cc (2): copied@sample.test (outside), near@own.test. Bcc (1): hidden@sample.test (outside). ' +
        'Message: from "Name of sender@sample.test <sender@sample.test>", 2026-11-01T09:01:00Z, "sample subject 1". ' +
        'Earlier messages: go along, below the text. Files (1): "picture.png" (500 bytes, shown in the text). Signature: none. Text: our new words',
    },
    {
      what: 'forward',
      args: { cc: ['near@own.test'] },
      step: 'createForward',
      to: ['new@sample.test'],
      cc: ['near@own.test'],
      bcc: [],
      message:
        'From: owner@own.test (work). Forward 1 message from "work". To (1): new@sample.test (outside). Cc (1): near@own.test. ' +
        'Message: from "Name of sender@sample.test <sender@sample.test>", 2026-11-01T09:01:00Z, "sample subject 1". ' +
        'Earlier messages: go along, below the text. Files (2): "offer.pdf" (12 KB), "picture.png" (500 bytes, shown in the text). ' +
        'Signature: none. Text: our new words',
    },
  ] as const) {
    const mail = await connectedAnswering(original({ attachments: files }));
    const { h, box, steps } = mail;
    const { message: shown, sent } = await approve(mail, what, args);
    expect(shown).toBe(message);
    expect(sent.isError).toBe(false);
    expect(sent.text).toMatch(/^From: owner@own\.test \(work\)\nMicrosoft accepted the message/);
    expect(box.sent).toBe(true);
    expect(peopleIn(box.draft)).toEqual({ to, cc, bcc });
    expect(steps()).toEqual([
      // Once before the box and once after the yes: only looking.
      `GET ${ORIGINAL_ID}`,
      `GET ${ORIGINAL_ID}`,
      `POST ${ORIGINAL_ID}/${step}`,
      `PATCH ${REPLY_ID}`,
      `GET ${REPLY_ID}`,
      `POST ${REPLY_ID}/send`,
    ]);
    const { contentType, content } = box.draft?.body ?? { contentType: '', content: '' };
    expect(contentType).toBe('HTML');
    // Above Microsoft's own part, inside the body and not where a style only names it.
    expect(content).toMatch(/<\/head><body dir="ltr"><div[^>]*>.*our new words.*<hr>.*earlier words from the sender/s);
    expect(auditRows(h).find(({ outcome }) => outcome === 'done')).toMatchObject({
      approval: 'box',
      itemIds: [ORIGINAL_ID, REPLY_ID],
    });
  }
});

test('T-H9: a draft that reads back differently is not sent, stays in Drafts, and Claude is told', async () => {
  const errors = quiet();
  const files = [file('offer.pdf')];
  const changes: [string, 'reply' | 'forward', NonNullable<Parameters<typeof connectedAnswering>[1]>['tamper']][] = [
    ['people', 'reply', (draft) => (draft.toRecipients = people('sender@sample.test', 'extra@sample.test'))],
    ['people', 'reply', (draft) => (draft.toRecipients = [])],
    ['people', 'reply', (draft) => (draft.bccRecipients = people('extra@sample.test'))],
    ['people', 'forward', (draft) => (draft.ccRecipients = undefined)],
    ['files', 'reply', (draft) => draft.attachments.push(file('extra.pdf'))],
    ['files', 'forward', (draft) => draft.attachments.pop()],
    ['files', 'forward', (draft) => draft.attachments.push(file('offer.pdf'))],
    ['files', 'forward', (draft) => delete (draft as Record<string, unknown>).attachments],
    ['earlier message', 'reply', (draft) => (draft.body.content = 'our new words')],
    ['earlier message', 'forward', (draft) => (draft.body.content = `our new words ${EARLIER}`)],
  ];
  for (const [part, what, tamper] of changes) {
    const mail = await connectedAnswering(original({ attachments: files }), { tamper });
    const { sent } = await approve(mail, what);
    expect(sent.isError, part).toBe(true);
    expect(sent.text, part).toMatch(/^From: owner@own\.test \(work\)\nNothing was sent\. .*Drafts of "work"/s);
    expect(sent.text).toContain(part);
    expect(mail.box.sent).toBe(false);
    expect(auditRows(mail.h).find(({ outcome }) => outcome === 'failed')).toMatchObject({ itemIds: [ORIGINAL_ID, REPLY_ID] });
  }
  expect(JSON.stringify(errors.mock.calls)).not.toMatch(/sample|own\.test|offer/);
});

test('T-H9: words of ours that repeat the earlier message do not stand in for it', async () => {
  quiet();
  const text = `you wrote: ${EARLIER} and a second line`;
  const mail = await connectedAnswering(original(), { tamper: (draft) => (draft.body.content = `${text} From: Sample Sender`) });
  expect((await approve(mail, 'reply', { text })).sent.isError).toBe(true);
  expect(mail.box.sent).toBe(false);
  // With the earlier message there as well, it goes.
  const good = await connectedAnswering();
  expect((await approve(good, 'reply', { text })).sent.isError).toBe(false);
});

test('T-H9: a step that fails says that it may or may not have gone, and nothing is tried again', async () => {
  const errors = quiet();
  const signed = { ...SIGNATURE, logo: png() };
  const steps = [`POST ${ORIGINAL_ID}/createReply`, `PATCH ${REPLY_ID}`, `POST ${REPLY_ID}/attachments`, `GET ${REPLY_ID}`, `POST ${REPLY_ID}/send`];
  for (const [index, failing] of steps.entries()) {
    const mail = await connectedAnswering(original(), { fails: failing });
    await saveSignature(mail.browser, signed);
    const { sent } = await approve(mail, 'reply');
    expect(sent, failing).toMatchObject({ isError: true, text: expect.stringContaining('may or may not have gone') });
    expect(mail.steps().slice(2)).toEqual(steps.slice(0, index + 1));
    expect(auditRows(mail.h).find(({ outcome }) => outcome === 'failed')).toMatchObject({
      itemIds: index === 0 ? [ORIGINAL_ID] : [ORIGINAL_ID, REPLY_ID],
    });
  }
  expect(errors).toHaveBeenCalledWith('Tool call failed: Microsoft Graph answered 503');
});

test('T-H9: the yes covers the message as it was shown: another file, text or signature since then is refused', async () => {
  const message = original({ attachments: [file('offer.pdf')] });
  const changes: ((mail: Answering) => unknown)[] = [
    () => (message.attachments = [file('offer.pdf', 9999)]),
    () => (message.body = { contentType: 'text', content: 'other earlier words' }),
    () => (message.toRecipients = people(OWNER, 'late@sample.test')),
    ({ browser }) => saveSignature(browser, SIGNATURE),
  ];
  for (const change of changes) {
    const mail = await connectedAnswering(message);
    const args = { all: true };
    const { state } = await mail.reply(args);
    await change(mail);
    const answer = await mail.reply(args, { action: 'accept', state });
    expect(answer).toMatchObject({ isError: true, text: expect.stringContaining('no longer exactly what the person was shown') });
    expect(mail.box.draft).toBeUndefined();
  }
});

test('T-H9: with no box possible the reply is saved as a draft that holds the same, and is not sent', async () => {
  const mail = await connectedAnswering();
  const saved = await mail.reply({ all: true }, { capabilities: {} });
  expect(saved).toMatchObject({ isError: false, text: expect.stringMatching(/Nothing was sent.*Drafts of "work"/s) });
  expect(peopleIn(mail.box.draft)).toEqual({ to: ['sender@sample.test', 'other@sample.test'], cc: ['copied@sample.test'], bcc: [] });
  expect(mail.box.draft?.body.content).toContain('our new words');
  expect(mail.box.sent).toBe(false);
  expect(mail.h.calls.some(({ body }) => new URLSearchParams(body).get('scope')?.includes('Mail.Send'))).toBe(false);
  expect(auditRows(mail.h).at(-1)).toMatchObject({ outcome: 'saved-as-draft', itemIds: [ORIGINAL_ID, REPLY_ID] });
});

test('T-H9: a decline, a read-only account and a message that is not there leave nothing at Microsoft', async () => {
  const mail = await connectedAnswering();
  const { reply, forward, setReadOnly, h } = mail;
  for (const ask of [reply, forward]) {
    expect((await ask({}, { action: 'decline', state: (await ask()).state })).text).toContain('declined');
    const missing = await ask({ message_id: 'AAsomething-else=' });
    expect(missing).toMatchObject({ isError: true, request: undefined });
  }
  await setReadOnly('work', 'on');
  h.calls.length = 0;
  for (const ask of [reply, forward]) {
    for (const capabilities of [undefined, {}]) {
      expect((await ask({}, capabilities ? { capabilities } : undefined)).text).toContain('is read-only');
    }
  }
  expect(h.calls).toEqual([]);
  expect(changesAt(h)).toEqual([]);
});

test('T-H9: with the box off the preview shows the same things, and the code sends', async () => {
  const mail = await connectedAnswering(original({ attachments: [file('offer.pdf')] }), { approvalBoxEnabled: false });
  const args = { to: ['new@sample.test'], cc: ['near@own.test'] };
  const preview = await mail.older('cec_forward_mail', args);
  expect(ownPart(preview.text)).toMatch(
    /^From: owner@own\.test \(work\)\nPreview: forward 1 message from "work" to 2 recipients\.\nConfirm code \S+, valid 10 minutes, once\.\nNothing was done yet\.$/,
  );
  expect(wrapped(preview.text)).toBe(
    [
      'To (1): new@sample.test (outside)',
      'Cc (1): near@own.test',
      'Message: from "Name of sender@sample.test <sender@sample.test>", 2026-11-01T09:01:00Z, "sample subject 1"',
      'Earlier messages: go along, below the text',
      'Files (1): "offer.pdf" (2 KB)',
      'Signature: none',
      'Text:',
      'our new words',
    ].join('\n'),
  );
  expect(mail.box.draft).toBeUndefined();
  const sent = await mail.older('cec_forward_mail', { ...args, confirm_code: codeIn(preview.text) });
  expect(sent.isError).toBe(false);
  expect(mail.box.sent).toBe(true);
});

test('T-H9: a long reply is shown whole on the full page, the earlier message as text alone, and Send there sends it', async () => {
  const mail = await connectedAnswering(original({ body: { contentType: 'text', content: `${EARLIER} <script>x</script>` } }));
  await saveSignature(mail.browser, { ...SIGNATURE, logo: png() });
  const asked = await mail.reply({ text: LONG_BODY });
  expect(asked.request?.mode).toBe('url');
  const page = await mail.browser.get(pathOfPage(asked));
  expect(page.headers.get('content-security-policy')).toContain("img-src 'self' data:;");
  const shown = await page.text();
  expect(shown).toContain('last sample line');
  expect(shown).toContain('<strong>Sample Firm</strong>');
  expect(shown).toContain('src="data:image/png;base64,');
  expect(shown).toContain(`${EARLIER} &lt;script&gt;x&lt;/script&gt;`);
  await mail.browser.post(pathOfPage(asked), { answer: 'send' });
  expect(mail.box.sent).toBe(true);
});

test('T-H9: a signature goes between our words and the earlier message, its logo inside the email', async () => {
  const mail = await connectedAnswering();
  await saveSignature(mail.browser, { ...SIGNATURE, logo: png() });
  const { message, sent } = await approve(mail, 'reply');
  expect(message).toContain('Signature: added.');
  expect(sent.isError).toBe(false);
  const { content } = mail.box.draft?.body ?? { content: '' };
  const order = ['our new words', 'Sample Firm', 'cid:', '<hr>', EARLIER].map((part) => content.indexOf(part));
  expect(order).toEqual([...order].sort((a, b) => a - b));
  expect(order).not.toContain(-1);
  const cid = /src="cid:([^"]+)"/.exec(content)?.[1];
  expect(mail.box.draft?.attachments).toMatchObject([{ isInline: true, contentId: cid, contentType: 'image/png' }]);
});

test('T-H20: who a reply goes to', async () => {
  const own = people(OWNER.toUpperCase());
  for (const { why, fields, all = false, extra = {}, to, cc = [], bcc = [] } of [
    { why: 'reply-to before the sender', fields: { replyTo: people('desk@sample.test', 'desk2@sample.test') }, to: ['desk@sample.test', 'desk2@sample.test'] },
    { why: 'own sent mail goes to its To again', fields: { from: own[0], toRecipients: people('one@sample.test', 'two@sample.test') }, to: ['one@sample.test', 'two@sample.test'] },
    {
      why: 'own sent mail, to all',
      fields: { from: own[0], toRecipients: people('one@sample.test') },
      all: true,
      to: ['one@sample.test'],
      cc: ['copied@sample.test'],
    },
    {
      why: 'nobody twice, whatever the letters, and the first place counts',
      fields: {
        toRecipients: people('Sender@Sample.test', OWNER, 'other@sample.test', 'OTHER@sample.test'),
        ccRecipients: people('other@sample.test', 'copied@sample.test', OWNER),
      },
      all: true,
      extra: { cc: ['Copied@sample.test', 'new@sample.test'], bcc: ['OTHER@sample.test', 'hidden@sample.test'] },
      to: ['sender@sample.test', 'other@sample.test'],
      cc: ['copied@sample.test', 'new@sample.test'],
      bcc: ['hidden@sample.test'],
    },
    { why: 'only the sender without all', fields: {}, to: ['sender@sample.test'] },
  ]) {
    const mail = await connectedAnswering(original(fields));
    const { sent } = await approve(mail, 'reply', { all, ...extra });
    expect(sent.isError, why).toBe(false);
    expect(peopleIn(mail.box.draft), why).toEqual({ to, cc, bcc });
  }
});

test('T-H20: no one left, an address that is none, a draft and more than 50 people in all are refused', async () => {
  const fifty = { toRecipients: people(...addresses(49)), ccRecipients: [] };
  const most = await connectedAnswering(original(fifty));
  expect((await most.reply({ all: true })).request?.message).toContain('To (50): ');
  for (const [fields, args, words] of [
    [{ from: people(OWNER)[0], toRecipients: people(OWNER) }, { all: false }, 'no one'],
    [{ from: undefined }, { all: false }, 'no one'],
    [{ replyTo: people('not an address') }, { all: false }, 'not a plain email address'],
    [{ isDraft: true }, { all: false }, 'draft'],
    [fifty, { all: true, bcc: ['one.more@sample.test'] }, 'At most 50'],
  ] as const) {
    const mail = await connectedAnswering(original(fields));
    const refused = await mail.reply(args);
    expect(refused, words).toMatchObject({ isError: true, request: undefined });
    expect(refused.text).toContain(words);
    expect(refused.text).toMatch(/Nothing was done\.$/);
    expect(refused.text).not.toContain('sample.test');
    expect(mail.steps()).toEqual([`GET ${ORIGINAL_ID}`]);
    expect(auditRows(mail.h).at(-1)).toMatchObject({ outcome: 'refused-input' });
  }
});

test('T-H20: what either tool does not take is refused before Microsoft is asked anything', async () => {
  const { h, reply, forward } = await connectedAnswering();
  const both = [
    { message_id: '../messages' },
    { message_id: undefined },
    { text: undefined },
    { text: 'x'.repeat(20_001) },
    { cc: ['not one'] },
    { bcc: 'zzmarker@sample.test' },
    { cc: ['zzmarker@sample.test'], bcc: ['ZZMARKER@sample.test'] },
    { cc: addresses(51) },
    { html: 'zzmarker' },
  ];
  for (const [ask, refusals] of [
    [reply, [...both, { all: undefined }, { all: 'yes' }, { to: ['zzmarker@sample.test'] }]],
    [forward, [...both, { to: undefined }, { to: [] }, { all: true }, { to: addresses(50), cc: ['one.more@sample.test'] }]],
  ] as const) {
    for (const args of refusals) {
      const refused = await ask(args);
      expect(refused, JSON.stringify(args).slice(0, 80)).toMatchObject({ isError: true, request: undefined });
      expect(refused.text).toMatch(/Nothing was done\.$/);
      expect(refused.text).not.toContain('zzmarker');
    }
  }
  expect(h.calls).toEqual([]);
});

test('H3-4: both tools need sending and reading switched on', async () => {
  for (const [sendEnabled, mailReadEnabled] of [
    [true, false],
    [false, true],
  ]) {
    const { h, token } = await connectedMail({ sendEnabled, mailReadEnabled });
    const { result } = (await (await mcp(h, 'tools/list', {}, token)).json()) as { result: { tools: { name: string }[] } };
    expect(result.tools.map(({ name }) => name).filter((name) => /reply|forward/.test(name))).toEqual([]);
  }
});
