import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { callCard, connectedCardFiles, textOf } from '../sample-card.js';
import { signaturesOf } from '../sample-formatted.js';
import { connectedMail, EMAIL } from '../sample-mail.js';
import { pathIn, wordsOf } from '../sample-page.js';
import { connectedAnswering, ORIGINAL_ID } from '../sample-reply.js';
import { codeIn } from '../sample-tools.js';

const DAYS = { first: '2026-12-20', last: '2026-12-24', zone: 'America/New_York' };
const ON_ITS_DAYS = '2026-12-22T12:00:00Z';
const AFTER_THEM = '2026-12-28T12:00:00Z';
const at = (time: string) => vi.useFakeTimers({ toFake: ['Date'], now: new Date(time) });

beforeEach(() => {
  at(ON_ITS_DAYS);
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const ANSWERING = { alias: 'work', message_id: ORIGINAL_ID, text: 'our new words' };
const TO = ['new@sample.test'];
const ANSWERS = [
  ['cec_reply_mail', { ...ANSWERING, all: false }],
  ['cec_reply_mail', { ...ANSWERING, all: true }],
  ['cec_forward_mail', { ...ANSWERING, to: TO }],
] as const;
const DRAFTS = [
  { ...ANSWERING, kind: 'reply' },
  { ...ANSWERING, kind: 'reply_all' },
  { ...ANSWERING, kind: 'forward', to: TO },
] as const;

/** The default "Office", and "Event" on its days. */
async function withTwo<T extends { h: Parameters<typeof signaturesOf>[0]; box: { draft?: { body: { content: string } } } }>(mail: T) {
  const signatures = signaturesOf(mail.h);
  await signatures.save('zzoffice words', 'Office');
  await signatures.save('zzevent words', 'Event', undefined, DAYS);
  return { ...mail, used: () => /zz\w+/.exec(mail.box.draft?.body.content ?? '')?.[0] };
}
const connected = async () => withTwo(await connectedCardFiles());
/** A copy with the card switched off, which has the box alone. */
const withoutCard = async () => withTwo(await connectedAnswering());

test('T-U4: on the card a reply, a reply to all and a forward start without a signature, on the days of a promotional one too', async () => {
  for (const [tool, args] of ANSWERS) {
    for (const time of [ON_ITS_DAYS, AFTER_THEM]) {
      for (const button of ['Send', 'Save as draft']) {
        at(time);
        const mail = await connected();
        const card = await mail.open(await callCard(mail.h, mail.token, tool, args));
        expect(card.text(), tool).toContain('None (in use)');
        expect(card.text(), tool).not.toContain('zz');
        expect(card.live().slice(0, 2), tool).toEqual(['Office', 'Event']);
        await card.press(button);
        expect(mail.box.sent, tool).toBe(button === 'Send');
        expect(mail.box.draft?.body.content, tool).toContain('our new words');
        expect(mail.used(), tool).toBeUndefined();
      }
    }
  }
});

test('T-U4: on the card of an answer the person can switch to any signature, and Claude can name one', async () => {
  for (const [tool, args] of ANSWERS) {
    for (const [name, words] of [
      ['Event', 'zzevent'],
      ['Office', 'zzoffice'],
    ] as const) {
      const switched = await connected();
      const card = await switched.open(await callCard(switched.h, switched.token, tool, args));
      await card.press(name);
      expect(card.text(), tool).toContain(`${name} (in use)`);
      await card.press('Send');
      expect(switched.box.sent, tool).toBe(true);
      expect(switched.used(), tool).toBe(words);

      const named = await connected();
      await (await named.open(await callCard(named.h, named.token, tool, { ...args, signature: name }))).press('Send');
      expect(named.used(), tool).toBe(words);
    }
  }
});

test('T-U4: a draft of an answer has none either, unless Claude names one, and the answer says which', async () => {
  for (const args of DRAFTS) {
    for (const [signature, words, said] of [
      [undefined, undefined, 'It has no signature.'],
      ['Event', 'zzevent', 'It has the signature "Event".'],
    ] as const) {
      const mail = await connected();
      const answer = textOf(await callCard(mail.h, mail.token, 'cec_draft_mail', { ...args, ...(signature && { signature }) }));
      expect(answer, args.kind).toContain(said);
      expect(mail.used(), args.kind).toBe(words);
    }
  }
});

test('T-U4: a new email is as before, sent or as a draft: the promotional one on its days, else the default', async () => {
  for (const [time, words] of [
    [ON_ITS_DAYS, 'zzevent'],
    [AFTER_THEM, 'zzoffice'],
  ] as const) {
    at(time);
    const sent = await connected();
    await (await sent.open(await sent.prepare())).press('Send');
    expect(sent.used()).toBe(words);
    const draft = await connected();
    await callCard(draft.h, draft.token, 'cec_draft_mail', { ...EMAIL, kind: 'new' });
    expect(draft.used()).toBe(words);
  }
});

test('T-U4: without a card the rule for an answer is as before: on the page, in the box, as the draft without a box, and with the code', async () => {
  for (const [time, words] of [
    [ON_ITS_DAYS, 'zzevent'],
    [AFTER_THEM, 'zzoffice'],
  ] as const) {
    at(time);
    for (const what of ['reply', 'forward'] as const) {
      // The card is switched on for the copy, but this client cannot show it, so it gets the page.
      const paged = await connected();
      const path = pathIn(await paged[what]());
      expect(wordsOf(await (await paged.browser.get(path)).text())).toContain(words);
      await paged.browser.post(path, { answer: 'send' });
      expect(paged.box.sent).toBe(true);
      expect(paged.used()).toBe(words);

      const boxed = await withoutCard();
      const asked = await boxed[what]();
      expect(asked.request?.message).toContain('Signature: added.');
      await boxed[what]({}, { action: 'accept', state: asked.state });
      expect(boxed.box.sent).toBe(true);
      expect(boxed.used()).toBe(words);

      const saved = await withoutCard();
      await saved[what]({}, { capabilities: {} });
      expect(saved.box.sent).toBe(false);
      expect(saved.used()).toBe(words);
    }
    const coded = await withTwo(await connectedAnswering(undefined, { approvalBoxEnabled: false }));
    const args = { all: true };
    const { text } = await coded.older('cec_reply_mail', args);
    expect(text).toContain('Signature: added');
    await coded.older('cec_reply_mail', { ...args, confirm_code: codeIn(text) });
    expect(coded.box.sent).toBe(true);
    expect(coded.used()).toBe(words);
  }
});

test('T-U4: an account without signatures answers and sends as before', async () => {
  const mail = await connectedCardFiles();
  const card = await mail.open(await mail.prepareReply());
  expect(card.text()).toContain('This account has no signature');
  await card.press('Send');
  expect(mail.box.sent).toBe(true);
  expect((await (await connectedMail()).confirm()).isError).toBe(false);
});
