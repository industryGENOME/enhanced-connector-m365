import { createHash } from 'node:crypto';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { connectedClient } from '../helpers.js';
import { changesAt, newer } from '../sample-box.js';
import { AuditLog } from '../../src/guardrails/audit.js';
import { callAsIs, callCard, CARD, cardOf, cardPage, connectedCard, connectedCardFiles, keyOf, LARGE, textOf, type Answer } from '../sample-card.js';
import {
  anotherPerson,
  currentMark,
  draw,
  DRAFT_ONLY,
  expectEarlier,
  KINDS,
  NOT_SENT,
  refusedRows,
  RELEASED,
  releasedCard,
  TITLE,
  TOLD_FIRST,
  WITH_TEAMS,
} from '../sample-earlier.js';
import { signaturesOf } from '../sample-formatted.js';
import { quiet } from '../sample-hostile.js';
import { EMAIL } from '../sample-mail.js';
import { MINUTE, pathIn, wordsOf } from '../sample-page.js';
import { changesIn } from '../sample-press.js';
import { auditRows } from '../sample-tools.js';
import { COPY, INSIDE, LIBRARY, LINKED, withLinked } from '../sample-ways.js';

let logs: ReturnType<typeof quiet>;
beforeEach(() => {
  logs = quiet();
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const DRAWN = 'Approval card drawn: current version';
const REFUSED = 'Approval card refused: earlier version';
const logged = () => logs.flatMap((log) => log.mock.calls.map((call) => call.join(' '))).filter((line) => line.startsWith('Approval card'));
const isCard = (answer: Answer) => /^[\w-]{43}$/.test(keyOf(answer));
const linkIn = (answer: Answer) => pathIn({ text: textOf(answer) });
const SENT = ['/me/messages', '/me/messages/sample-message-id-1/send'];

describe.each(RELEASED)('T-V1: the card of %s', (commit) => {
  test.each(KINDS)('$what: no button and no word of it, only that it is an earlier version', async ({ ready, detail }) => {
    const made = await ready();
    const prepared = await made.prepare();
    expect(isCard(prepared), textOf(prepared)).toBe(true);
    const before = changesIn(made.h);
    const card = await draw(releasedCard(commit), made, prepared);
    expect(card.main.all('button').map(({ textContent }) => textContent)).toEqual([]);
    expect(card.text()).toBe(`${TITLE}${detail}`);
    expect(card.called).toEqual(['cec_card_show']);

    // The same once it is opened again, and for a press with the right mark.
    const again = await draw(releasedCard(commit), made, prepared);
    expect(again.main.all('button')).toEqual([]);
    expect(again.text()).toBe(`${TITLE}${detail}`);
    const late = await cardOf(made.h, made.token).press(keyOf(prepared), 'send');
    expect(late).toMatchObject({ isError: true, structuredContent: { card: { title: TITLE, detail, buttons: [] } } });
    expect(changesIn(made.h)).toEqual(before);
  });
});

const PRESSES: Record<string, unknown>[] = [
  ...['send', 'draft', 'discard', 'other', undefined].map((button) => ({ button })),
  { button: 'signature', signature: 'none' },
  { button: 'signature' },
  { button: 'file', file: 1, as: 'copy' },
];

test('T-V2: a direct call without the current mark ends the card and does nothing at Microsoft, whatever it asks for', async () => {
  const mail = await withLinked(LIBRARY);
  const { h, token } = mail;
  const mark = await currentMark(mail);
  expect(mark).toMatch(/^[0-9a-f]{16}$/);
  for (const version of [undefined, '0123456789abcdef', '', 7, null, [mark], `${mark} `, mark.toUpperCase()]) {
    for (const press of [undefined, ...PRESSES]) {
      const where = JSON.stringify([version, press ?? 'show']);
      // As an app does that was updated: after it the person gets the card again.
      await cardPage(h, token);
      const key = keyOf(await mail.prepare({ to: [INSIDE], attachments: [LINKED] }));
      expect(key, where).toMatch(/^[\w-]{43}$/);
      const [rowsBefore, linesBefore] = [refusedRows(h).length, logged().length];
      h.calls.length = 0;
      const answer = await callAsIs(h, token, press ? 'cec_card_press' : 'cec_card_show', { key, version, ...press });
      expectEarlier(answer, NOT_SENT, where);
      const rows = refusedRows(h);
      expect(rows, where).toHaveLength(rowsBefore + 1);
      expect(logged().slice(linesBefore), where).toEqual([REFUSED]);
      // It has ended, also for the right mark, whatever is pressed.
      for (const button of ['send', 'draft', 'discard']) {
        expect(await mail.press(key, button), where).toMatchObject({ isError: true, structuredContent: { card: { title: TITLE, buttons: [] } } });
      }
      expect((await mail.switchTo(key, 'copy')).isError, where).toBe(true);
      expect(h.calls, where).toEqual([]);
      for (const row of rows) expect(row, where).toMatchObject({ outcome: 'refused-code', approval: 'none', itemIds: [] });
    }
  }
  expect([mail.box.draft, mail.box.sent]).toEqual([undefined, false]);
});

test('T-V2: a value from before the card was drawn anew ends the card as it is now, and the other way round', async () => {
  for (const isFirst of [true, false]) {
    for (const press of [undefined, { button: 'send' }]) {
      const mail = await withLinked(LIBRARY);
      const { h, token } = mail;
      const first = keyOf(await mail.prepare({ to: [INSIDE], attachments: [LINKED] }));
      const second = keyOf(await mail.switchTo(first, 'copy'));
      const third = keyOf(await mail.switchTo(second, 'link'));
      expect(third).toMatch(/^[\w-]{43}$/);
      h.calls.length = 0;
      const answer = await callAsIs(h, token, press ? 'cec_card_press' : 'cec_card_show', { key: isFirst ? first : third, ...press });
      expectEarlier(answer, NOT_SENT, String(isFirst));
      for (const key of [first, second, third]) {
        expect((await mail.press(key, 'send')).structuredContent?.card).toMatchObject({ title: TITLE, buttons: [] });
        expect((await mail.show(key)).structuredContent?.card).toMatchObject({ title: TITLE, buttons: [] });
      }
      expect(h.calls).toEqual([]);
      expect(mail.box.draft).toBeUndefined();
    }
  }
});

test('T-V2: an earlier card that asks while its email is being sent gets nothing of the draft that is offered meanwhile', async () => {
  const mail = await connectedCardFiles();
  const { h, token } = mail;
  mail.drive.atCreateLink = () => Response.json({ error: { code: 'accessDenied' } }, { status: 403 });
  const key = keyOf(await mail.prepare({ attachments: [LARGE], share_large_files: true }));
  const link = Promise.withResolvers<undefined>();
  const row = Promise.withResolvers<undefined>();
  const atLink = vi.fn();
  h.amend = async (_, answer) => {
    if (answer.status === 403) {
      atLink();
      await link.promise;
    }
    return answer;
  };
  const pressing = mail.press(key, 'send');
  await vi.waitFor(() => expect(atLink).toHaveBeenCalled());
  // The row of the earlier card takes as long as the locked copy of the audit log can.
  const { begin } = AuditLog.prototype;
  const held = vi.spyOn(AuditLog.prototype, 'begin').mockImplementationOnce(async function (this: AuditLog, ...args) {
    await row.promise;
    return begin.apply(this, args);
  });
  const showing = callAsIs(h, token, 'cec_card_show', { key });
  await vi.waitFor(() => expect(held).toHaveBeenCalled());
  link.resolve(undefined);
  const offered = keyOf(await pressing);
  expect(offered).toMatch(/^[\w-]{43}$/);
  row.resolve(undefined);
  expectEarlier(await showing, NOT_SENT, 'while it was sent');
  expect(logged()).toEqual([REFUSED]);
  expect(await mail.press(offered, 'draft')).toMatchObject({ isError: true, structuredContent: { card: { title: TITLE, buttons: [] } } });
  expect([mail.box.draft, mail.box.sent]).toEqual([undefined, false]);
});

test('T-V2: the value of another person, one that is none and a card that has ended get the answer of today, whatever the mark', async () => {
  const mail = await connectedCard();
  const { h, token } = mail;
  const other = await anotherPerson(h);
  const mark = await currentMark(mail);
  const key = keyOf(await mail.prepare());
  h.calls.length = 0;
  const ways = [
    ['cec_card_show', {}],
    ['cec_card_press', { button: 'send' }],
    ['cec_card_press', { button: 'signature', signature: 'none' }],
  ] as const;
  for (const [name, press] of ways) {
    for (const version of [undefined, 'x', mark]) {
      for (const [who, value] of [[other, key], [token, undefined], [token, 'guess'], [token, 7]] as const) {
        const answer = await callAsIs(h, who, name, { key: value, version, ...press });
        expect(answer).toMatchObject({ isError: true, content: [{ text: 'This did not come from a card that is waiting for this person. Nothing was done.' }] });
        expect(answer).not.toHaveProperty('structuredContent');
      }
    }
  }
  expect(logged()).toEqual([]);
  // Nothing of the owner ended, and neither of them gets the page now.
  expect(isCard(await callCard(h, other, 'cec_send_mail', { alias: 'work', to: ['far@sample.test'], subject: 'x', body: 'x' }))).toBe(true);
  expect(isCard(await mail.prepare({ subject: 'other' }))).toBe(true);
  expect((await mail.press(key, 'send')).structuredContent?.card).toMatchObject({ title: 'Sent' });
  expect(changesAt(h)).toEqual(SENT);

  const shown = (await mail.show(key)).structuredContent?.card;
  for (const [name, press] of ways) {
    const answer = await callAsIs(h, token, name, { key, ...press });
    expect(answer.structuredContent?.card).toEqual(shown);
  }
  expect(changesAt(h)).toEqual(SENT);
  expect(isCard(await mail.prepare({ subject: 'third' }))).toBe(true);
});

test.each(KINDS.filter(({ what }) => what !== DRAFT_ONLY))(
  'T-V3: $what: after an earlier card the same call gives the page, which can send once, and the card cannot',
  async ({ what, ready }) => {
    const made = await ready();
    const { h, token, browser, prepare } = made;
    const prepared = await prepare();
    await draw(releasedCard('0bdfe3a'), made, prepared);
    const asked = await prepare();
    expect(isCard(asked)).toBe(false);
    if (what === WITH_TEAMS) {
      // As for an app without the card..
      expect([asked.isError, changesIn(h)]).toEqual([true, []]);
      return;
    }
    expect(textOf(asked)).toContain(`\n${TOLD_FIRST}`);
    // The same call again is the same page.
    const again = await prepare();
    expect(linkIn(again)).toBe(linkIn(asked));
    expect(textOf(again)).toContain(`\n${TOLD_FIRST}`);
    expect(await (await browser.get(linkIn(asked))).text()).toMatch(/<button[^>]* value="send">/);
    const before = changesIn(h);
    for (const button of ['send', 'draft']) expect((await cardOf(h, token).press(keyOf(prepared), button)).isError).toBe(true);
    expect(changesIn(h)).toEqual(before);
    await browser.post(linkIn(asked), { answer: 'send' });
    const done = changesIn(h);
    expect(done.length).toBeGreaterThan(before.length);
    expect(auditRows(h).filter(({ approval }) => approval === 'page')).toHaveLength(1);
    await browser.post(linkIn(asked), { answer: 'send' });
    await cardOf(h, token).press(keyOf(prepared), 'send');
    expect(changesIn(h)).toEqual(done);
  },
);

test('T-V3: any action of that person that needs a yes goes to the page for 60 minutes, and nobody else is touched by it', async () => {
  const { h, token, prepare } = await connectedCard({ invitesEnabled: true });
  await anotherPerson(h);
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'] });
  // Claude's pass does not last that long, so the same person gets a new one each time.
  const anew = async () => (await connectedClient(h)).tokens.access_token;
  const send = (as: string, subject: string) => callCard(h, as, 'cec_send_mail', { ...EMAIL, subject });
  const event = { alias: 'work', start: '2037-03-11T15:00', end: '2037-03-11T15:45', time_zone: 'UTC', attendees: ['far@sample.test'], body: 'b' };
  const invite = (as: string, subject: string) => callCard(h, as, 'cec_create_event', { ...event, subject });
  expectEarlier(await callAsIs(h, token, 'cec_card_show', { key: keyOf(await prepare()) }), NOT_SENT, 'first');
  for (const minutes of [0, 30, 29.99]) {
    vi.advanceTimersByTime(minutes * MINUTE);
    const subject = `after ${minutes}`;
    const mine = await anew();
    for (const answer of [await send(mine, subject), await invite(mine, subject)]) {
      expect(isCard(answer), subject).toBe(false);
      expect(textOf(answer), subject).toContain(`\n${TOLD_FIRST}`);
    }
    expect(isCard(await invite(await anotherPerson(h), subject)), subject).toBe(true);
    // What needs no yes is as it was.
    expect(textOf(await callCard(h, mine, 'cec_list_accounts', {}))).not.toContain('earlier version');
  }
  vi.advanceTimersByTime(0.02 * MINUTE);
  const mine = await anew();
  const later = await send(mine, 'later');
  expect(isCard(later)).toBe(true);
  // And from then on anew.
  expectEarlier(await callAsIs(h, mine, 'cec_card_press', { key: keyOf(later), button: 'send' }), NOT_SENT, 'second');
  expect(isCard(await send(mine, 'again'))).toBe(false);
  expect(changesAt(h)).toEqual([]);
});

test('T-V3: reading the current page of the card, or a card with the current mark, ends that, and only for that person', async () => {
  const mail = await connectedCard();
  const { h, token } = mail;
  const other = await anotherPerson(h);
  const sent = keyOf(await mail.prepare({ subject: 'sent before' }));
  await mail.press(sent, 'send');
  let count = 0;
  const ask = () => mail.prepare({ subject: `subject ${(count += 1)}` });
  const waits = keyOf(await ask());
  const theirs = keyOf(await callCard(h, other, 'cec_send_mail', { alias: 'work', to: ['far@sample.test'], subject: 'x', body: 'x' }));
  const read = (uri: string) => newer(h, 'resources/read', { uri }, token, CARD);
  const endings: [string, () => Promise<unknown>][] = [
    ['the page is read', () => cardPage(h, token)],
    ['it is read under the first address', () => read('ui://cec/approval-card.html')],
    ['a card that waits is shown', () => mail.show(waits)],
    ['a card that has ended is shown', () => mail.show(sent)],
  ];
  for (const [what, end] of endings) {
    expectEarlier(await callAsIs(h, token, 'cec_card_show', { key: keyOf(await ask()) }), NOT_SENT, what);
    for (const nothing of [
      () => cardPage(h, other),
      () => cardOf(h, other).show(theirs),
      () => mail.show('guess'),
      () => mail.show(theirs),
      () => read('ui://cec/other.html'),
      () => newer(h, 'resources/list', {}, token, CARD),
      () => callAsIs(h, token, 'cec_card_show', { key: sent }),
    ]) {
      await nothing();
      expect(isCard(await ask()), what).toBe(false);
    }
    await end();
    expect(isCard(await ask()), what).toBe(true);
  }
});

test('T-V3: one call never waits on a card and on the page at once', async () => {
  const mail = await connectedCard();
  const { h, token } = mail;
  const current = keyOf(await mail.prepare());
  await callAsIs(h, token, 'cec_card_show', { key: keyOf(await mail.prepare({ subject: 'other' })) });
  // A card with the current mark waits for the same call: it ends when the page takes its place.
  const asked = await mail.prepare();
  expect(textOf(asked)).toContain(TOLD_FIRST);
  expect(await mail.press(current, 'send')).toMatchObject({ isError: true, structuredContent: { card: { title: 'Replaced', buttons: [] } } });
  // And the page ends when the card is back.
  await cardPage(h, token);
  const back = await mail.prepare();
  expect(isCard(back)).toBe(true);
  expect(wordsOf(await (await mail.browser.post(linkIn(asked), { answer: 'send' })).text())).toContain('Not sent');
  expect(changesAt(h)).toEqual([]);
  await mail.press(keyOf(back), 'send');
  expect(changesAt(h)).toEqual(SENT);
});

const resultOf = async <T>(answer: Promise<Response>) => (await (await answer).json()) as { result?: T; error?: unknown };
interface Page {
  contents: { uri: string; text: string }[];
}
interface Listed {
  tools: { name: string; _meta?: { ui: { resourceUri?: string } }; inputSchema: { properties: Record<string, unknown>; required: string[] } }[];
}

test('T-V4: with a change to its page the mark and the address change, and the card of today can approve nothing', async () => {
  const today = await connectedCard();
  const page = await cardPage(today.h, today.token);
  const mark = await currentMark(today);

  vi.resetModules();
  vi.doMock('../../src/card-view.js', async (original) => {
    const real = (await original()) as typeof import('../../src/card-view.js');
    return { ...real, ...real.markedCard(real.CARD_PAGE.replace("'(empty)'", "'(nothing)'")) };
  });
  const later = await (await import('../sample-card.js')).connectedCard();
  vi.doUnmock('../../src/card-view.js');
  vi.resetModules();
  const ask = <T>(method: string, params: Record<string, unknown> = {}) => resultOf<T>(newer(later.h, method, params, later.token, CARD));

  const newMark = await currentMark(later);
  expect(newMark).toMatch(/^[0-9a-f]{16}$/);
  expect(newMark).not.toBe(mark);
  const address = `ui://cec/approval-card-${newMark}.html`;
  expect((await ask<{ resources: { uri: string }[] }>('resources/list')).result?.resources.map(({ uri }) => uri)).toEqual([address]);
  expect((await ask<Listed>('tools/list')).result?.tools.find(({ name }) => name === 'cec_send_mail')?._meta?.ui.resourceUri).toBe(address);
  const read = await ask<Page>('resources/read', { uri: `ui://cec/approval-card-${mark}.html` });
  expect(read.result?.contents[0]?.text).toContain('(nothing)');

  const card = await draw(page, later, await later.prepare());
  expect(card.main.all('button')).toEqual([]);
  expect(card.text()).toBe(`${TITLE}${NOT_SENT}`);
  // The one of then works.
  const current = await draw(await cardPage(later.h, later.token), later, await later.prepare());
  expect(current.live()).toEqual(['Send', 'Save as draft', 'Discard']);
  expect(changesAt(later.h)).toEqual([]);
});

test('T-V4: the mark is that of the whole page before it is put in, and an earlier address gives the current page', async () => {
  const mail = await connectedCard();
  const { h, token } = mail;
  const { CARD_PAGE } = await import('../../src/card-view.js');
  const mark = await currentMark(mail);
  expect(mark).toBe(createHash('sha256').update(CARD_PAGE).digest('hex').slice(0, 16));
  const page = await cardPage(h, token);
  expect(page).toContain(mark);
  const read = (uri: string) => resultOf<Page>(newer(h, 'resources/read', { uri }, token, CARD));
  for (const uri of ['ui://cec/approval-card.html', `ui://cec/approval-card-${mark}.html`, 'ui://cec/approval-card-0123456789abcdef.html']) {
    expect((await read(uri)).result?.contents, uri).toMatchObject([{ uri, text: page }]);
  }
  for (const uri of [
    'ui://cec/approval-card-.html',
    'ui://cec/approval-card-0123456789abcde.html',
    'ui://cec/approval-card-0123456789abcdef0.html',
    'ui://cec/approval-card-0123456789ABCDEF.html',
    'ui://cec/approval-card-0123456789abcdeg.html',
    'ui://cec/approval-card.html%0A',
    'ui://cec/approval-card.html?x',
    'ui://cec/approval-cardxhtml',
    'xui://cec/approval-card.html',
    'ui://cec/other.html',
  ]) {
    const { result, error } = await read(uri);
    expect([result, error], JSON.stringify(uri)).toEqual([undefined, expect.objectContaining({ message: expect.stringContaining('Unknown resource') })]);
  }
});

test.each(KINDS)('T-V5: $what: the current card shows it, with its buttons, and does it once', async ({ what, ready }) => {
  const made = await ready();
  const { h, token } = made;
  const prepared = await made.prepare();
  const card = await draw(await cardPage(h, token), made, prepared);
  expect(card.text()).not.toContain(TITLE);
  const first = card.deciding()[0] ?? card.live().find((label) => !['Open', 'Show'].includes(label)) ?? 'no button';
  expect(first === 'Save as draft').toBe(what === DRAFT_ONLY);
  const before = changesIn(h).length;
  await card.press(first);
  const done = changesIn(h).length;
  expect(done).toBeGreaterThan(before);
  expect(card.told).toHaveLength(1);
  await card.press(first);
  expect((await cardOf(h, token).press(keyOf(prepared), 'send')).isError).toBe(true);
  expect(changesIn(h)).toHaveLength(done);
  expect(logged()).toEqual([DRAWN]);
});

test('T-V5: a choice of signature and of file way keeps working through several redraws, also once the card is opened again', async () => {
  const mail = await withLinked(LIBRARY);
  const signatures = signaturesOf(mail.h);
  await signatures.save('zzoffice words', 'Office');
  await signatures.save('zzevent words', 'Event');
  const prepared = await mail.prepare({ to: [INSIDE], attachments: [LINKED] });
  const page = await cardPage(mail.h, mail.token);
  const card = await draw(page, mail, prepared);
  for (const label of ['Event', COPY, 'None', 'Event']) {
    expect(card.live()).toContain(label);
    await card.press(label);
    expect(card.text()).toContain(`${label} (in use)`);
  }
  // From the chat, which has only the first value.
  const again = await draw(page, mail, prepared);
  expect(again.text()).toContain('Event (in use)');
  expect(again.text()).toContain(`${COPY} (in use)`);
  await again.press('Send');
  expect(mail.box.sent).toBe(true);
  expect(mail.attached()).toEqual(['linked.xlsx']);
  expect(mail.box.draft?.body.content).toContain('zzevent');
});

test('T-V5: both tools of the card list the mark as an optional text, and no other tool does', async () => {
  const { h, token } = await connectedCard();
  const { result } = await resultOf<Listed>(newer(h, 'tools/list', {}, token, CARD));
  const having = result?.tools.filter(({ inputSchema }) => 'version' in inputSchema.properties) ?? [];
  expect(having.map(({ name }) => name).toSorted()).toEqual(['cec_card_press', 'cec_card_show']);
  for (const { inputSchema } of having) {
    expect(inputSchema.properties.version).toEqual({ type: 'string', description: 'The version of the card. The card fills it in.' });
    expect(inputSchema.required).not.toContain('version');
  }
});

test('T-V2, T-V5: the log has one line for each card that waits, with nothing else in it', async () => {
  const mail = await connectedCard();
  const { h, token } = mail;
  const mark = await currentMark(mail);
  const key = keyOf(await mail.prepare());
  await mail.show(key);
  await mail.show(key);
  expect(logged()).toEqual([DRAWN, DRAWN]);
  await mail.press(key, 'send');
  await mail.show(key);
  await mail.show('guess');
  expect(logged()).toEqual([DRAWN, DRAWN]);
  const next = keyOf(await mail.prepare({ subject: 'other' }));
  await callAsIs(h, token, 'cec_card_press', { key: next, button: 'send' });
  await callAsIs(h, token, 'cec_card_show', { key: next });
  expect(logged()).toEqual([DRAWN, DRAWN, REFUSED]);
  const kept = JSON.stringify([logs.map((log) => log.mock.calls), auditRows(h)]);
  for (const secret of [key, next, mark]) expect(kept).not.toContain(secret);
});
