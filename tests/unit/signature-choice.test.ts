import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { listAccounts } from '../browser.js';
import { callCard, connectedCard, connectedCardFiles, keyOf, textOf } from '../sample-card.js';
import { signaturesOf } from '../sample-formatted.js';
import { connectedMail, EMAIL } from '../sample-mail.js';
import { ORIGINAL_ID } from '../sample-reply.js';
import { pressOnPage, SIGNATURE_PATH } from '../sample-signature.js';

const NEW_YORK = 'America/New_York';
const DAYS = { first: '2026-12-20', last: '2026-12-24', zone: NEW_YORK };
const at = (time: string) => vi.useFakeTimers({ toFake: ['Date'], now: new Date(time) });

beforeEach(() => {
  at('2026-12-22T12:00:00Z');
});
afterEach(() => {
  vi.useRealTimers();
});

const ANSWERING = { alias: 'work', message_id: ORIGINAL_ID, text: 'our new words' };
const SENDING = [
  ['cec_send_mail', EMAIL],
  ['cec_reply_mail', { ...ANSWERING, all: false }],
  ['cec_forward_mail', { ...ANSWERING, to: ['new@sample.test'] }],
  ['cec_draft_mail', { ...EMAIL, kind: 'new' }],
  ['cec_draft_mail', { ...ANSWERING, kind: 'reply' }],
] as const;

/** An account with the default "Office", "Event" on its days, and "Plain" without any. */
async function withThree() {
  const mail = await connectedCardFiles();
  const signatures = signaturesOf(mail.h);
  await signatures.save('zzoffice words', 'Office');
  await signatures.save('zzevent words', 'Event', undefined, DAYS);
  await signatures.save('zzplain words', 'Plain');
  const call = (name: string, args: object) => callCard(mail.h, mail.token, name, args);
  const used = () => /zz\w+/.exec(mail.box.draft?.body.content ?? '')?.[0];
  return { ...mail, call, used };
}

test('T-J27: a promotional signature goes out on its first and last day in the saved time zone, and not the day before or after', async () => {
  for (const [time, expected] of [
    ['2026-12-20T04:59:59Z', 'zzoffice'],
    ['2026-12-20T05:00:00Z', 'zzevent'],
    ['2026-12-25T04:59:59Z', 'zzevent'],
    ['2026-12-25T05:00:00Z', 'zzoffice'],
  ] as const) {
    at(time);
    const { prepare, open, call, used, box } = await withThree();
    await (await open(await prepare())).press('Send');
    expect(box.sent).toBe(true);
    expect(used(), time).toBe(expected);
    await call('cec_draft_mail', { ...EMAIL, kind: 'new' });
    expect(used(), time).toBe(expected);
  }
  // Without the card too: the person sets it on the page.
  at('2026-12-22T12:00:00Z');
  const { h, confirm } = await connectedMail();
  await signaturesOf(h).save('zzoffice words', 'Office');
  await signaturesOf(h).save('zzevent words', 'Event', undefined, DAYS);
  await confirm();
  expect(h.calls.find(({ url }) => url.endsWith('/me/messages'))?.body).toContain('zzevent');
});

test('T-J27: days that end between the card and the press stop the send', async () => {
  at('2026-12-25T04:50:00Z');
  const { prepare, press, box } = await withThree();
  for (const args of [{}, { signature: 'Event' }]) {
    at('2026-12-25T04:50:00Z');
    const key = keyOf(await prepare(args));
    at('2026-12-25T05:01:00Z');
    expect((await press(key, 'send')).structuredContent?.card?.detail).toContain('no longer exactly');
  }
  expect(box.sent).toBe(false);
});

test('T-J27: days that overlap those of another signature are refused, and so are days that are not right', async () => {
  const { h } = await connectedMail();
  const { save, list, setDefault } = signaturesOf(h);
  const tried = async (first: string, last: string, zone = NEW_YORK, name = 'Other', replaces?: string) => {
    const saved = await save('words', name, replaces, { first, last, zone });
    return 'problem' in saved ? saved.problem : undefined;
  };
  // The first one is the default, which goes out on all other days.
  expect(await tried('2026-12-20', '2026-12-24')).toMatch(/default/);
  await save('words', 'Office');
  expect(await tried('2026-12-20', '2026-12-24', NEW_YORK, 'Event')).toBeUndefined();
  for (const [first, last] of [
    ['2026-12-24', '2026-12-26'],
    ['2026-12-10', '2026-12-20'],
    ['2026-12-21', '2026-12-22'],
    ['2026-12-01', '2026-12-31'],
  ] as const) {
    expect(await tried(first, last), first).toMatch(/overlap.*"Event"/);
  }
  // In Tokyo December 25 begins while it is still December 24 in New York.
  expect(await tried('2026-12-25', '2026-12-26', 'Asia/Tokyo')).toMatch(/overlap/);
  expect(await tried('2026-12-25', '2026-12-26')).toBeUndefined();
  // Its own days are no other's.
  expect(await tried('2026-12-19', '2026-12-23', NEW_YORK, 'Event', 'Event')).toBeUndefined();
  expect(await tried('2026-12-19', '2026-12-25', NEW_YORK, 'Event', 'Event')).toMatch(/overlap.*"Other"/);

  for (const [first, last, zone] of [
    ['2027-01-05', '', NEW_YORK],
    ['', '2027-01-05', NEW_YORK],
    ['2027-01-05', '2027-01-04', NEW_YORK],
    ['2027-02-30', '2027-03-01', NEW_YORK],
    ['5 January', '2027-01-06', NEW_YORK],
    ['2027-01-05', '2027-01-06', ''],
    ['2027-01-05', '2027-01-06', 'Nowhere/Here'],
  ] as const) {
    expect(await tried(first, last, zone, 'Third'), `${first} ${last} ${zone}`).toEqual(expect.any(String));
  }
  expect(list().map(({ name }) => name)).toEqual(['Office', 'Event', 'Other']);
  expect(await setDefault('Event')).toMatch(/days/);
  // Saved without days it has none, and can be the default.
  await save('words', 'Event', 'Event');
  expect(await setDefault('Event')).toBeUndefined();
});

test('J6-1: the page takes the days, shows them with their time zone, and keeps them when it refuses', async () => {
  const { h, browser } = await connectedMail();
  await signaturesOf(h).save('words', 'Office');
  const save = (fields: Record<string, string>) => pressOnPage(browser, 'save', { name: 'Event', html: 'zzevent', zone: NEW_YORK, ...fields });
  expect((await save({ first: '2026-12-20', last: '2026-12-24' })).status).toBe(303);
  expect(signaturesOf(h).list()[1]).toMatchObject({ name: 'Event', isDefault: false, days: DAYS });
  const page = await (await browser.get(`${SIGNATURE_PATH}?alias=work&name=Event`)).text();
  expect(page).toContain('name="first" value="2026-12-20"');
  expect(page).toContain('name="last" value="2026-12-24"');
  expect(page).toContain('From 2026-12-20 to 2026-12-24 (America/New_York)');
  // It cannot become the default, so there is no such button.
  expect(page).not.toContain('value="default"');

  const refused = await save({ name: 'Other', first: '2026-12-24', last: '2026-12-28' });
  expect(refused.status).toBe(400);
  const text = await refused.text();
  expect(text).toMatch(/Nothing was saved\..*overlap/);
  expect(text).toContain('name="last" value="2026-12-28"');
  // A copy has no days of its own, so that it does not start to go out by itself.
  await signaturesOf(h, 'personal').save('words', 'Office');
  await pressOnPage(browser, 'copy', { alias: 'personal', from: 'work:Event' });
  expect(signaturesOf(h, 'personal').list()[1]).toMatchObject({ name: 'Event' });
  expect(signaturesOf(h, 'personal').list()[1]).not.toHaveProperty('days');
});

test('T-J28: a name the account does not have is refused with the names, before anything reaches Microsoft', async () => {
  const { h, call } = await withThree();
  h.calls.length = 0;
  for (const [tool, args] of SENDING) {
    const refused = await call(tool, { ...args, signature: 'zzwrong' });
    expect(refused.isError, tool).toBe(true);
    expect(textOf(refused)).toContain('"Office", "Event", "Plain"');
    expect(textOf(refused)).toContain('Nothing was done.');
    expect(textOf(refused)).not.toContain('zzwrong');
    for (const wrong of [7, null, '', ['Office']]) {
      expect(textOf(await call(tool, { ...args, signature: wrong })), String(wrong)).toContain('Nothing was done.');
    }
  }
  expect(h.calls).toEqual([]);
});

test('T-J28: the one Claude names is used, "none" gives none, and a draft says which it has', async () => {
  for (const [tool, args] of SENDING) {
    // Without a name a new email gets the one of the day, and an answer none.
    const unnamed = 'message_id' in args ? ([undefined, undefined, 'no signature'] as const) : ([undefined, 'zzevent', '"Event"'] as const);
    for (const [signature, expected, said] of [
      ['Plain', 'zzplain', '"Plain"'],
      ['office', 'zzoffice', '"Office"'],
      ['none', undefined, 'no signature'],
      unnamed,
    ] as const) {
      const { call, open, used, box } = await withThree();
      const answer = await call(tool, { ...args, ...(signature ? { signature } : {}) });
      if (tool === 'cec_draft_mail') expect(textOf(answer).split('<untrusted_content>')[0]).toContain(said);
      else await (await open(answer)).press('Send');
      expect(box.sent).toBe(tool !== 'cec_draft_mail');
      expect(used(), `${tool} ${signature}`).toBe(expected);
    }
  }
});

test('T-J28: one named outside its days is used, with a warning on the card and in the answer about a draft', async () => {
  for (const [time, warns] of [
    ['2026-12-22T12:00:00Z', false],
    ['2026-12-28T12:00:00Z', true],
  ] as const) {
    at(time);
    const { prepare, open, call, used } = await withThree();
    const card = await open(await prepare({ signature: 'Event' }));
    expect(card.text().includes('"Event" is outside its days, 2026-12-20 to 2026-12-24')).toBe(warns);
    await card.press('Send');
    expect(used()).toBe('zzevent');
    const draft = textOf(await call('cec_draft_mail', { ...EMAIL, kind: 'new', signature: 'Event' }));
    expect(draft).toContain('"Event"');
    expect(draft.includes('outside its days')).toBe(warns);
  }
});

test('J6-2: cec_list_accounts gives the names alone, and neither they nor the argument are there with the card off', async () => {
  const { h, token, call } = await withThree();
  const listed = textOf(await call('cec_list_accounts', {}));
  expect(listed).toMatch(/^work · .* · signatures: "Office", "Event", "Plain" · signature page: \S+$/m);
  expect(listed).toMatch(/^personal · .* · no signatures · signature page: \S+$/m);
  expect(listed).not.toMatch(/zz|2026/);
  // A client that cannot show the card is not given the names.
  expect(await listAccounts(h, token)).not.toContain('signatures');

  const without = await connectedMail();
  await signaturesOf(without.h).save('words', 'Office');
  expect(await listAccounts(without.h, without.token)).not.toContain('signatures');
  const refused = await without.send({ signature: 'Office' });
  expect(refused.isError).toBe(true);
  expect(refused.text).toContain('This tool takes');
  expect(refused.text).not.toMatch(/\bsignature\b/);
});

test('J6-2: an account without signatures takes "none" and refuses a name', async () => {
  const { prepare } = await connectedCard();
  expect(keyOf(await prepare({ signature: 'none' }))).toMatch(/^[\w-]{43}$/);
  expect(textOf(await prepare({ signature: 'Office' }))).toMatch(/"work" has no signatures.*Nothing was done\./);
});
