import { afterEach, expect, test, vi } from 'vitest';
import { ianaOf } from '../../src/microsoft/time-zone.js';
import { writtenState } from '../browser.js';
import { GRAPH, type OutboundCall } from '../helpers.js';
import { callCard, connectedCardFiles } from '../sample-card.js';
import { EMAIL } from '../sample-mail.js';
import { connectedAnswering, ORIGINAL_ID } from '../sample-reply.js';

afterEach(() => {
  vi.restoreAllMocks();
});

test("the page tells the time in the mailbox's zone, by Microsoft's name or a place, and any other name gives none", () => {
  for (const [name, zone] of [
    ['Eastern Standard Time', 'America/New_York'],
    ['Pacific Standard Time (Mexico)', 'America/Tijuana'],
    ['W. Europe Standard Time', 'Europe/Berlin'],
    ['America/New_York', 'America/New_York'],
    ['UTC', 'UTC'],
  ] as const) {
    expect(ianaOf(name), name).toBe(zone);
  }
  for (const name of ['EST', '+05:00', 'Customized Time Zone', 'Nowhere/Place', 'constructor', '']) expect(ianaOf(name), name).toBeUndefined();
});

const ZONE_URL = `${GRAPH}/me/mailboxSettings/timeZone`;
const TO = ['new@sample.test'];
const ANSWERS = [
  { what: 'reply', args: { all: false }, step: 'createReply' },
  { what: 'reply', args: { all: true }, step: 'createReplyAll' },
  { what: 'forward', args: { to: TO }, step: 'createForward' },
] as const;
const DRAFTS = [
  { kind: 'reply', step: 'createReply' },
  { kind: 'reply_all', step: 'createReplyAll' },
  { kind: 'forward', to: TO, step: 'createForward' },
] as const;

/** Microsoft's answer about the time zone of the mailbox. */
const zoneIs = (answer: () => Response) => ({ other: ({ url }: OutboundCall) => (url === ZONE_URL ? answer() : undefined) });
const given = (value: unknown) => () => Response.json({ '@odata.context': 'sample', value });

/** The wishes that went with the request that makes the draft. */
const wishesOf = (calls: readonly OutboundCall[], step: string) => calls.find(({ url }) => url.endsWith(`/${step}`))?.headers.get('prefer');

async function answered({ what, args }: (typeof ANSWERS)[number], options: Parameters<typeof connectedAnswering>[1] = {}) {
  const mail = await connectedAnswering(undefined, options);
  const { state } = await mail[what](args);
  const sent = await mail[what](args, { action: 'accept', state });
  return { mail, sent };
}

test('T-U5: the time zone of the mailbox is in the request that makes a reply, a reply to all and a forward', async () => {
  for (const zone of ['Eastern Standard Time', 'America/New_York', 'Central Standard Time (Mexico)', 'W. Europe Standard Time', 'UTC-11', 'Etc/GMT+5']) {
    for (const each of ANSWERS) {
      const { mail, sent } = await answered(each, zoneIs(given(zone)));
      expect(sent.isError, zone).toBe(false);
      expect(mail.box.sent).toBe(true);
      expect(wishesOf(mail.h.calls, each.step)).toBe(`IdType="ImmutableId", outlook.timezone="${zone}"`);
      const made = mail.h.calls.find(({ url }) => url.endsWith(`/${each.step}`));
      // Microsoft follows the wish only in a request that is marked as JSON.
      const isReply = each.what === 'reply';
      expect([made?.headers.get('content-type'), made?.body]).toEqual(isReply ? ['application/json', '{}'] : [null, '']);
      // It is read with its own permission, in a pass of its own, and only there.
      const passes = mail.h.calls.flatMap(({ body }) => new URLSearchParams(body).get('scope') ?? []);
      expect(passes.filter((scope) => scope.includes('MailboxSettings'))).toEqual(['https://graph.microsoft.com/MailboxSettings.ReadWrite offline_access']);
      expect(mail.h.calls.filter(({ url }) => url === ZONE_URL).map(({ method }) => method)).toEqual(['GET']);
    }
  }
});

test('T-U5: a draft of each has it too, saved on request or from the card, and a new email asks for none', async () => {
  for (const { step, ...args } of DRAFTS) {
    const mail = await connectedCardFiles();
    await callCard(mail.h, mail.token, 'cec_draft_mail', { alias: 'work', message_id: ORIGINAL_ID, text: 'our new words', ...args });
    expect(wishesOf(mail.h.calls, step)).toContain('outlook.timezone="Eastern Standard Time"');
  }
  const mail = await connectedCardFiles();
  await (await mail.open(await mail.prepareReply())).press('Save as draft');
  expect(mail.box.sent).toBe(false);
  expect(wishesOf(mail.h.calls, 'createReply')).toContain('outlook.timezone="Eastern Standard Time"');

  mail.h.calls.length = 0;
  await (await mail.open(await mail.prepare())).press('Send');
  await callCard(mail.h, mail.token, 'cec_draft_mail', { ...EMAIL, kind: 'new' });
  expect(mail.h.calls.filter(({ url }) => url === ZONE_URL)).toEqual([]);
});

test('T-U5: with a missing, odd or refused one the email goes as before, and the log says so without the value', async () => {
  for (const options of [
    zoneIs(given(undefined)),
    zoneIs(given('')),
    zoneIs(given('  ')),
    zoneIs(given(7)),
    zoneIs(given('zzodd", other="x')),
    zoneIs(given('zzodd\r\nx-other: y')),
    zoneIs(given('tzone://zzodd/Custom')),
    zoneIs(given('zzodd;x=1')),
    zoneIs(given('zzoddé')),
    zoneIs(given('zzodd'.repeat(50))),
    zoneIs(() => new Response('zzodd words', { status: 200 })),
    zoneIs(() => Response.json({ error: { message: 'zzodd words' } }, { status: 403 })),
    zoneIs(() => {
      throw new DOMException('zzodd words', 'TimeoutError');
    }),
    // Microsoft gives no pass for this permission.
    {
      renewal: ({ body }: OutboundCall) =>
        body.includes('MailboxSettings') ? Response.json({ error: 'invalid_grant', error_description: 'zzodd words' }, { status: 400 }) : undefined,
    },
  ]) {
    for (const each of ANSWERS) {
      const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
      errors.mockClear();
      const { mail, sent } = await answered(each, options);
      expect(sent.isError).toBe(false);
      expect(mail.box.sent).toBe(true);
      expect(wishesOf(mail.h.calls, each.step)).toBe('IdType="ImmutableId"');
      expect(errors).toHaveBeenCalledTimes(1);
      expect(String(errors.mock.calls[0]?.[0])).toMatch(/^The time zone of the mailbox was not used: /);
      expect(JSON.stringify(errors.mock.calls)).not.toContain('zzodd');
      expect(writtenState(mail.h)).not.toContain('zzodd');
      expect(sent.text).not.toContain('zzodd');
    }
  }
});
