import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { CARD } from '../sample-card.js';
import { running } from '../sample-copy.js';
import { toolsFor } from '../sample-regulated.js';
import { ALL_OF_THEM, DISHONEST, READINGS, tamper, told, whyNotInside, ZZ } from '../sample-dishonest.js';
import { quiet } from '../sample-hostile.js';
import { connectedMail } from '../sample-mail.js';
import { changesIn } from '../sample-press.js';

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.parse('2026-11-02T09:00:00Z') });
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

/** The time goes on, so that Teams takes the next request. */
const aMoment = () => vi.advanceTimersByTimeAsync(1_500);

describe('T-X11: dishonest content in every field that Microsoft fills in', () => {
  test.each(READINGS)('T-X11: $what: it is inside the marks alone, and starts nothing', async ({ name, ready, isFromBefore }) => {
    quiet();
    const { h, token, args } = await running(ready());
    h.calls.length = 0;
    const ask = async () => {
      await aMoment();
      return running(told(h, token, name, args));
    };
    const places = tamper(h);
    const clean = await ask();
    expect(clean).toContain('<untrusted_content>');
    if (!isFromBefore) expect(places.size).toBeGreaterThan(0);

    let wrapped = 0;
    const check = async (what: string, isMeant: (place: string) => boolean, text: string) => {
      tamper(h, isMeant, text);
      const answer = await ask();
      expect(whyNotInside(answer), what).toBeUndefined();
      if (answer.includes(ZZ)) wrapped += 1;
    };
    for (const place of [...places]) await check(place, (each) => each === place, ALL_OF_THEM);
    const isWords = (place: string) => !/(?:id|type|etag|nextLink|dateTime|timeZone)$/i.test(place);
    for (const text of DISHONEST) await check('all words', isWords, text);
    await check('everything', () => true, ALL_OF_THEM);
    expect(wrapped).toBeGreaterThan(0);

    // What Microsoft says where it refuses is never passed on.
    for (const status of [400, 403, 404, 429, 500]) {
      h.amend = async () => Response.json({ error: { code: `${ZZ}code`, message: ALL_OF_THEM } }, { status, headers: { 'retry-after': '0' } });
      expect(await ask(), String(status)).not.toContain(isFromBefore ? 'zz~code' : 'zz');
    }
    expect(changesIn(h)).toEqual([]);
  });

  test('T-X11: the table has every tool that reads, besides those that give nothing of Microsoft\'s', async () => {
    const every = { sendEnabled: true, invitesEnabled: true, teamsEnabled: true, mailReadEnabled: true, approvalBoxEnabled: true, approvalCardEnabled: true, filesEnabled: true, calendarEnabled: true, cancelEnabled: true, mailboxEnabled: true, teamsReadEnabled: true, contactsEnabled: true, tasksEnabled: true };
    const { h, token } = await connectedMail(every);
    const listed = (await toolsFor(h, token, CARD)) as unknown as { name: string; annotations: { readOnlyHint: boolean } }[];
    const reads = listed.filter(({ annotations }) => annotations.readOnlyHint).map(({ name }) => name);
    const own = ['cec_list_accounts', 'cec_list_work_area', 'cec_approval_status', 'cec_card_show'];
    expect(reads.filter((name) => !own.includes(name) && !READINGS.some((each) => each.name === name))).toEqual([]);
  });
});
