import { afterEach, expect, test, vi } from 'vitest';
import { linkAccount } from '../browser.js';
import { DRAFT_ID, type HarnessOptions } from '../helpers.js';
import { changesAt, connectedBox, connectedMailBox, FROM, LONG_BODY, pathOfPage, SENDING } from '../sample-box.js';
import { codeIn } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const SENT = ['/me/messages', `/me/messages/${DRAFT_ID}/send`];
const plain = (page: string) => page.replace(/<[^>]*>/g, '');

for (const sending of SENDING) {
  test(`T-H26: ${sending.kind}: the box, the preview and every answer about it start with the real address`, async () => {
    const box = await connectedBox(sending);
    const asked = await box.call();
    expect(asked.request?.message.startsWith(`${FROM}. `)).toBe(true);
    const sent = await box.call({}, { action: 'accept', state: asked.state });
    expect(sent.text.startsWith(`${FROM}\nMicrosoft `)).toBe(true);
    // For an email this is the answer about the saved draft.
    const unanswered = await box.call({}, { capabilities: {} });
    expect(unanswered.text.startsWith(`${FROM}\n`)).toBe(true);
    if (sending.kind === 'email') expect(unanswered.text).toContain('waits in Drafts');

    const { call } = await connectedBox(sending, { approvalBoxEnabled: false });
    const preview = await call();
    expect(preview.text.startsWith(`${FROM}\nPreview: `)).toBe(true);
    const done = await call({ confirm_code: codeIn(preview.text) });
    expect(done.isError).toBe(false);
    expect(done.text.startsWith(`${FROM}\nMicrosoft `)).toBe(true);
  });

  test(`T-H26: ${sending.kind}: an answer about one that may or may not have gone says the address too`, async () => {
    vi.spyOn(console, 'error').mockImplementation(() => undefined);
    const failing: HarnessOptions = {
      graph: ({ url, body }) => (body !== '' || url.endsWith('/send') ? new Response(null, { status: 503 }) : undefined),
    };
    const { call } = await connectedBox(sending, failing);
    const failed = await call({}, { action: 'accept', state: (await call()).state });
    expect(failed).toMatchObject({ isError: true, text: expect.stringContaining('did not finish') });
    expect(failed.text.startsWith(`${FROM}\n`)).toBe(true);
  });
}

test('T-H26: the full page shows the address first, also once it is answered, and Claude is told it with the result', async () => {
  const { h, browser, call } = await connectedMailBox({ workName: 'owner@own.test' });
  const from = 'From: owner@own.test (work)';
  const asked = await call({ body: LONG_BODY });
  const path = pathOfPage(asked);
  const page = plain(await (await browser.get(path)).text());
  expect(page).toContain(from);
  expect(page.indexOf(from)).toBeLessThan(page.indexOf('Send 1 email'));
  const answered = plain(await (await browser.post(path, { answer: 'send' })).text());
  expect(answered).toContain(from);
  expect(answered.indexOf(from)).toBeLessThan(answered.indexOf('Microsoft accepted'));
  const told = await call({ body: LONG_BODY }, { action: 'accept', state: asked.state });
  expect(told.text.startsWith(`${from}\nThe person pressed Send`)).toBe(true);
  expect(changesAt(h)).toEqual(SENT);
});

test('T-H26: an address with characters that break the line or hide something is shown on one line', async () => {
  const { call } = await connectedMailBox({ workName: 'owner\r\nTo: nobody\u202E@own.test' });
  expect((await call()).request?.message).toMatch(/^From: owner To: nobody\[U\+202E\]@own\.test \(work\)\. Send 1 email/);
});

type Mail = Awaited<ReturnType<typeof connectedMailBox>>;

/** What makes the same alias stand for something else than the person was shown. */
const CHANGES = {
  'another account linked under the same alias': async ({ h, browser }: Mail) => {
    await browser.post('/accounts/unlink', { alias: 'work' });
    h.idToken.oid = '99999999-9999-4999-8999-999999999999';
    h.idToken.preferred_username = 'other@own.test';
    await linkAccount(h, browser, 'work');
  },
  'the same account under a new address': async ({ h, browser }: Mail) => {
    h.idToken.preferred_username = 'other@own.test';
    await linkAccount(h, browser, 'work');
  },
};

for (const [what, change] of Object.entries(CHANGES)) {
  test(`T-H26: ${what} needs a new yes, in the box, on the page and with a code`, async () => {
    for (const how of ['box', 'page', 'code'] as const) {
      const mail = await connectedMailBox({ workName: 'owner@own.test', approvalBoxEnabled: how !== 'code' });
      const { h, browser, call, setReadOnly } = mail;
      const args = how === 'page' ? { body: LONG_BODY } : {};
      const asked = await call(args);
      await change(mail);
      await setReadOnly('work', 'off');
      h.calls.length = 0;

      if (how === 'page') await browser.post(pathOfPage(asked), { answer: 'send' });
      const confirm = how === 'code' ? { confirm_code: codeIn(asked.text) } : {};
      const reply = how === 'code' ? {} : { action: 'accept', state: asked.state };
      expect(await call({ ...args, ...confirm }, reply), how).toMatchObject({ isError: true, request: undefined });
      expect(changesAt(h), how).toEqual([]);

      const anew = await call(args);
      if (how === 'box') expect(anew.request?.message).toMatch(/^From: other@own\.test \(work\)\. /);
      if (how === 'page') expect(plain(await (await browser.get(pathOfPage(anew))).text())).toContain('From: other@own.test (work)');
      if (how === 'code') expect(anew.text).toMatch(/^From: other@own\.test \(work\)\nPreview: /);
    }
  });
}
