import { afterEach, expect, test, vi } from 'vitest';
import type { Harness } from '../helpers.js';
import { callNewer, changesAt, connectedBox, connectedMailBox, FORM, FORM_AND_LINK, newer, SENDING } from '../sample-box.js';
import { CARD, connectedCard, keyOf } from '../sample-card.js';
import { quiet } from '../sample-hostile.js';
import { connectedMail, EMAIL } from '../sample-mail.js';
import { CARD_ON, connectedPage, PAGE_KINDS, pathIn, requestIn, wordsOf } from '../sample-page.js';
import { connectedAnswering } from '../sample-reply.js';
import { auditRows, callTool, codeIn } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

interface Listed {
  name: string;
  description: string;
}
const toolsFor = async (h: Harness, token: string, capabilities: object = {}) =>
  ((await (await newer(h, 'tools/list', {}, token, capabilities)).json()) as { result: { tools: Listed[] } }).result.tools;
const ON = { invitesEnabled: true, teamsEnabled: true, mailReadEnabled: true };
/** A draft as something that comes by itself. */
const PROMISE = /saved as a draft|becomes a draft|in (?:your )?Drafts/i;

test('T-N7: no description, answer or page for the approval page promises a draft', async () => {
  quiet();
  const { h, token } = await connectedMail({ ...CARD_ON, ...ON });
  for (const { name, description } of await toolsFor(h, token)) {
    // This one saves a draft because it was asked for one.
    if (name !== 'cec_draft_mail') expect(description, name).not.toMatch(PROMISE);
  }
  for (const { kind } of PAGE_KINDS) {
    const { ask, open, press, status } = await connectedPage(kind);
    const asked = await ask();
    const waiting = [asked.text, (await ask()).text, (await status(requestIn(asked))).text, wordsOf(await open(pathIn(asked)))];
    for (const text of waiting) {
      expect(text, kind).toContain('If nobody answers in that time, nothing is sent and nothing is saved.');
      expect(text, kind).not.toMatch(/draft/i);
    }
    expect(wordsOf(await press(pathIn(asked), 'dont-send')), kind).not.toMatch(/draft/i);
    expect((await status(requestIn(asked))).text, kind).not.toMatch(/draft/i);
  }
});

test('T-N7: Save as draft on the card and cec_draft_mail save one draft and send nothing, as before', async () => {
  quiet();
  const { h, token, prepare, press } = await connectedCard();
  expect((await toolsFor(h, token, CARD)).find(({ name }) => name === 'cec_send_mail')?.description).toContain('who sends it, saves it as a draft or discards it there');
  h.calls.length = 0;
  await press(keyOf(await prepare()), 'draft');
  expect(changesAt(h)).toEqual(['/me/messages']);
  expect(auditRows(h).at(-1)).toMatchObject({ outcome: 'saved-as-draft' });
  h.calls.length = 0;
  const { text } = await callNewer(h, token, 'cec_draft_mail', { ...EMAIL, kind: 'new' }, { capabilities: {} });
  expect(text).toContain('Saved as a draft, not sent');
  expect(changesAt(h)).toEqual(['/me/messages']);
});

test('T-N7, T-N11: a copy with the card switched off keeps its box, its words and the draft of an email that nobody answers', async () => {
  quiet();
  const { h, token } = await connectedMail({ ...ON, approvalBoxEnabled: true });
  const tools = await toolsFor(h, token, FORM_AND_LINK);
  expect(tools.map(({ name }) => name).toSorted()).toEqual(
    [
      ...['cec_create_event', 'cec_forward_mail', 'cec_list_accounts', 'cec_list_work_area', 'cec_post_channel_message'],
      ...['cec_read_mail', 'cec_reply_mail', 'cec_search_mail', 'cec_send_chat_message', 'cec_send_mail'],
    ],
  );
  for (const name of ['cec_send_mail', 'cec_reply_mail', 'cec_forward_mail']) {
    expect(tools.find((tool) => tool.name === name)?.description, name).toContain('Without an answer it is saved as a draft.');
  }
  for (const sending of SENDING) {
    const { h: own, call } = await connectedBox(sending);
    const asked = await call();
    expect(asked.request?.mode, sending.kind).toBe('form');
    const { text } = await call({}, { action: 'cancel', state: asked.state });
    expect(changesAt(own), sending.kind).toEqual(sending.kind === 'email' ? ['/me/messages'] : []);
    expect(text, sending.kind).toContain(sending.kind === 'email' ? 'waits in Drafts of "work"' : 'nothing was saved');
  }
  const { box, steps, reply } = await connectedAnswering();
  const asked = await reply({}, { capabilities: FORM });
  await reply({}, { action: 'cancel', state: asked.state });
  expect(box.sent).toBeFalsy();
  expect(steps()).toEqual(expect.arrayContaining([expect.stringMatching(/createReply/)]));
  // A client that cannot show the box.
  const mail = await connectedMailBox();
  expect((await mail.call({}, { capabilities: {} })).text).toContain('waits in Drafts of "work"');
  expect(changesAt(mail.h)).toEqual(['/me/messages']);
});

test('T-N11: the regulated copy, with neither box nor card, still sends after a preview and its code, and has no page', async () => {
  quiet();
  const { h, token, send } = await connectedMail();
  expect((await toolsFor(h, token, CARD)).map(({ name }) => name)).toEqual(['cec_list_accounts', 'cec_send_mail', 'cec_list_work_area']);
  const { text } = await send();
  expect(text).toContain('Confirm code');
  expect(text).not.toMatch(/approvals|draft/i);
  expect(changesAt(h)).toEqual([]);
  const sent = await callTool(h, token, 'cec_send_mail', { ...EMAIL, confirm_code: codeIn(text) });
  expect(sent.isError).toBe(false);
  expect(changesAt(h)).toEqual(['/me/messages', '/me/messages/sample-message-id-1/send']);
});
