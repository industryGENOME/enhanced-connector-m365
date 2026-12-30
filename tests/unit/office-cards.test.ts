import { expect, test } from 'vitest';
import { newer } from '../sample-box.js';
import { CARD } from '../sample-card.js';
import { connectedBoxes, REPLY_OFF, REPLY_ON, TURN_ON } from '../sample-mailbox.js';

const patchOf = (automaticRepliesSetting: object) => ({ what: 'PATCH /me/mailboxSettings', body: { automaticRepliesSetting } });

test('T-N8: "off" without a choice changes the status alone, and says that the texts stay', async () => {
  const none = { internalReplyMessage: '', externalReplyMessage: '<html><body></body></html>' };
  for (const [reply, said] of [
    [REPLY_ON, 'The texts stay saved in Outlook, and who outside gets a reply stays as it was.'],
    // Only the one for others, whom nobody answers now.
    [{ ...REPLY_ON, internalReplyMessage: '', externalAudience: 'none' }, 'The texts stay saved in Outlook, and who outside gets a reply stays as it was.'],
    [{ ...REPLY_ON, ...none }, 'Who outside gets a reply stays as it was.'],
  ] as const) {
    const { office, open, changes, box } = await connectedBoxes({ reply: { ...reply } });
    const card = await open(await office({ action: 'off' }));
    expect(card.text()).toMatch(/^Turn off your out-of-office reply\?/);
    expect(card.text()).not.toMatch(/emptied|replaced|after this/);
    await card.press('Turn off');
    expect(changes()).toEqual([patchOf({ status: 'disabled' })]);
    expect(box.reply).toEqual({ ...reply, status: 'disabled' });
    expect(card.told).toEqual([`The person pressed Turn off on the card. Microsoft saved that the out-of-office reply of "work" is off. ${said}`]);
  }
});

test('T-N8: the description says that turning off keeps the texts unless the person asks to clear them, and names both choices', async () => {
  const { h, token } = await connectedBoxes();
  const { result } = (await (await newer(h, 'tools/list', {}, token, CARD)).json()) as {
    result: { tools: { name: string; description: string; inputSchema: { properties: Record<string, { description: string }> } }[] };
  };
  const tool = result.tools.find(({ name }) => name === 'cec_out_of_office');
  expect(tool?.description).toContain('Turning it off keeps the texts, unless the person asks to clear them.');
  expect(tool?.inputSchema.properties.clear_texts).toMatchObject({ type: 'boolean', enum: [true], description: expect.stringMatching(/only when the person asks/) });
  expect(tool?.inputSchema.properties.others?.description).toMatch(/With "off" only when the person asks/);
});

test('T-N10: the card for "on" shows each saved text that is replaced, and names none that stays', async () => {
  const saved = 'Saved now, will be replaced';
  const both = await connectedBoxes({ reply: { ...REPLY_ON } });
  const card = await both.open(await both.office(TURN_ON));
  expect(card.text()).toMatch(/Text for colleagues\s*I am away\.\nAsk <Anna> & Ben\./);
  expect(card.text()).toMatch(/Saved now, will be replaced: text for colleagues\s*old words & more\nsecond line/);
  expect(card.text()).toMatch(/Saved now, will be replaced: text for others\s*old words for others/);

  // For nobody outside, their old text stays, and so it is not named.
  const nobody = await connectedBoxes();
  const own = await nobody.open(await nobody.office({ ...TURN_ON, others: 'nobody', text_for_others: undefined }));
  expect(own.text()).toContain(`${saved}: text for colleagues`);
  expect(own.text()).not.toMatch(/text for others|old words for others/i);

  const empty = await connectedBoxes({ reply: { ...REPLY_OFF, internalReplyMessage: '<p>\n</p>', externalReplyMessage: undefined } });
  expect((await empty.open(await empty.office(TURN_ON))).text()).not.toContain(saved);
});

test('T-N10: hostile texts are shown as text on both cards', async () => {
  const hostile = '<script>zzscript()</script><style>zzstyle</style><a href="javascript:zz()">Send</a> &lt;b onclick="x"&gt;bold&lt;/b&gt; \u202Eturned';
  const reply = { ...REPLY_ON, internalReplyMessage: hostile, externalReplyMessage: hostile };
  for (const [args, label] of [
    [TURN_ON, 'Saved now, will be replaced: text for colleagues'],
    [{ action: 'off', clear_texts: true }, 'Text for colleagues, will be emptied'],
  ] as const) {
    const { office, open } = await connectedBoxes({ reply: { ...reply } });
    // The sample browser throws on page code, so whatever is there came in as text.
    const card = await open(await office(args));
    expect(card.text()).toContain(label);
    expect(card.text()).toContain('Send <b onclick="x">bold</b> [U+202E]turned');
    expect(card.text()).not.toMatch(/zz|\u202E/);
    expect(card.main.all('script').length + card.main.all('b').length + card.main.all('style').length).toBe(0);
  }
});
