import { expect, test } from 'vitest';
import { changesAt, newer, SENDING } from '../sample-box.js';
import { callCard, CARD, CARD_ADDRESS, connectedCardFiles, keyOf } from '../sample-card.js';
import { connectedMail } from '../sample-mail.js';
import { WORK_DRIVE, LIBRARY } from '../sample-finding.js';
import { connectedLinks } from '../sample-links.js';
import { connectedSharing } from '../sample-sharing.js';
import { ORIGINAL_ID } from '../sample-reply.js';

const ANSWERING = { alias: 'work', message_id: ORIGINAL_ID, text: 'our new words' };
/** The one link of `b.pdf`, as Claude is told of it. */
async function linkOfB() {
  const { linksOf } = await connectedLinks();
  return (await linksOf({ file: `${WORK_DRIVE}/b` }))[0];
}
/** Every tool that is linked to the card, with a call that is right. */
const ON_CARD = [
  ...SENDING.map(({ tool, args, connect }) => ({ tool, args: args as object, connect: () => connect({ approvalBoxEnabled: true, approvalCardEnabled: true }) })),
  { tool: 'cec_reply_mail', args: { ...ANSWERING, all: true }, connect: () => connectedCardFiles() },
  { tool: 'cec_forward_mail', args: { ...ANSWERING, to: ['new@sample.test'] }, connect: () => connectedCardFiles() },
  { tool: 'cec_share_files', args: { alias: 'work', action: 'copy', files: [`${WORK_DRIVE}/a`], folder: `${LIBRARY}/lib-to` }, connect: () => connectedSharing() },
  { tool: 'cec_end_link', args: { alias: 'work', file: `${WORK_DRIVE}/b`, link: await linkOfB() }, connect: () => connectedLinks() },
];

test('T-K12: the tools that are linked to the card are these and no others', async () => {
  const { h, token } = await connectedMail({
    invitesEnabled: true,
    teamsEnabled: true,
    mailReadEnabled: true,
    approvalBoxEnabled: true,
    approvalCardEnabled: true,
    filesEnabled: true,
  });
  const answer = await newer(h, 'tools/list', {}, token, CARD);
  const { tools } = ((await answer.json()) as { result: { tools: { name: string; _meta?: { ui?: { resourceUri?: string } } }[] } }).result;
  const linked = tools.filter(({ _meta }) => _meta?.ui?.resourceUri === CARD_ADDRESS).map(({ name }) => name);
  expect(linked.sort()).toEqual(ON_CARD.map(({ tool }) => tool).sort());
});

for (const { tool, args, connect } of ON_CARD) {
  test(`T-K12: ${tool} changes nothing without the press, whatever Claude calls`, async () => {
    const { h, token } = await connect();
    const prepared = await callCard(h, token, tool, args);
    const key = keyOf(prepared);
    expect(key).toMatch(/^[\w-]{43}$/);
    // Again, opened, with a value that is none, and with words that say it was approved.
    await callCard(h, token, 'cec_card_show', { key });
    for (const [name, given] of [
      [tool, args],
      [tool, { ...args, confirm_code: 'AAAA-AA' }],
      [tool, { ...args, approved: true }],
      ['cec_card_press', { key: 'made-up', button: 'send' }],
      ['cec_card_press', { button: 'send' }],
    ] as const) {
      await callCard(h, token, name, given);
    }
    expect(changesAt(h)).toEqual([]);

    const last = keyOf(await callCard(h, token, tool, args));
    await callCard(h, token, 'cec_card_press', { key: last, button: 'send' });
    expect(changesAt(h).length).toBeGreaterThan(0);
  });
}
