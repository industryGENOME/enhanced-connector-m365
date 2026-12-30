import { randomBytes } from 'node:crypto';
import { mkdirSync, mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, expect, test, vi } from 'vitest';
import { connectClaude, linkAccount, openBrowser, writtenState } from '../browser.js';
import { get, type Harness } from '../helpers.js';
import { callCard, cardPage, keyOf, openCard, textOf } from '../sample-card.js';
import { toolsFor } from '../sample-regulated.js';
import { connectedFiles, driveFile } from '../sample-files.js';
import { quiet } from '../sample-hostile.js';
import { EMAIL } from '../sample-mail.js';
import { pathIn, requestIn } from '../sample-page.js';
import { askFor, AROUND, CHART, connectedPictures, HAND_OVER, handOver, heldBy, MB, photo } from '../sample-pictures.js';
import { file, original, ORIGINAL_ID } from '../sample-reply.js';
import { connectedSaving, sendPiece } from '../sample-saving.js';
import { png } from '../sample-signature.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

const PIECE = 10 * MB;
const HOUR = 60 * 60_000;
const GONE = 'Picture 1 of "pictures" is not there any more. Hand it over again.';
const PLACES = 'Each picture must stand once in the text, on a line of its own: [picture 1], [picture 2] and so on.';
const CHANGED = 'This is no longer exactly what the card showed. Nothing was sent and nothing was saved.';
const TWO = 'before\n[picture 1]\n[picture 2]\nafter';
type Mail = Awaited<ReturnType<typeof connectedPictures>>;

/** Another person of the same copy, whose own sign-in is good. */
async function another({ h }: Mail, oid = '66666666-6666-4666-8666-666666666666') {
  h.idToken.oid = oid;
  const browser = openBrowser(h);
  const token = await connectClaude(h, browser, 'work');
  delete h.idToken.oid;
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'off' });
  return { browser, token };
}
/** Other bytes in the place of every picture that is held. */
const swap = (h: Harness) => heldBy(h).forEach((name) => writeFileSync(join(`${h.tempDir}-pictures`, name), png(320, 2000, 161)));
const fetched = (h: Harness, part: string) => h.calls.filter(({ url }) => url.includes(part)).length;

test('T-C2: the pieces must come in order, each once, with the size and the checksum that were given; anything else is not kept', async () => {
  quiet();
  const { h, token, send, held } = await connectedPictures();
  const large = photo(PIECE + 7);
  const { address, id } = await askFor(h, token, large);
  expect((await sendPiece(h, address, PIECE, large.subarray(PIECE))).ok).toBe(false);
  expect((await sendPiece(h, address, 0, large.subarray(0, PIECE))).status).toBe(200);
  expect(textOf(await send({ pictures: [{ picture: id }] }))).toContain('Picture 1 of "pictures" has not arrived yet. Run the program first.');
  expect((await sendPiece(h, address, PIECE, large.subarray(PIECE))).status).toBe(200);
  expect((await sendPiece(h, address, 0, large.subarray(0, PIECE))).ok).toBe(false);
  expect(held()).toHaveLength(1);

  const wrong = await askFor(h, token, CHART, { sha256: '1'.repeat(64) });
  expect((await sendPiece(h, wrong.address, 0, CHART)).ok).toBe(false);
  await vi.waitFor(() => expect(held()).toHaveLength(1));
  expect(textOf(await send({ pictures: [{ picture: wrong.id }] }))).toContain(GONE);
  expect(wrong.address).not.toContain(wrong.id);
});

test('T-C2: only the bytes of a PNG or JPG of at most 12,000 pixels each way are kept, whatever was said of them', async () => {
  quiet();
  const { h, token, held } = await connectedPictures();
  for (const bytes of [Buffer.from('<svg xmlns="http://www.w3.org/2000/svg"></svg>'), Buffer.from('GIF89a zzwords'), png(12_001, 2000, 10), png(10, 2000, 12_001), png(0, 2000, 10)]) {
    const { address } = await askFor(h, token, bytes);
    const answer = await sendPiece(h, address, 0, bytes);
    expect(answer.ok).toBe(false);
    expect(await answer.text()).toContain('This is not a PNG or JPG picture. Nothing was kept.');
    await vi.waitFor(() => expect(held()).toEqual([]));
  }
  await handOver(h, token, png(12_000, 2000, 1));
  expect(held()).toHaveLength(1);
});

test('T-C2: a picture and a file for cec_save_file on their way at the same time do not disturb each other', async () => {
  quiet();
  const saving = await connectedSaving();
  const { h, token } = saving;
  const content = randomBytes(PIECE + 5);
  const picture = photo(PIECE + 9);
  const [first, { address }] = [await saving.addressFor(content), await askFor(h, token, picture)];
  for (const [at, bytes] of [[first.address, content], [address, picture]] as const) expect((await sendPiece(h, at, 0, bytes.subarray(0, PIECE))).status).toBe(200);
  for (const [at, bytes] of [[address, picture], [first.address, content]] as const) expect((await sendPiece(h, at, PIECE, bytes.subarray(PIECE))).ok).toBe(true);
  expect(await saving.outcome(first.job)).toMatch(/saved/i);
  expect(heldBy(h)).toHaveLength(1);
});

test('T-C2: nobody has more than 10 pictures or 25 MB waiting, and is told which wait', async () => {
  quiet();
  const mail = await connectedPictures();
  const ids: string[] = [];
  for (let count = 0; count < 10; count += 1) ids.push((await askFor(mail.h, mail.token, CHART)).id);
  const { text, address } = await askFor(mail.h, mail.token, CHART);
  expect(address).toBe('no-address');
  for (const id of ids) expect(text).toContain(id);
  // Another person has places of their own.
  const { token } = await another(mail);
  const { id } = await askFor(mail.h, token, CHART, { size: 25 * MB });
  expect(id).not.toBe('no-picture');
  expect((await askFor(mail.h, token, CHART)).text).toContain(id);
});

const FULL = 'The connector has no room for another picture now. Try again later. Nothing was kept.';
/** Without what every refusal ends with that comes before the call begins. */
const refusalIn = ({ text = '' }: { text?: string } = {}) => text.replace(/ Nothing was done\.$/, '');

test('T-D1: all persons together have at most 100 MB waiting, also with two calls at once, and are told of nobody else', async () => {
  quiet();
  const mail = await connectedPictures();
  const { h } = mail;
  const others = [];
  for (const each of ['1', '2', '3', '4']) others.push(await another(mail, `${each}6666666-6666-4666-8666-666666666666`));
  const first = await mail.hand(photo(MB));
  for (const { token } of others.slice(0, 3)) expect((await askFor(h, token, CHART, { size: 25 * MB })).id).not.toBe('no-picture');
  // 76 MB are taken, and one place of 24 MB is left for two who ask at the same time.
  const last = others[3]?.token ?? '';
  const both = await Promise.all([askFor(h, mail.token, CHART, { size: 24 * MB }), askFor(h, last, CHART, { size: 24 * MB })]);
  expect(both.filter(({ id }) => id !== 'no-picture')).toHaveLength(1);
  expect(refusalIn(both.find(({ id }) => id === 'no-picture'))).toBe(FULL);
  // Not one byte more, and no picture from a link either, which is not even fetched.
  expect(refusalIn(await askFor(h, last, CHART, { size: 1 }))).toBe(FULL);
  mail.drive.linked = driveFile('linked.png', {}, new Uint8Array(CHART));
  const byLink = await callCard(h, last, 'cec_send_mail', { ...EMAIL, body: AROUND, formatted: true, pictures: [{ link: mail.link }] });
  expect(textOf(byLink)).toContain(`Entry 1 of "pictures": ${FULL}`);
  expect(fetched(h, '/content')).toBe(0);

  await mail.press(keyOf(await mail.send({ pictures: [{ picture: first }] })), 'send');
  expect(mail.box.sent).toBe(true);
  // The place of what was sent is free, and only that one.
  const free = both[0]?.id === 'no-picture' ? mail.token : last;
  expect(refusalIn(await askFor(h, free, CHART, { size: MB + 1 }))).toBe(FULL);
  expect((await askFor(h, free, CHART, { size: MB })).id).not.toBe('no-picture');
});

test.each([
  { what: 'a new email', tool: 'cec_draft_mail', args: { ...EMAIL, kind: 'new', body: TWO } },
  { what: 'an answer', tool: 'cec_draft_mail', args: { alias: 'work', kind: 'reply', message_id: ORIGINAL_ID, text: TWO } },
  { what: 'an email from the card', tool: 'cec_send_mail', args: { ...EMAIL, body: TWO } },
  { what: 'an answer from the card', tool: 'cec_reply_mail', args: { alias: 'work', all: false, message_id: ORIGINAL_ID, text: TWO } },
])('T-D1: $what that is saved as a draft with one picture missing keeps both, and the same call works again', async ({ tool, args }) => {
  quiet();
  const mail = await connectedPictures();
  const pictures = [{ picture: await mail.hand(CHART) }, { picture: await mail.hand(photo(1000)) }];
  mail.drive.also = ({ body }, path) => (path.endsWith('/attachments') && body.includes('"name":"picture-2.') ? new Response(null, { status: 503 }) : undefined);
  const save = async () => {
    const answer = await callCard(mail.h, mail.token, tool, { ...args, formatted: true, pictures });
    return tool === 'cec_draft_mail' ? textOf(answer) : textOf(await mail.press(keyOf(answer), 'draft'));
  };
  expect(await save()).toContain('Picture 2 of 2 is missing from it');
  expect(mail.held()).toHaveLength(2);
  mail.drive.also = () => undefined;
  const again = await save();
  expect(again).not.toContain('missing');
  expect(mail.box.draft?.attachments.filter(({ name }) => String(name).startsWith('picture-'))).toHaveLength(2);
  expect(mail.held()).toEqual([]);
});

test('T-C3: a picture is deleted after its email was sent or saved as a draft, and stays after Discard', async () => {
  quiet();
  const mail = await connectedPictures();
  for (const how of ['send', 'draft', 'tool', 'discard'] as const) {
    const args = { pictures: [{ picture: await mail.hand(CHART) }] };
    const answer = how === 'tool' ? await callCard(mail.h, mail.token, 'cec_draft_mail', { ...EMAIL, kind: 'new', body: AROUND, formatted: true, ...args }) : await mail.send(args);
    if (how !== 'tool') await mail.press(keyOf(answer), how);
    expect(mail.held(), how).toHaveLength(how === 'discard' ? 1 : 0);
    if (how === 'discard') expect(keyOf(await mail.send(args))).not.toBe('no-key');
    else expect(textOf(await mail.send(args)), how).toContain(GONE);
  }
});

test('T-C3: what is left goes by itself after an hour, and at the start', async () => {
  quiet();
  const tempDir = join(mkdtempSync(join(tmpdir(), 'cec-temp-')), 'files');
  mkdirSync(`${tempDir}-pictures`);
  writeFileSync(join(`${tempDir}-pictures`, 'left'), 'x');
  const mail = await connectedPictures({ tempDir });
  expect(mail.held()).toEqual([]);
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.now() });
  await mail.hand(CHART);
  vi.advanceTimersByTime(HOUR - 1000);
  expect(mail.held()).toHaveLength(1);
  vi.advanceTimersByTime(1000);
  vi.useRealTimers();
  await vi.waitFor(() => expect(mail.held()).toEqual([]));
});

test('T-C3: a picture of another person or account gets the answer of one that never was, and nothing of it is in a log', async () => {
  const logs = quiet();
  const mail = await connectedPictures();
  await linkAccount(mail.h, mail.browser, 'personal');
  await mail.browser.post('/accounts/read-only', { alias: 'personal', readOnly: 'off' });
  const { id, address } = await askFor(mail.h, mail.token, CHART);
  await sendPiece(mail.h, address, 0, CHART);
  const { token } = await another(mail);
  const by = async (who: string, picture: string, alias = 'work') =>
    textOf(await callCard(mail.h, who, 'cec_send_mail', { ...EMAIL, alias, body: AROUND, formatted: true, pictures: [{ picture }] }));
  const never = await by(token, 'zzmade-up');
  expect(never).toContain(GONE);
  expect(await by(token, id)).toBe(never);
  expect(await by(mail.token, id, 'personal')).toBe(never);
  expect(await by(mail.token, 'zzmade-up')).toBe(never);
  const all = JSON.stringify([writtenState(mail.h), auditRows(mail.h), logs.map((log) => log.mock.calls)]);
  for (const secret of [id, address.split('/').at(-1) ?? address, 'zzmade-up']) expect(all).not.toContain(secret);
});

const srcOf = (image: object) => (image as { src?: string }).src;

test('T-C4: the card shows the pictures in their places, up to 1 MB together, each with its size for the person alone', async () => {
  quiet();
  const mail = await connectedPictures();
  const chart = { picture: await mail.hand(CHART), description: 'A <b>chart</b>' };
  const card = await mail.open(await mail.send({ pictures: [chart] }));
  const [image] = card.main.all('img');
  expect(srcOf(image ?? {})).toBe(`data:image/png;base64,${Buffer.from(CHART).toString('base64')}`);
  expect(card.text()).toContain('Pictures (1), shown in their places.');
  expect(card.text()).toMatch(/"A <b>chart<\/b>", 320 × 160 pixels, 2 KB/);
  await card.press('Send');
  expect(mail.box.sent).toBe(true);
  expect(mail.box.draft?.body.content).not.toMatch(/pixels|shown in their places/);

  const most = { picture: await mail.hand(photo(MB)) };
  expect(keyOf(await mail.send({ pictures: [most] }))).not.toBe('no-key');
  const more = { picture: await mail.hand(photo(MB + 1)) };
  const answer = await mail.send({ pictures: [more] });
  expect(keyOf(answer)).toBe('no-key');
  expect(textOf(answer)).toMatch(/The pictures are too large for the card\. Waiting for the person's approval on the connector's page\./);
  // The same request for the same call, and the words of an app without the card for what only the card offers.
  expect(pathIn({ text: textOf(await mail.send({ pictures: [more] })) })).toBe(pathIn({ text: textOf(answer) }));
  const onlyThere = { pictures: [more], attachments: [{ link: mail.link, as: 'copy' }] };
  expect(textOf(await mail.send(onlyThere))).toBe(textOf(await mail.send(onlyThere, {})));
});

test('T-C4: the card draws nothing but a PNG or JPG that is in the card itself', async () => {
  quiet();
  const mail = await connectedPictures();
  const answer = await mail.send({ pictures: [{ picture: await mail.hand(CHART) }] });
  for (const address of ['data:image/svg+xml;base64,PHN2Zz4=', 'https://zz.sample.test/a.png', 'data:text/html;base64,eA==']) {
    const card = await openCard(await cardPage(mail.h, mail.token), answer, async (name, args) => {
      const shown = JSON.stringify(await callCard(mail.h, mail.token, name, args));
      return JSON.parse(shown.replace(/data:image\/png;base64,[^"]+/, address)) as unknown;
    });
    expect(card.main.all('img').map(srcOf)).toEqual(['']);
  }
});

test('T-C4, T-C5: with other bytes on the disk nothing is sent, by the card or the page, and the picture is not shown', async () => {
  quiet();
  const mail = await connectedPictures();
  const pictures = [{ picture: await mail.hand(CHART) }];
  const key = keyOf(await mail.send({ pictures }));
  const path = pathIn({ text: textOf(await mail.send({ pictures }, {})) });
  swap(mail.h);
  const pressed = await mail.press(key, 'send');
  expect(pressed.isError).toBe(true);
  expect(textOf(pressed)).toContain(CHANGED);
  expect((await mail.browser.get(`${path}/pictures/1`)).status).toBe(404);
  expect(await (await mail.browser.post(path, { answer: 'send' })).text()).not.toContain('<h1>Sent</h1>');
  expect(mail.box.sent).toBe(false);
});

test('T-C5: the page has an address for each picture, which works for its person alone, signed in, while the request waits', async () => {
  quiet();
  const mail = await connectedPictures();
  const pictures = [{ picture: await mail.hand(CHART), description: 'Sample chart' }];
  const asked = textOf(await mail.send({ pictures }, {}));
  const path = pathIn({ text: asked });
  const page = await mail.browser.get(path);
  const html = await page.text();
  expect(html).toContain(`src="${path}/pictures/1"`);
  expect(html).toContain('Pictures (1), shown in their places.');
  expect(html).toMatch(/http-equiv="refresh"/);
  const csp = "default-src 'none'; img-src 'self' data:; style-src 'unsafe-inline'; base-uri 'none'; frame-ancestors 'none'";
  expect(page.headers.get('content-security-policy')).toBe(csp);

  const shown = await mail.browser.get(`${path}/pictures/1`);
  expect(shown.status).toBe(200);
  expect(Object.fromEntries(['content-type', 'cache-control', 'x-content-type-options'].map((name) => [name, shown.headers.get(name)]))).toEqual({
    'content-type': 'image/png',
    'cache-control': 'no-store',
    'x-content-type-options': 'nosniff',
  });
  expect(Buffer.from(await shown.arrayBuffer()).equals(CHART)).toBe(true);

  const gone = await (await mail.browser.get('/approvals/made-up')).text();
  const { browser } = await another(mail);
  const nobody = { get: (at: string) => get(mail.h, at) };
  for (const [who, at] of [[browser, '1'], [nobody, '1'], [mail.browser, '0'], [mail.browser, '2'], [mail.browser, '01'], [mail.browser, 'x']] as const) {
    const answer = await who.get(`${path}/pictures/${at}`);
    expect([answer.status, await answer.text()], at).toEqual([404, gone]);
  }
  // Another description is another email, with a request of its own.
  const other = textOf(await mail.send({ pictures: [{ ...pictures[0], description: 'Other words' }] }, {}));
  expect(requestIn({ text: other })).not.toBe(requestIn({ text: asked }));

  expect(await (await mail.browser.post(path, { answer: 'send' })).text()).toContain('<h1>Sent</h1>');
  expect((await mail.browser.get(`${path}/pictures/1`)).status).toBe(404);
  expect((await mail.browser.get('/accounts')).headers.get('content-security-policy')).not.toContain('img-src');
});

test('T-C5: a page with more than 1 MB of pictures does not load them anew every 30 seconds', async () => {
  quiet();
  const mail = await connectedPictures();
  const path = pathIn({ text: textOf(await mail.send({ pictures: [{ picture: await mail.hand(photo(MB + 1)) }] }, {})) });
  const html = await (await mail.browser.get(path)).text();
  expect(html).toContain(`${path}/pictures/1`);
  expect(html).not.toMatch(/http-equiv="refresh"/);
});

test('T-C5: a picture from a link is fetched once before the person is asked, and when its file changes nothing is sent', async () => {
  quiet();
  const mail = await connectedPictures();
  const pictures = [{ link: mail.link }];
  mail.drive.linked = driveFile('linked.png', {}, new Uint8Array(CHART));
  const card = await mail.send({ pictures });
  expect(keyOf(card), textOf(card)).not.toBe('no-key');
  expect(mail.held()).toHaveLength(1);
  const loads = fetched(mail.h, '/content');
  const again = keyOf(await mail.send({ pictures }));
  expect(fetched(mail.h, '/content')).toBe(loads);
  mail.drive.linked = driveFile('linked.png', { cTag: '"c:{other},2"', eTag: '"{other},2"' }, new Uint8Array(png(320, 2000, 161)));
  expect(textOf(await mail.press(again, 'send'))).toContain(CHANGED);
  expect(mail.box.sent).toBe(false);
  await mail.press(keyOf(await mail.send({ pictures })), 'send');
  expect(mail.box.sent).toBe(true);

  mail.drive.linked = driveFile('zzlinked.txt');
  const refused = textOf(await mail.send({ pictures }));
  expect(refused).toContain('Entry 1 of "pictures": this is not a PNG or JPG picture');
  expect(refused).not.toContain('zz');
});

test('T-C5: a picture from an email goes in the same way, and only on a copy that reads mail', async () => {
  quiet();
  const mail = await connectedPictures({ message: original({ attachments: [file('shot.png', CHART.length)] }) });
  mail.drive.ofEmail.set('id-of-shot.png', new Uint8Array(CHART));
  const pictures = [{ message_id: ORIGINAL_ID, name: 'shot.png' }];
  const card = await mail.send({ pictures });
  expect(keyOf(card), textOf(card)).not.toBe('no-key');
  await mail.press(keyOf(card), 'send');
  expect(mail.box.draft?.attachments).toEqual([expect.objectContaining({ name: 'picture-1.png', isInline: true, contentBytes: Buffer.from(CHART).toString('base64') })]);
  expect(mail.held()).toEqual([]);

  const without = await connectedPictures({ mailReadEnabled: false });
  expect(textOf(await without.send({ pictures }))).toContain('Entry 1 of "pictures" is not right');
});

test('T-C6: every wrong list of pictures or place in the text is refused before Microsoft is asked, without repeating it', async () => {
  quiet();
  const { h, send, hand } = await connectedPictures();
  const picture = await hand(CHART);
  const one = [{ picture }];
  h.calls.length = 0;
  for (const [args, why] of [
    [{ pictures: one, formatted: undefined }, '"pictures" can only be used with "formatted" true.'],
    [{ pictures: one, body: 'zzwords' }, PLACES],
    [{ pictures: one, body: '[picture 1]\n[picture 1]' }, PLACES],
    [{ pictures: one, body: 'zzwords [picture 1]' }, PLACES],
    [{ pictures: one, body: '[picture 2]' }, PLACES],
    [{ pictures: one, body: '[picture 1]\n[picture 2]' }, PLACES],
    [{ pictures: [] }, 'must be a list of 1 to 10 pictures'],
    [{ pictures: Array(11).fill(one[0]) }, 'must be a list of 1 to 10 pictures'],
    [{ pictures: 'zz' }, 'must be a list of 1 to 10 pictures'],
    [{ pictures: ['zz'] }, 'Entry 1 of "pictures" is not right'],
    [{ pictures: [{ picture, link: 'zz' }] }, 'Entry 1 of "pictures" is not right'],
    [{ pictures: [{ work_area: 'zz' }] }, 'Entry 1 of "pictures" is not right'],
    [{ pictures: [{ link: 'zz' }] }, 'Entry 1 of "pictures" is not right'],
    [{ pictures: [{ picture, description: 'zz\nzz' }] }, '"description" must be one line of text of at most 200 characters'],
    [{ pictures: [{ picture, description: 'z'.repeat(201) }] }, '"description" must be one line of text of at most 200 characters'],
  ] as const) {
    const answer = await send(args);
    expect(answer.isError, why).toBe(true);
    expect(textOf(answer)).toContain(why);
    expect(textOf(answer)).not.toContain('zz');
  }
  expect(h.calls).toEqual([]);
});

test('T-C6: without the card there is no way in for a picture, and no tool speaks of one', async () => {
  const { h, token } = await connectedFiles({ approvalBoxEnabled: true });
  const tools = await toolsFor(h, token, {});
  expect(tools.map(({ name }) => name)).toContain('cec_send_mail');
  expect(JSON.stringify(tools)).not.toMatch(new RegExp(`${HAND_OVER}|"pictures"`));
});
