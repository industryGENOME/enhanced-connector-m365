import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test } from 'vitest';
import { cleaned } from '../../src/accounts/clean-signature.js';
import { asSignature, plainSignature, signatureHtml, type Signature } from '../../src/accounts/signature.js';
import { connectedCardFiles } from '../sample-card.js';
import { saveFormatted, signaturesOf } from '../sample-formatted.js';
import { connectedMail } from '../sample-mail.js';
import { inPage, jpg, SIGNATURE_PATH } from '../sample-signature.js';

const PHONE = 'tel:+15550100';
const link = (words: string, style = '', address = PHONE) => `<a href="${address}"${style && ` style="${style}"`}>${words}</a>`;
const FIVE = ['+1', '(555)', '01', '0', '0'];
const NUMBER = '+1 (555) 0100';
const inFive = (style = '') => `${link(FIVE[0] ?? '', style)} ${link(FIVE[1] ?? '', style)} ${FIVE.slice(2).map((words) => link(words, style)).join('')}`;

const htmlOf = (html: string) => signatureHtml(cleaned(html).signature, ['cid:sample']);
const linksIn = (html: string) => [...html.matchAll(/<a href="([^"]*)"/g)].map(([, address]) => address);

test('T-U7: five links to one address in a row become one, with the same words and look', () => {
  const html = htmlOf(`Phone: ${inFive('color:#1d4ed8;text-decoration:none')} or write`);
  expect(linksIn(html)).toEqual([PHONE]);
  expect(html.replace(/<[^>]*>/g, '')).toBe(`Phone: ${NUMBER} or write`);
  // Each piece keeps its own color and has no line below it, as before.
  expect(html.match(/<span style="text-decoration:none;color:#1d4ed8">/g)).toHaveLength(5);
  expect(html).toMatch(/^Phone: <a [^>]*>.*<\/a> or write$/);
});

test('T-U7: pieces that look different go on looking different, and a space between them gets no line', () => {
  const html = htmlOf(`${link('+1')} ${link('555', 'color:#ff0000;font-size:20px')}`);
  expect(html).toBe(
    `<a href="${PHONE}" style="text-decoration:none"><span style="text-decoration:underline">+1</span> <span style="text-decoration:underline;color:#ff0000;font-size:20px">555</span></a>`,
  );
  // One that takes the color of the text around it still does.
  expect(htmlOf(link('+1', 'color:inherit') + link('555', 'color:inherit'))).toContain(`<a href="${PHONE}" style="text-decoration:none;color:inherit">`);
  // Where that cannot be kept beside one in the usual color of links, both stay.
  expect(linksIn(htmlOf(link('+1', 'color:inherit') + link('555')))).toHaveLength(2);
});

test('T-U7: pieces that each stand in an element of their own become one too, and so do a picture and its words', () => {
  const html = htmlOf(`<span style="font-size:12px">${link('+1')}</span><span> </span><b>${link('555')}</b>`);
  expect(linksIn(html)).toEqual([PHONE]);
  expect(html).toContain('<span style="font-size:12px"><span style="text-decoration:underline">+1</span></span><span> </span><b><span');
  // The blue of a link would turn into the color around it.
  expect(linksIn(htmlOf(`<span style="color:#ff0000">${link('+1')}</span>${link('555')}`))).toHaveLength(2);
  const picture = htmlOf(`${link(`<img src="${inPage(jpg())}" alt="Phone">`)} ${link('555')}`);
  expect(linksIn(picture)).toEqual([PHONE]);
  expect(picture).toContain('src="cid:sample"');
});

test('T-U7: links to other addresses, or with words, a line break or a picture between, stay apart as they were', () => {
  for (const between of [
    [link('555', '', 'tel:+15550199')],
    [' or ', link('555')],
    ['·', link('555')],
    ['<br>', link('555')],
    [`<img src="${inPage(jpg())}" alt="x">`, link('555')],
    [' ', link('mail', '', 'mailto:owner@sample.test'), ' ', link('555')],
  ]) {
    const html = `${link('+1')}${between.join('')}`;
    const kept = htmlOf(html);
    expect(linksIn(kept), html).toHaveLength(html.match(/<a /g)?.length ?? 0);
    expect(kept, html).not.toContain('text-decoration');
  }
  // Each in a cell or a paragraph of its own.
  const cells = `<table><tbody><tr><td>${link('+1')}</td><td>${link('555')}</td></tr></tbody></table><p>${link('+1')}</p><p>${link('555')}</p>`;
  expect(linksIn(htmlOf(cells))).toHaveLength(4);
});

test('T-U7: what became one is the same after another cleaning and another use, and counts as one link', async () => {
  const { signature } = cleaned(`${inFive()}<br>${inFive('color:#ff0000')}`);
  const again = cleaned(signatureHtml(signature, [])).signature;
  expect(again).toEqual(signature);
  expect(asSignature(signature)).toEqual(signature);
  // 20 links in pieces of 5 are 4: the limit is 15.
  const { h } = await connectedMail();
  const lines = Array.from({ length: 4 }, () => inFive()).join('<br>');
  expect(await signaturesOf(h).save(lines)).toEqual({ name: 'Formatted', removed: [] });
});

test('T-U7: a signature stored in pieces goes out with one link, on the card and on its page too, without being saved again', async () => {
  const mail = await connectedCardFiles();
  await saveFormatted(mail.h, 'x');
  const folder = join(mail.h.stateDir, 'signatures');
  const path = join(folder, readdirSync(folder)[0] ?? '');
  const stored = JSON.parse(readFileSync(path, 'utf8')) as { signatures: { content: Signature }[] };
  // As the connector wrote it before this change.
  const nodes = FIVE.flatMap((words, index) => [
    { tag: 'a', attributes: { href: PHONE }, style: { color: '#1d4ed8' }, children: [words] },
    ...(index < 2 ? [' '] : []),
  ]);
  const [first] = stored.signatures;
  if (!first) throw new Error('no signature was stored');
  first.content = { nodes: [{ tag: 'div', children: nodes }], pictures: [] };
  writeFileSync(path, JSON.stringify(stored));
  const before = readFileSync(path, 'utf8');

  const card = await mail.open(await mail.prepare());
  expect(card.text()).toContain(NUMBER);
  expect(card.main.all('span').filter(({ title }) => title === PHONE)).toHaveLength(1);
  await card.press('Send');
  expect(mail.box.sent).toBe(true);
  const content = mail.box.draft?.body.content ?? '';
  expect(linksIn(content)).toEqual([PHONE]);
  expect(content.match(/color:#1d4ed8/g)).toHaveLength(5);
  const page = await (await mail.browser.get(`${SIGNATURE_PATH}?alias=work&name=Formatted`)).text();
  expect(page).toContain(`<a href="${PHONE}" style="text-decoration:none">`);
  expect(readFileSync(path, 'utf8')).toBe(before);
});

test('T-U7: links in a signature that was typed on the earlier page are joined as well', () => {
  const typed = { text: '+1 555', links: [{ words: '+1', address: PHONE }, { words: '555', address: PHONE }] };
  const signature = asSignature(typed);
  expect(linksIn(signatureHtml(signature, []))).toEqual([PHONE]);
  expect(plainSignature(signature)).toBe('+1 555');
});
