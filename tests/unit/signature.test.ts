import { expect, test } from 'vitest';
import { asSignature, signatureHtml } from '../../src/accounts/signature.js';
import type { OutboundCall } from '../helpers.js';
import { connectedMailBox, LONG_BODY, pathOfPage } from '../sample-box.js';
import { connectedMail, EMAIL } from '../sample-mail.js';
import { jpg, png, saveSignature, SIGNATURE, SIGNATURE_PATH } from '../sample-signature.js';

interface Made {
  body: { contentType: string; content: string };
  attachments?: Record<string, unknown>[];
}
const madeIn = (calls: OutboundCall[]) =>
  calls.filter(({ url }) => url.endsWith('/me/messages')).map(({ body }) => JSON.parse(body) as Made);

test('T-H13: the signature goes in the email as safe HTML, its logo inside it and never as a web address', async () => {
  for (const [logo, type, width] of [
    [png(320), 'image/png', 200],
    [jpg(90), 'image/jpeg', 90],
  ] as const) {
    const { h, browser, confirm } = await connectedMail();
    await saveSignature(browser, { ...SIGNATURE, logo });
    const body = 'Hello <b>you</b> & "them"\nsee https://x.sample.test/a?b=1&c=2, or http://y.sample.test/(z).\njavascript:alert(1)';
    expect((await confirm({ body })).isError).toBe(false);
    const [made] = madeIn(h.calls);
    const content = made?.body.content ?? '';
    expect(made?.body.contentType).toBe('HTML');
    expect(content).toContain('Hello &lt;b&gt;you&lt;/b&gt; &amp; &quot;them&quot;<br>see ');
    expect(content).toContain('<a href="https://x.sample.test/a?b=1&amp;c=2">https://x.sample.test/a?b=1&amp;c=2</a>, or ');
    expect(content).toContain('<a href="http://y.sample.test/(z)">http://y.sample.test/(z)</a>.<br>javascript:alert(1)');
    expect(content).toContain('Sample Owner<br><strong>Sample Firm</strong> &amp; more<br>See ');
    expect(content).toContain('<a href="https://site.sample.test/?a=1&amp;b=2">our site</a>');
    const [cid] = /(?<=<img src="cid:)[^"]+/.exec(content) ?? [];
    expect(content).toContain(`width="${width}"`);
    expect(content.match(/<img/g)).toHaveLength(1);
    expect(content).not.toMatch(/src="(?!cid:)/);
    expect(made?.attachments).toEqual([
      {
        '@odata.type': '#microsoft.graph.fileAttachment',
        name: type === 'image/png' ? 'picture-1.png' : 'picture-1.jpg',
        contentType: type,
        contentBytes: Buffer.from(logo).toString('base64'),
        isInline: true,
        contentId: cid,
      },
    ]);
  }
});

test('T-H13: script, form, outside picture and any other link written in a signature come out as harmless text or go', async () => {
  const { h, browser, confirm } = await connectedMail();
  const nasty = [
    '<script>alert(1)</script>',
    '<form action="https://evil.sample.test"><input></form>',
    '<img src="https://evil.sample.test/x.png">',
    '<a href="javascript:alert(1)">x</a>',
    '**<b onclick="x">bold</b>**',
    '</div></body>',
  ].join('\n');
  expect((await saveSignature(browser, { text: nasty, links: [['</div>', 'https://ok.sample.test/&x']] })).status).toBe(303);
  const page = await (await browser.get(`${SIGNATURE_PATH}?alias=work&name=Default`)).text();
  await confirm();
  const [made] = madeIn(h.calls);
  // The page's own form and script are not the signature's.
  const box = page.slice(page.indexOf('id="box"'), page.indexOf('id="preview"')).split('<fieldset')[0] ?? '';
  for (const shown of [box, made?.body.content ?? '']) {
    expect(shown).not.toMatch(/<script|<img|<b |<form action|<a href="javascript|evil\.sample\.test"/);
    expect(shown).toContain('&lt;script&gt;alert(1)&lt;/script&gt;');
    expect(shown).toContain('<strong>&lt;b onclick=&quot;x&quot;&gt;bold&lt;/b&gt;</strong>');
    expect(shown).toContain('<a href="https://ok.sample.test/&amp;x">&lt;/div&gt;</a>');
  }

  for (const address of [
    'javascript:alert(1)',
    ' javascript:alert(1)',
    'JavaScript:alert(1)',
    'data:text/html,x',
    'file:///x',
    'ftp://x.sample.test',
    '//x.sample.test',
    'x.sample.test',
    'https://',
    'https:x',
    'mailto:',
    'java\tscript:alert(1)',
    'https://ok.sample.test/">x',
    "https://ok.sample.test/'x",
  ]) {
    const saved = await saveSignature(browser, { text: 'the words', links: [['words', address]] });
    expect(saved.status, address).toBe(200);
    expect(await saved.text(), address).toContain('a link that is not https, http, mailto or tel');
    await confirm();
    expect(madeIn(h.calls).at(-1)?.body.content, address).toContain('<div>the words</div>');
  }
  for (const address of ['https://x.sample.test', 'HTTP://x.sample.test/a', 'mailto:first.person@sample.test', 'tel:+15550100']) {
    const saved = await saveSignature(browser, { text: 'the words', links: [['words', address]] });
    expect(saved.status, address).toBe(303);
  }
});

test('T-H13: in a signature typed on the earlier page, links and bold meet as typed', () => {
  const look = (text: string, links: [string, string][]) =>
    signatureHtml(asSignature({ text, links: links.map(([words, address]) => ({ words, address })) }), []);
  const [one, two] = ['https://one.sample.test', 'https://two.sample.test'];
  expect(look('go **to our** site', [['our site', one]])).toBe(
    `<div>go <strong>to </strong><a href="${one}"><strong>our</strong> site</a></div>`,
  );
  expect(look('site and site', [['site', one], ['site', two]])).toBe(`<div><a href="${one}">site</a> and <a href="${two}">site</a></div>`);
  // Stars with nothing to make bold stay.
  expect(look('2 ** 3 and **open', [])).toBe('<div>2 ** 3 and **open</div>');
});

test('T-H13: with no signature an email stays plain text, and the box says whether one is added', async () => {
  const { h, browser, call } = await connectedMailBox();
  const plain = await call();
  expect(plain.request?.message).toContain('Signature: none.');
  await call({}, { action: 'accept', state: plain.state });
  await saveSignature(browser, SIGNATURE);
  const signed = await call();
  expect(signed.request?.message).toContain('Signature: added.');
  await call({}, { action: 'accept', state: signed.state });
  expect(madeIn(h.calls).map(({ body }) => body.contentType)).toEqual(['Text', 'HTML']);
  expect(madeIn(h.calls)[0]?.body.content).toBe(EMAIL.body);
  // One saved after the box was shown is not what the person said yes to.
  const { state } = await call();
  await saveSignature(browser, { text: 'another' });
  expect((await call({}, { action: 'accept', state })).isError).toBe(true);
  expect(madeIn(h.calls)).toHaveLength(2);
});

test('T-H13: the full page shows the email as it will look, hidden characters as their number, with pictures of its own only', async () => {
  const { browser, call } = await connectedMailBox();
  await saveSignature(browser, { ...SIGNATURE, logo: png() });
  const asked = await call({ body: `<i>x</i>\u202E https://x.sample.test\n${LONG_BODY}` });
  const response = await browser.get(pathOfPage(asked));
  expect(response.headers.get('content-security-policy')).toBe(
    "default-src 'none'; img-src 'self' data:; style-src 'unsafe-inline'; base-uri 'none'; frame-ancestors 'none'",
  );
  const page = await response.text();
  expect(page).toContain('&lt;i&gt;x&lt;/i&gt;[U+202E] <a href="https://x.sample.test">https://x.sample.test</a><br>first sample line');
  expect(page).toContain('<strong>Sample Firm</strong>');
  expect(page).toMatch(/<img src="data:image\/png;base64,[\w+/=]+"/);
  expect(page).not.toContain('cid:');
});
