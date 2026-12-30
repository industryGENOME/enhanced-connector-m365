import { expect, test } from 'vitest';
import { cleaned } from '../../src/accounts/clean-signature.js';
import { asSignature, pictureData, signatureHtml } from '../../src/accounts/signature.js';
import { FORMATTED, signaturesOf } from '../sample-formatted.js';
import { connectedMail } from '../sample-mail.js';
import { inPage, png } from '../sample-signature.js';

/** The cleaned page code, as the page and the email get it, and what the person is told was removed. */
function clean(html: string) {
  const { signature, removed } = cleaned(html);
  return { html: signatureHtml(signature, pictureData(signature)), removed, signature };
}

const PICTURE = inPage(png(100, 100, 40));

/** Each with what must be gone, and what the person must be told. The words "kept words" stay in every one. */
const UNSAFE: [html: string, gone: RegExp, named: RegExp][] = [
  ['<script>alert(1)</script>kept words', /alert|script/i, /script/],
  ['<p onclick="alert(1)">kept words</p>', /onclick|alert/i, /script/],
  ['<noscript>zzz</noscript>kept words', /zzz|noscript/i, /script/],
  ['<style>p{color:red}</style>kept words', /color|<style/i, /style sheet/],
  [
    '<form action="https://evil.sample.test">kept words<input name="zzz"><button>zzz</button><select><option>zzz</select><textarea>zzz</textarea></form>',
    /form|input|zzz|evil/i,
    /form/,
  ],
  ['<iframe src="https://evil.sample.test"></iframe>kept words', /iframe|evil/i, /frame/],
  ['<object data="https://evil.sample.test">zzz</object><embed src="https://evil.sample.test">kept words', /object|embed|evil/i, /frame/],
  ['<svg onload="alert(1)"><a href="javascript:alert(1)">zzz</a></svg>kept words', /svg|alert|zzz/i, /SVG/],
  ['<math><mtext><table><mglyph><style><img src=x onerror=alert(1)></style></table></mtext></math>kept words', /math|alert|style/i, /drawing/],
  ['<template><b>zzz</b></template>kept words', /zzz|template/i, /hidden/],
  ['<!-- zzz -->kept words', /zzz|<!--/i, /hidden/],
  ['<div style="display:none">zzz</div>kept words', /zzz|display/i, /hidden/],
  ['<div style="DISPLAY : none !important">zzz</div>kept words', /zzz|display/i, /hidden/],
  ['<div style="visibility:hidden">zzz</div>kept words', /zzz/i, /hidden/],
  ['<div style="opacity:0">zzz</div>kept words', /zzz/i, /hidden/],
  ['<div style="max-height:0;overflow:hidden">zzz</div>kept words', /zzz/i, /hidden/],
  ['<div style="mso-hide:all">zzz</div>kept words', /zzz/i, /hidden/],
  ['<div hidden>zzz</div>kept words', /zzz|hidden/i, /hidden/],
  ['<span style="font-size:0">zzz</span>kept words', /zzz/i, /hidden/],
  ['<span style="font-size:1px">zzz</span>kept words', /zzz/i, /hidden/],
  ['<span style="color:#FFF">zzz</span>kept words', /zzz/i, /hidden/],
  ['<span style="color:rgba(0,0,0,0)">zzz</span>kept words', /zzz/i, /hidden/],
  ['<div style="background:#123456"><font color="#123456">zzz</font></div>kept words', /zzz/i, /hidden/],
  ['kept\u202e\u200b words', /[\u202e\u200b]/, /characters that show nothing/],
  ['<img src="https://evil.sample.test/zzz.gif" width="1" height="1">kept words', /img|zzz|evil/i, /tracking picture/],
  [`<img src="${inPage(png(1, 100, 1))}">kept words`, /img/i, /tracking picture/],
  [`<img src="${PICTURE}" style="width:0;height:0">kept words`, /img/i, /tracking picture/],
  ['<a href="javascript:alert(1)">kept words</a>', /href|alert/i, /link.*javascript/],
  ['<a href=" java\tscript:alert(1)">kept words</a>', /href|alert/i, /link/],
  ['<a href="&#106;avascript:alert(1)">kept words</a>', /href|alert/i, /link/],
  ['<a href="data:text/html,zzz">kept words</a>', /href|zzz/i, /link/],
  ['<a href="file:///zzz">kept words</a>', /href|zzz/i, /link/],
  ['<a href="//evil.sample.test">kept words</a>', /href|evil/i, /link/],
  ['<p style="position:fixed;top:1px">kept words</p>', /position|top/i, /"position"[^]*"top"/],
  ['<p style="background-image:url(https://evil.sample.test/x)">kept words</p>', /url|evil|image/i, /"background-image"/],
  ['<p style="background:url(https://evil.sample.test/x)">kept words</p>', /url|evil/i, /"background"/],
  ['<table background="https://evil.sample.test/x"><tr><td>kept words</td></tr></table>', /evil|background/i, /background picture/],
  ['<p style="color:expression(alert(1))">kept words</p>', /alert|expression/i, /"color"/],
  ['<p style="font-family:x&quot;&gt;&lt;b&gt;">kept words</p>', /<b>|font-family/i, /"font-family"/],
  ['<p style="margin-top:-900px">kept words</p>', /margin/i, /"margin-top"/],
  ['<p style="mso-fareast-language:EN-US">kept words</p>', /mso/i, /Outlook/],
  ['<blink>kept words</blink>', /blink/i, /"blink"/],
  ['<span style="font-size:0pc">zzz</span>kept words', /zzz/i, /hidden/],
  ['<span style="font-size:0ex">zzz</span><span style="font-size:0ch">zzz</span>kept words', /zzz/i, /hidden/],
  ['<span style="font-size:0"><span style="font-size:1em">zzz</span></span>kept words', /zzz/i, /hidden/],
  ['<span style="color:rgba(0,0,0,.03)">zzz</span>kept words', /zzz/i, /hidden/],
  ['<span style="color:#00000005">zzz</span>kept words', /zzz/i, /hidden/],
  ['<div style="background:none"><span style="color:#fff">zzz</span></div>kept words', /zzz/i, /hidden/],
  ['<div style="color:#fff"><span style="color:inherit">zzz</span></div>kept words', /zzz/i, /hidden/],
  ['<span style="color:snow">zzz</span>kept words', /zzz/i, /hidden/],
  ['<table><tr><td bgcolor="003366"><font color="003366">zzz</font></td></tr></table>kept words', /zzz/i, /hidden/],
  [`<img src="${PICTURE}" align="left" hspace="4" vspace="4">kept words`, /align|hspace|vspace/i, /"align"[^]*"hspace"[^]*"vspace"/],
  ['<table><tr><td nowrap>kept words</td></tr></table>', /nowrap/i, /"nowrap"/],
  ['<!--[if mso]>zzz<![endif]-->kept words', /zzz|mso/i, /only Outlook shows/],
];

test('T-J20: script, form, hidden content, tracking picture, unsafe link and unknown style are gone after cleaning, and each is named', () => {
  for (const [html, gone, named] of UNSAFE) {
    const result = clean(html);
    expect(result.html, html).toContain('kept words');
    expect(result.html, html).not.toMatch(gone);
    expect(result.removed.join('\n'), html).toMatch(named);
    // Cleaned again, as when it is saved, nothing more changes.
    const again = clean(result.html);
    expect(again.html, html).toBe(result.html);
    expect(again.removed, html).toEqual([]);
  }
});

test('T-J20: what reaches the connector without being cleaned first is cleaned when it is saved, and each part is named there too', async () => {
  const { h } = await connectedMail();
  const signatures = signaturesOf(h);
  for (const [index, [html, gone, named]] of UNSAFE.entries()) {
    const saved = await signatures.save(html, 'One', index === 0 ? undefined : 'One');
    expect('removed' in saved ? saved.removed.join('\n') : saved.problem, html).toMatch(named);
    const content = signatures.list()[0]?.content;
    const signature = content && asSignature(content);
    const stored = signature ? signatureHtml(signature, pictureData(signature)) : '';
    expect(stored, html).toContain('kept words');
    expect(stored, html).not.toMatch(gone);
  }
});

test('T-J20: a picture is taken by its content alone, never from an address, and one that is missing is named and stops the saving', async () => {
  const { h } = await connectedMail();
  const gif = `data:image/png;base64,${Buffer.from('GIF89a and more words').toString('base64')}`;
  const svg = 'data:image/svg+xml;base64,PHN2Zz48L3N2Zz4=';
  for (const source of ['https://pictures.sample.test/a.png', 'cid:one', 'file:///a.png', gif, svg, '']) {
    const html = `words <img src="${source}" onerror="alert(1)" width="80" alt="Sample logo">`;
    const { signature, missing, removed } = cleaned(html);
    expect(missing, source).toEqual(['"Sample logo"']);
    expect(removed.join()).toMatch(/script/);
    expect(signature.pictures).toEqual([]);
    // Its place stays, for a file to be chosen for it.
    expect(signatureHtml(signature, [])).toMatch(/<img width="80" alt="Sample logo" style="[^"]*">$/);
    const saved = await signaturesOf(h).save(html);
    expect('problem' in saved && saved.problem, source).toContain('"Sample logo"');
  }
  expect(signaturesOf(h).list()).toEqual([]);
  expect(h.calls).toEqual([]);
});

test('J4-1: what Outlook and a browser add around the words goes without harming them', () => {
  const outlook = clean(
    `<html><head><meta charset=utf-8><style>p.MsoNormal{margin:0cm}</style></head><body lang=EN-US><!--StartFragment-->
<p class=MsoNormal><a name="_MailAutoSig"><b><span style='font-size:10.0pt;font-family:"Segoe UI",sans-serif;mso-fareast-font-family:"Times New Roman";color:#1F497D;mso-no-proof:yes'>Sample
Owner<o:p></o:p></span></b></a></p><p class=MsoNormal style='margin-bottom:6.0pt'><o:p>&nbsp;</o:p></p><!--EndFragment--></body></html>`,
  );
  expect(outlook.html).toContain(
    '<p style="margin:0"><b><span style="font-size:10.0pt;font-family:&#39;Segoe UI&#39;,sans-serif;color:#1f497d">Sample Owner</span></b></p>',
  );
  expect(outlook.html).toContain('<p style="margin:0;margin-bottom:6.0pt">\u00a0</p>');
  expect(outlook.removed).toEqual(['a style sheet', "Outlook's own styles (mso-)"]);

  // Chrome writes out many styles that change nothing.
  const chrome = clean(
    '<span style="font:italic 700 12px/1.4 Roboto, Arial;orphans:2;widows:2;-webkit-text-stroke-width:0px;text-indent:0px;float:none;display:inline !important">words</span>',
  );
  expect(chrome.html).toBe('<span style="font-style:italic;font-weight:700;font-size:12px;line-height:1.4;font-family:Roboto,Arial;display:inline">words</span>');
  expect(chrome.removed).toEqual([]);
  // White words on a dark ground can be read, so they stay.
  expect(clean('<table><tr><td bgcolor="navy"><span style="color:white">words</span></td></tr></table>').html).toContain('words');
});

test('J4-1: a color behind words is found however it is written, so that light words on it stay', () => {
  const words = '<span style="color:#fff">words</span>';
  for (const [around, color] of [
    ['<div style="background:#003366 none repeat scroll 0% 0%">', '#003366'],
    ['<div style="background:none repeat scroll 0 0 / auto rgb(0, 51, 102)">', '#003366'],
    ['<div style="background:darkgreen">', '#006400'],
    ['<div style="background-color:#fff;background:#036">', '#003366'],
  ] as const) {
    const result = clean(`${around}${words}</div>`);
    expect(result.html, around).toBe(`<div style="background-color:${color}"><span style="color:#ffffff">words</span></div>`);
    expect(result.removed, around).toEqual([]);
  }
  // The picture goes and is named, and the color beside it stays.
  const pictured = clean(`<div style="background:#036 url(https://evil.sample.test/x)">${words}</div>`);
  expect(pictured.html).toBe('<div style="background-color:#003366"><span style="color:#ffffff">words</span></div>');
  expect(pictured.removed).toEqual(['the style "background"']);

  const table = clean('<table><tr><td bgcolor="003366"><font color="FFFFFF">words</font></td></tr></table>');
  expect(table.html).toContain('<td bgcolor="#003366"><span style="color:#ffffff">words</span></td>');
  expect(table.removed).toEqual([]);
});

test('J4-1: a color that lets something through is mixed with what is behind it', () => {
  for (const [html, kept] of [
    ['<div style="background:rgba(0,0,0,.05);color:#000">words</div>', '<div style="background-color:#f2f2f2;color:#000000">words</div>'],
    ['<div style="background-color:#0000000d;color:#000">words</div>', '<div style="background-color:#f2f2f2;color:#000000">words</div>'],
    ['<div style="background-color:#0008">words</div>', '<div style="background-color:#777777">words</div>'],
    ['<div style="color:rgb(0 0 0 / 50%)">words</div>', '<div style="color:#808080">words</div>'],
    // White at half strength on black: the ground of the element itself counts, wherever it is written.
    ['<div style="color:#ffffff80;background:#000">words</div>', '<div style="color:#808080;background-color:#000000">words</div>'],
    [
      '<div style="background:#000"><p style="background:rgba(255,255,255,.2);color:#fff;border:1px solid rgba(255,255,255,0.2)">words</p></div>',
      '<div style="background-color:#000000"><p style="background-color:#333333;color:#ffffff;border:1px solid #5c5c5c">words</p></div>',
    ],
  ] as const) {
    const result = clean(html);
    expect(result.html, html).toBe(kept);
    expect(result.removed, html).toEqual([]);
    expect(clean(result.html).html, html).toBe(kept);
  }
});

test('J4-1: a picture keeps the size it is shown at, with its limit and with a height of its own', () => {
  const wide = inPage(png(1200, 400, 600));
  const dot = inPage(png(1, 100, 1));
  for (const [html, width, height] of [
    [`<img src="${wide}" style="max-width:200px">`, 200],
    [`<img src="${wide}" width="600" height="300" style="width:100%;max-width:200px">`, 200],
    [`<img src="${wide}" width="100" style="max-width:200px">`, 100],
    [`<img src="${wide}" width="600" height="200" style="height:auto">`, 600],
    [`<img src="${wide}" width="400" height="100" style="max-width:200px">`, 200, 50],
    [`<img src="${dot}" width="600" height="4">`, 600, 4],
    [`<img src="${dot}" width="1200" height="8">`, 600, 4],
  ] as [string, number, number?][]) {
    const once = clean(html).html;
    const own = height === undefined ? '' : ` height="${height}"`;
    const tall = height === undefined ? 'auto' : `${height}px`;
    expect(once, html).toContain(` width="${width}"${own} alt="" style="width:${width}px;max-width:100%;height:${tall}">`);
    expect(clean(once).html, html).toBe(once);
  }
  // The place of one that did not come along keeps the limit too.
  expect(clean('<img src="cid:one" style="max-width:200px">').html).toContain('width="200"');
});

test('J4-1: the words above a table stay, font sizes are read as a browser reads them, and marks for Outlook are not called hidden', () => {
  const table = clean('<table><caption align="left">Sample <b>caption</b></caption><tr><td>words</td></tr></table>');
  expect(table.html).toBe('<table><caption align="left">Sample <b>caption</b></caption><tbody><tr><td>words</td></tr></tbody></table>');
  expect(table.removed).toEqual([]);

  for (const [size, pixels] of [['+1', 18], ['-1', 13], ['+9', 48], ['-9', 10], ['3', 16], ['1', 10], ['9', 48]] as const) {
    expect(clean(`<font size="${size}">words</font>`).html, size).toBe(`<span style="font-size:${pixels}px">words</span>`);
  }

  const marks = clean('<!--[if !mso]><!-->one<!--<![endif]--> <![if !vml]>two<![endif]> <!--[if gte mso 9]><![endif]-->three');
  expect(marks.html).toBe('one two three');
  expect(marks.removed).toEqual([]);
});

test('J4-1: what was cleaned is the same after another cleaning, also when it is nested deeply or wrongly', () => {
  for (const html of [
    FORMATTED,
    '<a href="https://a.sample.test">one<table><tr><td><a href="https://b.sample.test">two</a></td></tr></table></a>',
    '<p>one<div>two</p>three</div></td></body></html><li>four',
    '<b><i>one</b>two</i>',
    `${'<div>'.repeat(20_000)}deep`,
    '&lt;script&gt;alert(1)&lt;/script&gt; &amp;amp; "x" \'y\'',
  ]) {
    const once = clean(html);
    const twice = clean(once.html);
    expect(twice.html).toBe(once.html);
    expect(twice.signature).toEqual(once.signature);
    expect(twice.removed).toEqual([]);
  }
});

test('J4-1: too much for one signature is refused on saving, with the limit in words', async () => {
  const { h } = await connectedMail();
  const { save, list } = signaturesOf(h);
  // Each to an address of its own: neighbors that lead to the same one count as one link.
  const links = (count: number) => Array.from({ length: count }, (_, i) => `<a href="https://x${i}.sample.test">x</a>`).join('');
  const picture = (size = 100) => `<img src="${inPage(png(100, size, 40))}" alt="p">`;
  for (const [html, why] of [
    [' <p> </p> ', 'empty'],
    ['x'.repeat(4001), '4,000 characters'],
    [links(16), '15 links'],
    [picture().repeat(9), '8 pictures'],
    [picture(250 * 1024) + picture(250 * 1024 + 1), '500 KB'],
    [`x${'<b></b><i></i>'.repeat(10_000)}`, '100 KB'],
  ] as const) {
    const saved = await save(html);
    expect('problem' in saved ? saved.problem : 'saved', why).toContain(why);
  }
  expect(list()).toEqual([]);
  for (const html of ['x'.repeat(4000), links(15), picture().repeat(8), picture(250 * 1024).repeat(2)]) {
    expect(await save(html, 'One', list().length > 0 ? 'One' : undefined)).toEqual({ name: 'One', removed: [] });
  }
});
