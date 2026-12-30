import { createHash } from 'node:crypto';
import { existsSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test } from 'vitest';
import { connectClaude, linkAccount, listAccounts, openBrowser, writtenState, type Browser } from '../browser.js';
import { get, harness, mcp, ORIGIN, type Harness } from '../helpers.js';
import { newer } from '../sample-box.js';
import { callCard, CARD, connectedCard } from '../sample-card.js';
import { BANNER, FORMATTED, ICON, LOGO, saveFormatted, signaturesOf } from '../sample-formatted.js';
import { connectedMail, EMAIL } from '../sample-mail.js';
import { inPage, jpg, png, pressOnPage, saveSignature, SIGNATURE, SIGNATURE_PATH } from '../sample-signature.js';

const PAGE = `${SIGNATURE_PATH}?alias=work`;
const saved = (h: Harness) => {
  const folder = join(h.stateDir, 'signatures');
  return existsSync(folder) ? readdirSync(folder) : [];
};
const textOfPage = async (browser: Browser, name?: string) =>
  (await browser.get(name === undefined ? PAGE : `${PAGE}&name=${encodeURIComponent(name)}`)).text();
const goesTo = (response: Response) => [response.status, response.headers.get('location')];
const pngFile = (bytes: Uint8Array<ArrayBuffer>) => new File([bytes], 'sample file.png', { type: 'image/png' });
const picture = (bytes: Uint8Array, rest = '') => `<img src="${inPage(bytes)}" ${rest}>`;

test('T-J24: the signed-in person adds, sees, changes, copies and removes signatures, each account with its own', async () => {
  const { h, browser } = await connectedMail();
  expect(await (await browser.get('/accounts')).text()).toContain(`href="${PAGE}"`);
  // With none yet, the page is ready for the first.
  expect(await textOfPage(browser)).toContain('id="box"');

  expect(goesTo(await pressOnPage(browser, 'save', { name: 'Work', html: FORMATTED }))).toEqual([303, `${PAGE}&name=Work&done=saved`]);
  expect(goesTo(await pressOnPage(browser, 'save', { name: 'Event & more', html: '<b>event words</b>' }))[0]).toBe(303);
  const work = await textOfPage(browser, 'Work');
  expect(work).toContain('<i style="color:#0a7d55">Sample role</i>');
  expect(work.match(/<img src="data:image\/(png|jpeg);base64,/g)).toHaveLength(3);
  expect(work).toContain('name="replaces" value="Work"');
  expect(work).toContain('Event &amp; more');
  expect(work).not.toContain('event words');
  // The list alone, until one is opened.
  expect(await textOfPage(browser)).not.toContain('id="box"');
  expect(await textOfPage(browser)).not.toContain('Sample role');

  await pressOnPage(browser, 'save', { name: 'Office', replaces: 'Work', html: 'changed words' });
  expect(await textOfPage(browser, 'Office')).toContain('changed words');
  expect(goesTo(await pressOnPage(browser, 'default', { name: 'Event & more' }))).toEqual([303, `${PAGE}&done=default`]);
  const names = (alias: string) => signaturesOf(h, alias).list().map(({ name, isDefault }) => (isDefault ? `*${name}` : name));
  expect(names('work')).toEqual(['Office', '*Event & more']);
  expect(names('personal')).toEqual([]);

  // A copy is a signature of its own, under a name that is free.
  const copy = (from: string) => pressOnPage(browser, 'copy', { alias: 'personal', from });
  expect(await (await browser.get(`${SIGNATURE_PATH}?alias=personal`)).text()).toContain('value="work:Office"');
  expect((await copy('work:Office')).status).toBe(303);
  expect((await copy('work:Office')).status).toBe(303);
  expect(names('personal')).toEqual(['*Office', 'Office (work)']);
  for (const from of ['work:Gone', 'nothing:Office', 'personal:Office', '']) expect((await copy(from)).status, from).toBe(400);
  await pressOnPage(browser, 'save', { name: 'Office', replaces: 'Office', html: 'newest words' });
  expect(JSON.stringify(signaturesOf(h, 'personal').list())).toContain('changed words');

  // The default goes last, and nothing goes without its name.
  const refused = await pressOnPage(browser, 'remove', { name: 'Event & more' });
  expect(refused.status).toBe(400);
  expect(await refused.text()).toContain('Make another one the default first');
  expect((await pressOnPage(browser, 'remove', { name: 'Gone' })).status).toBe(400);
  expect((await pressOnPage(browser, 'other', { name: 'Office', html: 'x' })).status).toBe(400);
  expect(names('work')).toEqual(['Office', '*Event & more']);
  expect(goesTo(await pressOnPage(browser, 'remove', { name: 'Office' }))).toEqual([303, `${PAGE}&done=removed`]);
  expect((await pressOnPage(browser, 'remove', { name: 'Event & more' })).status).toBe(303);
  expect(names('work')).toEqual([]);
  expect(saved(h)).toHaveLength(1);
});

test('T-J24: a copy takes the pictures along', async () => {
  const { h, browser } = await connectedMail();
  await saveFormatted(h);
  expect((await pressOnPage(browser, 'copy', { alias: 'personal', from: 'work:Formatted' })).status).toBe(303);
  const [from] = signaturesOf(h).list();
  const [to] = signaturesOf(h, 'personal').list();
  expect(to?.content).toEqual(from?.content);
});

test('T-J24: nobody else can: not signed in, Claude, another person, another site, an account not linked', async () => {
  const { h, browser, token } = await connectedMail();
  await saveSignature(browser, SIGNATURE);
  const before = writtenState(h);
  const everyPress = async (from: Browser, headers: Record<string, string> = {}) =>
    Promise.all(
      [
        ['look', { html: 'theirs' }],
        ['save', { name: 'Theirs', html: 'theirs' }],
        ['save', { name: 'Default', replaces: 'Default', html: 'theirs' }],
        ['default', { name: 'Default' }],
        ['copy', { alias: 'personal', from: 'work:Default' }],
        ['remove', { name: 'Default' }],
      ].map(([answer, fields]) => pressOnPage(from, answer as string, fields as Record<string, string>, headers)),
    );

  const stranger = openBrowser(h);
  const claude = { authorization: `Bearer ${token}` };
  const asClaude = await h.app.request(`${ORIGIN}${PAGE}`, { headers: claude });
  // The sign-in can lead back to the page.
  for (const response of [await get(h, PAGE), asClaude]) expect(goesTo(response)).toEqual([303, '/accounts/link?signature=work']);
  for (const response of [...(await everyPress(stranger)), ...(await everyPress(stranger, claude))]) {
    expect(goesTo(response)).toEqual([303, '/accounts/link']);
  }
  for (const response of await everyPress(browser, { 'sec-fetch-site': 'cross-site', origin: 'https://evil.sample.test' })) {
    expect(response.status).toBe(403);
  }
  expect(writtenState(h)).toBe(before);

  // Another person with an account under the same alias sees and changes their own alone.
  h.idToken.oid = '99999999-9999-4999-8999-999999999999';
  const other = openBrowser(h);
  await connectClaude(h, other, 'work');
  delete h.idToken.oid;
  expect(await textOfPage(other, 'Default')).not.toContain('Sample Firm');
  expect((await pressOnPage(other, 'remove', { name: 'Default' })).status).toBe(400);
  expect((await pressOnPage(other, 'save', { name: 'Default', html: 'theirs' })).status).toBe(303);
  expect(await textOfPage(browser, 'Default')).toContain('Sample Firm');

  const unknown = await pressOnPage(browser, 'save', { alias: 'nothing', name: 'x', html: 'x' });
  expect(goesTo(unknown)).toEqual([303, '/accounts']);
  expect((await browser.get(`${SIGNATURE_PATH}?alias=nothing`)).headers.get('location')).toBe('/accounts');
  expect(saved(h)).toHaveLength(2);
});

test('T-J24: no tool of Claude\'s can set a signature or reads what is in one', async () => {
  const { h, browser, token } = await connectedCard();
  await saveSignature(browser, { text: 'zzsecret words', links: [['zzsecret', 'https://zzsecret.sample.test']], logo: png() });
  const before = signaturesOf(h).list();
  const listed = (await (await newer(h, 'tools/list', {}, token, CARD)).json()) as {
    result: { tools: { name: string; inputSchema: { properties?: object } }[] };
  };
  const { tools } = listed.result;
  expect(tools.length).toBeGreaterThan(4);
  expect(tools.map(({ name }) => name).filter((name) => /signature/.test(name))).toEqual([]);
  for (const { name, inputSchema } of tools) {
    // One may be named later, never given. "pictures" are those of the text of one email.
    expect(Object.keys(inputSchema.properties ?? {}).filter((field) => field !== 'pictures' && /html|picture|logo/i.test(field)), name).toEqual([]);
  }
  const box = await mcp(h, 'tools/call', { name: 'cec_send_mail', arguments: EMAIL }, token);
  const said = [
    await listAccounts(h, token),
    JSON.stringify(await callCard(h, token, 'cec_send_mail', EMAIL)),
    JSON.stringify(await callCard(h, token, 'cec_draft_mail', { ...EMAIL, kind: 'new' })),
    JSON.stringify(await box.json()),
  ];
  for (const words of said) expect(words).not.toContain('zzsecret');
  expect(signaturesOf(h).list()).toEqual(before);
});

const NO_SCRIPT = "default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; frame-ancestors 'none'";

test('T-J25: only the signature page runs a script, and only its own', async () => {
  const { browser } = await connectedMail({ approvalBoxEnabled: true });
  await saveSignature(browser, SIGNATURE);
  for (const page of [await textOfPage(browser), await textOfPage(browser, 'Default'), await (await pressOnPage(browser, 'look', { html: '<script>alert(1)</script><p onclick="alert(2)">x</p>' })).text()]) {
    const scripts = [...page.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(([, script = '']) => script);
    expect(scripts).toHaveLength(1);
    expect(page.match(/<script/g)).toHaveLength(1);
    expect(page).not.toMatch(/ on[a-z]+=/);
    const hash = createHash('sha256').update(scripts[0] ?? '').digest('base64');
    expect((await browser.get(PAGE)).headers.get('content-security-policy')).toBe(
      `default-src 'none'; img-src data:; script-src 'sha256-${hash}'; style-src 'unsafe-inline'; base-uri 'none'; frame-ancestors 'none'`,
    );
    // It reaches no address and writes no page code.
    expect(scripts[0]).not.toMatch(/https?:|fetch\(|XMLHttpRequest|WebSocket|sendBeacon|import\(|innerHTML\s*=|outerHTML|insertAdjacent|document\.write|eval\(|createContextualFragment/);
  }
  for (const path of ['/accounts', '/accounts/unlink?alias=work', '/accounts/link', '/health', '/accounts/signature/', '/nothing']) {
    const response = await browser.get(path);
    expect(response.headers.get('content-security-policy'), path).toBe(NO_SCRIPT);
    expect(await response.text(), path).not.toContain('<script');
  }
  const approval = await browser.get('/approvals/sample');
  expect(approval.headers.get('content-security-policy')).not.toContain('script-src');
  expect((await get(await harness(), '/health')).status).toBe(200);
});

test('T-J25: only the signature page takes more than 1 MiB, and never more than 2', async () => {
  const { h, browser, token } = await connectedMail({ approvalBoxEnabled: true });
  const MIB = 1024 * 1024;
  const filled = (size: number) => ({ name: 'Large', html: `words<!--${'x'.repeat(size)}-->` });
  expect((await pressOnPage(browser, 'look', filled(MIB + 1000))).status).toBe(200);
  expect((await pressOnPage(browser, 'save', filled(2 * MIB - 2000))).status).toBe(200);
  const tooLarge = await pressOnPage(browser, 'save', filled(2 * MIB));
  expect(tooLarge.status).toBe(413);
  expect(await tooLarge.text()).toContain('Nothing was saved');
  const large = 'x'.repeat(MIB + 1000);
  for (const path of ['/accounts/read-only', '/accounts/unlink', '/connect/sign-in', '/approvals/sample', '/accounts/signature/', '/token']) {
    expect((await browser.post(path, { large })).status, path).toBe(413);
  }
  expect((await mcp(h, 'tools/call', { name: 'cec_list_accounts', arguments: { large } }, token)).status).toBe(413);
});

test('T-J26: a ninth picture, a sixteenth link, more than 500 KB and a file that is no PNG or JPG are refused', async () => {
  const { h, browser } = await connectedMail();
  const refusedFor = async (html: string, fields: Record<string, string | File> = {}) => {
    const response = await pressOnPage(browser, 'save', { name: 'Sample', html, ...fields });
    const page = await response.text();
    expect(response.status).toBe(400);
    expect(page).toContain('Nothing was saved');
    // What was pasted is not lost.
    expect(page).toContain('kept words');
    return page;
  };
  const kept = '<p>kept words</p>';
  const links = (count: number) => Array.from({ length: count }, (_, i) => `<a href="https://x${i}.sample.test">x</a> `).join('');
  const KB = 1024;
  expect(await refusedFor(kept + picture(png()).repeat(9))).toContain('at most 8 pictures');
  expect(await refusedFor(kept + links(16))).toContain('at most 15 links');
  expect(await refusedFor(kept + picture(png(320, 300 * KB)) + picture(png(320, 200 * KB + 1)))).toContain('larger than 500 KB');
  expect(await refusedFor(`${kept}${'x'.repeat(4001)}`)).toContain('4,000 characters');
  expect((await pressOnPage(browser, 'save', { name: 'Sample', html: ' ' })).status).toBe(400);

  // By what is in the file, whatever it is called.
  const words = (text: string) => new TextEncoder().encode(text);
  const place = '<img src="file:///sample/logo.png" alt="our logo" width="100" data-place="1">';
  for (const bytes of [words('GIF89a and more words'), words('<svg xmlns="http://www.w3.org/2000/svg"></svg>'), png().slice(0, 12), jpg().slice(0, 9), png(0)]) {
    expect(await refusedFor(kept + picture(bytes))).toContain('PNG or JPG');
    expect(await refusedFor(kept + place, { alt1: 'our logo', link1: '', file1: pngFile(bytes) })).toContain('The file for picture 1 is not a PNG or JPG');
  }
  expect(saved(h)).toEqual([]);
  expect((await pressOnPage(browser, 'save', { name: 'Sample', html: picture(png(320, 62 * KB)).repeat(8) + links(15) })).status).toBe(303);
});

test('T-J26: above 150 KB the page warns, on pasting and after saving', async () => {
  const { browser } = await connectedMail();
  const WARNING = 'above 150 KB';
  const look = async (size: number) => (await pressOnPage(browser, 'look', { html: picture(png(320, size)) })).text();
  expect(await look(150 * 1024)).not.toContain(WARNING);
  expect(await look(150 * 1024 + 1)).toContain(WARNING);
  await pressOnPage(browser, 'save', { name: 'Large', html: picture(png(320, 150 * 1024 + 1)) });
  expect(await textOfPage(browser, 'Large')).toContain(WARNING);
});

test('T-J26: no picture is fetched from an address: it is named, with an upload for its place', async () => {
  const { h, browser } = await connectedMail();
  h.calls.length = 0;
  const html = `<p>kept words</p><a href="https://site.sample.test/"><img src="https://pictures.sample.test/logo.png" alt="our logo" width="120"></a><img src="cid:sample">${picture(ICON, 'alt="Phone"')}`;
  const looked = await (await pressOnPage(browser, 'look', { name: 'Work', html })).text();
  expect(looked).toContain('&quot;our logo&quot;, picture 2');
  expect(looked).toContain('name="file1"');
  expect(looked).not.toContain('pictures.sample.test');
  expect(looked).toContain('name="link1" value="https://site.sample.test/"');
  expect(looked).toContain('value="Work"');
  expect((await pressOnPage(browser, 'save', { name: 'Work', html })).status).toBe(400);

  // The page as it was drawn, with a file for the one place and the other taken out.
  const [, box = ''] = /<div id="box"[^>]*>([\s\S]*?)<\/div>\n/.exec(looked) ?? [];
  const typed = { alt1: 'new description', link1: 'https://other.sample.test/', file1: pngFile(LOGO), alt2: '', link2: '', out2: 'on', alt3: 'Phone', link3: '' };
  expect((await pressOnPage(browser, 'save', { name: 'Work', html: box, ...typed })).status).toBe(303);
  const page = await textOfPage(browser, 'Work');
  expect(page).toContain(`<a href="https://other.sample.test/"><img src="${inPage(LOGO)}" width="120" alt="new description"`);
  expect(page.match(/<img src="data:/g)).toHaveLength(2);
  expect(h.calls).toEqual([]);
});

test('J5-1: each picture has its own link and description, also where one link held several things', async () => {
  const { h, browser } = await connectedMail();
  const html = `<a href="https://one.sample.test"><b>Name</b> <span>${picture(LOGO, 'data-place="1" alt="a"')}</span>${picture(BANNER, 'data-place="2" alt="b"')}</a>`;
  const put = async (fields: Record<string, string>, given = html) => {
    const response = await pressOnPage(browser, 'look', { html: given, ...fields });
    const [, box = ''] = /<div id="box"[^>]*>([\s\S]*?)<\/div>\n/.exec(await response.text()) ?? [];
    return box.replace(/ (?:src|style|width|data-place)="[^"]*"/g, '');
  };
  const same = { alt1: 'a', link1: 'https://one.sample.test', alt2: 'b', link2: 'https://one.sample.test' };
  expect(await put(same)).toBe('<a href="https://one.sample.test"><b>Name</b> <span><img alt="a"></span><img alt="b"></a>');
  expect(await put({ ...same, link1: 'https://two.sample.test', alt2: 'x "y"' })).toBe(
    '<a href="https://one.sample.test"><b>Name</b> </a><span><a href="https://two.sample.test"><img alt="a"></a></span><a href="https://one.sample.test"><img alt="x &quot;y&quot;"></a>',
  );
  expect(await put({ ...same, link2: '' })).toBe('<a href="https://one.sample.test"><b>Name</b> <span><img alt="a"></span></a><img alt="b">');
  expect(await put({ alt1: 'a', link1: 'mailto:owner@sample.test' }, picture(LOGO, 'data-place="1" alt="a"'))).toBe('<a href="mailto:owner@sample.test"><img alt="a"></a>');
  // One taken out goes with a link that held it alone.
  expect(await put({ alt1: 'a', link1: 'https://x.sample.test', out1: 'on' }, `x<a href="https://x.sample.test">${picture(LOGO, 'data-place="1"')}</a>`)).toBe('x');

  for (const address of ['javascript:alert(1)', 'data:text/html,x', '//x.sample.test', 'https://x.sample.test/"x']) {
    const refused = await pressOnPage(browser, 'save', { name: 'x', html, ...same, link2: address });
    expect(refused.status, address).toBe(400);
    expect(await refused.text()).toContain('address of picture 2');
  }
  expect(saved(h)).toEqual([]);
});

test('J5-1: a refused link stays in its field, and each one is named', async () => {
  const { h, browser } = await connectedMail();
  const html = picture(LOGO, 'data-place="1" alt="a"') + picture(BANNER, 'data-place="2" alt="b"') + picture(ICON, 'data-place="3" alt="c"');
  const typed = { alt1: 'a', link1: '', out1: 'on', alt2: 'b', link2: 'example.test/b', alt3: 'c', link3: 'example.test/c' };
  for (const answer of ['look', 'save']) {
    const page = await (await pressOnPage(browser, answer, { name: 'Work', html, ...typed })).text();
    expect(page).toMatch(/address of picture 2.*address of picture 3/s);
    // The first was taken out, so each is one further to the front.
    expect(page).toContain('name="link1" value="example.test/b"');
    expect(page).toContain('name="link2" value="example.test/c"');
  }
  expect(saved(h)).toEqual([]);
});

test('J5-1: a picture that has the number of another one is left as it is', async () => {
  const { browser } = await connectedMail();
  const html = picture(LOGO, 'data-place="1" alt="a"') + picture(BANNER, 'data-place="1" alt="b"');
  const page = await (await pressOnPage(browser, 'look', { html, alt1: 'a', link1: '', out1: 'on' })).text();
  expect(page.match(/<img src="data:/g)).toHaveLength(1);
  expect(page).toContain('name="alt1" value="b"');
});

test('J5-1: the name of a copy fits', async () => {
  const { h, browser } = await connectedMail();
  const name = 'n'.repeat(60);
  for (const alias of ['work', 'personal']) await pressOnPage(browser, 'save', { alias, name, html: 'words' });
  expect((await pressOnPage(browser, 'copy', { alias: 'personal', from: `work:${name}` })).status).toBe(303);
  expect(signaturesOf(h, 'personal').list()[1]?.name).toBe(`${name.slice(7)} (work)`);
});

test('J5-1: what was removed is named, on pasting and on saving', async () => {
  const { h, browser } = await connectedMail();
  const html = '<p>words</p><script>alert(1)</script><form><input></form>';
  const looked = await (await pressOnPage(browser, 'look', { name: 'Work', html })).text();
  expect(looked).toMatch(/a script.*a form/s);
  expect(saved(h)).toEqual([]);
  const done = await pressOnPage(browser, 'save', { name: 'Work', html });
  expect(done.status).toBe(200);
  const page = await done.text();
  expect(page).toContain('Saved');
  expect(page).toMatch(/a script.*a form/s);
  expect(page).toContain('name="replaces" value="Work"');
  expect(JSON.stringify(signaturesOf(h).list())).not.toMatch(/alert|form/);
});

test('T-H21: unlinking removes it, and linking again starts without one', async () => {
  const { h, browser } = await connectedMail();
  await saveSignature(browser, { ...SIGNATURE, logo: png() });
  await saveSignature(browser, { alias: 'personal', text: 'kept words' });
  // Signing in again changes nothing about it.
  await linkAccount(h, browser, 'work');
  expect(saved(h)).toHaveLength(2);
  expect(await (await browser.get('/accounts/unlink?alias=work')).text()).toContain('signature');
  await browser.post('/accounts/unlink', { alias: 'work' });
  expect(saved(h)).toHaveLength(1);
  expect(writtenState(h)).not.toContain('Sample Firm');
  await linkAccount(h, browser, 'work');
  expect(await textOfPage(browser, 'Default')).not.toContain('Sample Firm');
  expect(await (await browser.get(`${SIGNATURE_PATH}?alias=personal&name=Default`)).text()).toContain('kept words');
});

test('H3-2: where sending is off there is no signature page', async () => {
  const off = await connectedMail({ sendEnabled: false });
  expect((await off.browser.get(PAGE)).status).toBe(404);
  expect((await pressOnPage(off.browser, 'save', { name: 'x', html: 'x' })).status).toBe(404);
  expect(await (await off.browser.get('/accounts')).text()).not.toMatch(/signature/i);
});
