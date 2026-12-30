import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test } from 'vitest';
import { writtenState } from '../browser.js';
import { connectedMailBox, LONG_BODY, pathOfPage } from '../sample-box.js';
import { callCard, connectedCardFiles, keyOf } from '../sample-card.js';
import { BANNER, FORMATTED, ICON, LOGO, saveFormatted, signaturesOf } from '../sample-formatted.js';
import { connectedMail, EMAIL } from '../sample-mail.js';
import { EARLIER, file, original, ORIGINAL_ID } from '../sample-reply.js';
import { png, saveSignature, SIGNATURE, SIGNATURE_PATH } from '../sample-signature.js';

interface Attached {
  name: string;
  contentType: string;
  contentBytes: string;
  isInline: boolean;
  contentId: string;
}
const base64 = (bytes: Uint8Array) => Buffer.from(bytes).toString('base64');
const PLACES = /<img src="cid:([^"]+)" ([^>]*)>/g;

test('T-J21: a formatted signature comes through in place and size, with all its pictures inside the email', async () => {
  const mail = await connectedCardFiles();
  await saveFormatted(mail.h);
  const card = await mail.open(await mail.prepare());
  await card.press('Send');
  expect(mail.box.sent).toBe(true);
  const content = mail.box.draft?.body.content ?? '';
  const attached = mail.box.draft?.attachments as unknown as Attached[];

  expect(content).toContain('<table cellpadding="0" cellspacing="0" border="0" style="font-family:Roboto,Arial,sans-serif;font-size:14px;color:#1f2937">');
  expect(content).toContain('<td width="200" valign="top" style="padding:0 16px 0 0"><a href="https://site.sample.test/?a=1&amp;b=2"><img src="cid:');
  expect(content).toContain('<b>Sample Owner</b><br><i style="color:#0a7d55">Sample role</i>');
  expect(content).toContain('<a href="mailto:owner@sample.test" style="color:#1d4ed8;text-decoration:none">owner@sample.test</a>');
  expect(content).toContain('<p style="font-size:12px;line-height:16px;color:#6b7280;margin:12px 0 0">Sample small print about confidentiality.</p>');

  // The logo 200 wide, the icon 24 and the banner, twice as wide in its file, 600: each narrower on a phone.
  const places = [...content.matchAll(PLACES)];
  expect(places.map(([, , rest]) => rest)).toEqual([
    'width="200" alt="Sample Firm logo" style="width:200px;max-width:100%;height:auto"',
    'width="24" alt="Phone" style="vertical-align:middle;width:24px;max-width:100%;height:auto"',
    'width="600" alt="Sample event banner" style="width:600px;max-width:100%;height:auto"',
  ]);
  expect(content).toContain(`<a href="https://event.sample.test/">${places[2]?.[0]}</a>`);
  expect(content).not.toMatch(/src="(?!cid:)/);
  expect(content).not.toContain('data:');
  expect(attached.map(({ contentId }) => contentId)).toEqual(places.map(([, id]) => id));
  expect(new Set(places.map(([, id]) => id)).size).toBe(3);
  expect(attached.map(({ contentBytes }) => contentBytes)).toEqual([LOGO, ICON, BANNER].map(base64));
  expect(attached.map(({ name, contentType, isInline }) => [name, contentType, isInline])).toEqual([
    ['picture-1.png', 'image/png', true],
    ['picture-2.jpg', 'image/jpeg', true],
    ['picture-3.png', 'image/png', true],
  ]);
});

test('T-J21: the card and the full page show the same signature, with its pictures in the page and no live link on the card', async () => {
  const mail = await connectedCardFiles();
  await saveFormatted(mail.h);
  const { main, text } = await mail.open(await mail.prepare());
  expect(text()).toContain('Sample small print about confidentiality.');
  expect(text()).not.toMatch(/Files \(/);
  expect(main.all('img').map(({ src, attributes, style }) => [src.split(',')[1], attributes.get('alt'), style.get('width')])).toEqual([
    [base64(LOGO), 'Sample Firm logo', '200px'],
    [base64(ICON), 'Phone', '24px'],
    [base64(BANNER), 'Sample event banner', '600px'],
  ]);
  expect(main.all('a')).toEqual([]);
  expect(main.all('span').find(({ textContent }) => textContent === 'owner@sample.test')?.title).toBe('mailto:owner@sample.test');
  expect(main.all('i')[0]?.style.get('color')).toBe('#0a7d55');
  expect(main.all('p').find(({ textContent }) => textContent.startsWith('Sample small print'))?.style.get('font-size')).toBe('12px');
  expect(main.all('td')[0]?.attributes.get('width')).toBe('200');

  const box = await connectedMailBox();
  await saveFormatted(box.h);
  const page = await (await box.browser.get(pathOfPage(await box.call({ body: LONG_BODY })))).text();
  expect(page).toContain('<i style="color:#0a7d55">Sample role</i>');
  expect(page.match(/<img src="data:image\/(png|jpeg);base64,/g)).toHaveLength(3);
  expect(page).not.toContain('cid:');
});

test('T-J22: the signature an account has today becomes Default and goes out as before, until it is replaced', async () => {
  const { h, browser, confirm } = await connectedMail();
  await saveSignature(browser, { text: 'x' });
  // As the connector wrote it before this release: the one signature, by itself.
  const folder = join(h.stateDir, 'signatures');
  const path = join(folder, readdirSync(folder)[0] ?? '');
  const [words, address] = SIGNATURE.links[0];
  const today = { text: SIGNATURE.text, links: [{ words, address }], logo: { type: 'image/png', width: 200, data: base64(png()) } };
  writeFileSync(path, JSON.stringify(today));

  const { list, save, setDefault } = signaturesOf(h);
  const names = () => list().map(({ name, isDefault }) => [name, isDefault]);
  expect(names()).toEqual([['Default', true]]);
  const sentNow = async () => {
    h.calls.length = 0;
    expect((await confirm()).isError).toBe(false);
    const made = h.calls.find(({ url }) => url.endsWith('/me/messages'));
    return JSON.parse(made?.body ?? '{}') as { body: { content: string }; attachments: Attached[] };
  };
  const expectAsBefore = async () => {
    const { body, attachments } = await sentNow();
    expect(body.content.replace(/cid:[^"]+/, 'cid:')).toBe(
      '<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt"><div>sample body words<br>and a second line</div><br>' +
        '<div>Sample Owner<br><strong>Sample Firm</strong> &amp; more<br>See <a href="https://site.sample.test/?a=1&amp;b=2">our site</a></div>' +
        '<div><img src="cid:" width="200" alt="Logo"></div></div>',
    );
    expect(attachments.map(({ name, contentBytes }) => [name, contentBytes])).toEqual([['logo.png', base64(png())]]);
  };
  await expectAsBefore();
  // Reading it changed nothing on disk, and another signature beside it changes nothing about it.
  expect(JSON.parse(readFileSync(path, 'utf8'))).toEqual(today);
  expect(await save('<b>other words</b>', 'Other')).toEqual({ name: 'Other', removed: [] });
  expect(names()).toEqual([['Default', true], ['Other', false]]);
  await expectAsBefore();
  expect(await (await browser.get(`${SIGNATURE_PATH}?alias=work&name=Default`)).text()).toContain('<strong>Sample Firm</strong> &amp; more');

  await setDefault('Other');
  expect((await sentNow()).body.content).toContain('<br><b>other words</b></div>');
  await save('<b>newest words</b>', 'Other', 'Other');
  expect((await sentNow()).body.content).toContain('newest words');
});

test('T-J22: unlinking removes every signature of the account and of no other', async () => {
  const { h, browser } = await connectedMail();
  const work = signaturesOf(h);
  await work.save('zzfirst words', 'First');
  await work.save('zzsecond words', 'Second');
  await signaturesOf(h, 'personal').save('zzkept words', 'First');
  await browser.post('/accounts/unlink', { alias: 'work' });
  expect(writtenState(h)).not.toMatch(/zzfirst|zzsecond/);
  expect(writtenState(h)).toContain('zzkept');
  // Nor can one be left behind by a change that comes after it.
  expect(await work.save('zzlate words', 'Late')).toHaveProperty('problem');
  expect(writtenState(h)).not.toContain('zzlate');
});

test('J4-2: several signatures with one default, at most 10, each with a name of its own', async () => {
  const { h } = await connectedMail();
  const { list, save, setDefault, remove } = signaturesOf(h);
  const names = () => list().map(({ name, isDefault }) => (isDefault ? `*${name}` : name));
  const problemOf = async (name: string, replaces?: string) => {
    const saved = await save('words', name, replaces);
    return 'problem' in saved ? saved.problem : undefined;
  };
  expect(await problemOf(' Work ')).toBeUndefined();
  expect(await problemOf('Event')).toBeUndefined();
  expect(names()).toEqual(['*Work', 'Event']);
  expect(await problemOf('work')).toContain('already');
  expect(await problemOf('Work', 'Event')).toContain('already');
  expect(await problemOf('None')).toContain('"None"');
  for (const name of ['', '  ', 'x'.repeat(61), 'two\nlines', 'x\u202ey']) expect(await problemOf(name), name).toContain('one line');
  expect(await problemOf('New name', 'Gone')).toContain('no longer');
  expect(await problemOf('Office', 'Work')).toBeUndefined();
  expect(names()).toEqual(['*Office', 'Event']);

  // Another default is never chosen without the person.
  expect(await remove('Office')).toContain('default');
  expect(await setDefault('Gone')).toContain('no longer');
  expect(await setDefault('Event')).toBeUndefined();
  expect(names()).toEqual(['Office', '*Event']);
  expect(await remove('Office')).toBeUndefined();
  expect(names()).toEqual(['*Event']);
  for (let i = 2; i <= 10; i += 1) expect(await problemOf(`Number ${i}`)).toBeUndefined();
  expect(await problemOf('Number 11')).toContain('10');
  expect(await problemOf('Number 10', 'Number 10')).toBeUndefined();
  for (let i = 2; i <= 10; i += 1) await remove(`Number ${i}`);
  expect(await remove('Event')).toBeUndefined();
  expect(names()).toEqual([]);
});

const ANSWERING = { alias: 'work', message_id: ORIGINAL_ID, text: 'our new words' };
for (const [name, args] of [
  ['cec_send_mail', EMAIL],
  ['cec_reply_mail', { ...ANSWERING, all: false }],
  ['cec_reply_mail', { ...ANSWERING, all: true }],
  ['cec_forward_mail', { ...ANSWERING, to: ['new@sample.test'] }],
  ['cec_draft_mail', { ...EMAIL, kind: 'new' }],
  ['cec_draft_mail', { ...ANSWERING, kind: 'reply' }],
  ['cec_draft_mail', { ...ANSWERING, kind: 'reply_all' }],
  ['cec_draft_mail', { ...ANSWERING, kind: 'forward', to: ['new@sample.test'] }],
] as const) {
  const kind = 'kind' in args ? ` ${args.kind}` : 'all' in args && args.all ? ' to all' : '';
  test(`T-J23: ${name}${kind}: one signature, below the new text and above the earlier messages`, async () => {
    // The earlier message holds a picture of the same name as one of ours.
    const message = original({ attachments: [file('picture-1.png', 900, true)] });
    for (const button of name === 'cec_draft_mail' ? [undefined] : ['Send', 'Save as draft']) {
      const mail = await connectedCardFiles({ message });
      const signatures = await saveFormatted(mail.h);
      await signatures.save('another signature', 'Another');
      const isNew = !('message_id' in args);
      // An answer gets one only when it is chosen or named.
      const answer = await callCard(mail.h, mail.token, name, isNew ? args : { ...args, signature: 'Formatted' });
      if (button) await (await mail.open(answer)).press(button);
      expect(mail.box.sent).toBe(button === 'Send');
      const content = mail.box.draft?.body.content ?? '';
      expect(content.match(/Sample small print/g)).toHaveLength(1);
      expect(content).not.toContain('another signature');
      const [words, below] = isNew ? ['sample body words', ''] : ['our new words', `.*${EARLIER}`];
      expect(content).toMatch(new RegExp(`${words}.*Sample Owner.*Sample small print${below}`, 's'));
      if (!isNew) expect(content.match(new RegExp(EARLIER, 'g'))).toHaveLength(1);
      expect(mail.attached().toSorted()).toEqual([...(isNew ? [] : ['picture-1.png']), 'picture-1.png', 'picture-2.jpg', 'picture-3.png']);
    }
  });
}

test('J4-3: a picture shown in another size since the card was drawn stops the send', async () => {
  const { h, prepare, press } = await connectedCardFiles();
  await saveFormatted(h);
  const key = keyOf(await prepare());
  await signaturesOf(h).save(FORMATTED.replace('width="24"', 'width="25"'), 'Formatted', 'Formatted');
  expect(JSON.stringify((await press(key, 'send')).structuredContent)).toContain('no longer exactly');
});
