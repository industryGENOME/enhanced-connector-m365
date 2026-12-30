import { afterEach, expect, test, vi } from 'vitest';
import { ATTRIBUTE_NAMES, STYLE_NAMES, TAGS } from '../../src/accounts/clean-signature.js';
import type { SignatureNode } from '../../src/accounts/signature.js';
import { composed } from '../../src/microsoft/mail-body.js';
import { formattedForPerson, formattedNodes, problemWithFormatting } from '../../src/microsoft/markup.js';
import { textWithLinks } from '../../src/microsoft/sharing-links.js';
import { callNewer, FORM_AND_LINK } from '../sample-box.js';
import { callCard, keyOf, textOf } from '../sample-card.js';
import { connectedFiles } from '../sample-files.js';
import { quiet } from '../sample-hostile.js';
import { EMAIL } from '../sample-mail.js';
import { MARKUP, OPENS } from '../sample-markup.js';
import { pathIn } from '../sample-page.js';
import { connectedAnswering, original, ORIGINAL_ID } from '../sample-reply.js';
import { saveSignature, SIGNATURE, type Typed } from '../sample-signature.js';
import { callTool } from '../sample-tools.js';
import { LIBRARY, LINKED, withLinked } from '../sample-ways.js';

afterEach(() => {
  vi.restoreAllMocks();
});

/** What stands inside the first div of an email with this text. */
const sent = (text: string) => composed(text, undefined, text).html.slice(OPENS.length, -'</div></div>'.length);
const p = (words: string) => `<p style="margin:0">${words}</p>`;

test('T-B3: whatever is no markup arrives as the words it is', () => {
  for (const [text, html] of [
    ['<script>x()</script><b>b</b>', '&lt;script&gt;x()&lt;/script&gt;&lt;b&gt;b&lt;/b&gt;'],
    ['<style>*{color:red}</style> &lt;b&gt; &#60;', '&lt;style&gt;*{color:red}&lt;/style&gt; &amp;lt;b&amp;gt; &amp;#60;'],
    ['![p](https://pic.sample.test/p.png)', '![p](https://pic.sample.test/p.png)'],
    ['`code` _x_ __x__ > quote', '`code` _x_ __x__ &gt; quote'],
    ['> quote', '&gt; quote'],
    ['#### four', '#### four'],
    ['#none', '#none'],
    ['-none', '-none'],
    ['---', '---'],
    ['a | b', 'a | b'],
    ['2 * 3 * 4, ** x **, ****x****', '2 * 3 * 4, ** x **, ****x****'],
    ['**open *too', '**open *too'],
    ['*a\\*', '*a*'],
    ['1\\. no list', '1. no list'],
    ['\\\\server\\share \\x', '\\\\server\\share \\x'],
  ] as const) {
    expect(sent(text), text).toBe(p(html));
  }
  // Marks hold on one line only.
  expect(sent('**a\nb** *c\nd*')).toBe(p('**a<br>b** *c<br>d*'));
});

test('T-B3: an address that may not be a link leaves all of it as it was typed, and shows no other link', () => {
  for (const address of [
    'javascript:alert(1)',
    'JavaScript:alert(1)',
    'data:text/html,x',
    'file:///etc/x',
    'tel:+15550100',
    'ftp://x.sample.test',
    '//x.sample.test',
    'https://good.sample.test@evil.sample.test/',
    'https://user:word@evil.sample.test/',
    'https:/good.sample.test@evil.sample.test/',
    'https://@evil.sample.test/',
    'https://sаmple.test/',
    'https://x.sample.test/\u202Eab',
    'https://x.sample.test/a b',
    'https://x.sample.test/"onclick="x',
    "https://x.sample.test/'x",
    'https://x.sample.test/<b>',
    'https://x.sample.test\\@evil.sample.test/',
    'https://',
    '',
  ]) {
    const html = sent(`[words](${address})`);
    expect(html, address).toMatch(/^<p style="margin:0">\[words\]\(.*\)<\/p>$/);
    expect(html, address).not.toContain('<a ');
  }
  // A line break ends it, and words that show nothing are no link.
  expect(sent('[words](mailto:a@sample.test\n)')).toBe(p('[words](mailto:a@sample.test<br>)'));
  expect(sent('[\u200b](https://x.sample.test/)')).not.toContain('<a ');
  // No link inside a link: the inner one is one, and the rest is words.
  expect(sent('[a [b](https://b.sample.test/) c](mailto:c@sample.test)')).toBe(p('[a <a href="https://b.sample.test/">b</a> c](mailto:c@sample.test)'));
  expect(sent('[https://good.sample.test](https://evil.sample.test/)')).toBe(p('<a href="https://evil.sample.test/">https://good.sample.test</a>'));
  expect(sent('**https://x.sample.test/a_(b)**, [w](https://x.sample.test/a_(b))')).toBe(
    p('<strong><a href="https://x.sample.test/a_(b)">https://x.sample.test/a_(b)</a></strong>, <a href="https://x.sample.test/a_(b)">w</a>'),
  );
});

/** Everything that is made of `text`, for the reader and for the person. */
const allNodes = (text: string) => [...formattedNodes(text), ...formattedForPerson(text).parts.map(({ node }) => node)];

test('T-B3: the only elements, attributes and styles are those of the fixed lists, and start on ol', () => {
  const look = (node: SignatureNode): void => {
    if (typeof node === 'string') return;
    const { tag, attributes = {}, style = {}, children = [], picture } = node;
    expect(TAGS).toContain(tag);
    expect(picture).toBeUndefined();
    for (const [name, value] of Object.entries(attributes)) {
      if (tag === 'a' && name === 'href') expect(value).toMatch(/^(?:https?:\/\/|mailto:)/);
      else if (tag === 'ol' && name === 'start') expect(value).toMatch(/^\d+$/);
      else expect(ATTRIBUTE_NAMES).toContain(name);
    }
    for (const name of Object.keys(style)) expect(STYLE_NAMES).toContain(name);
    children.forEach(look);
  };
  allNodes(MARKUP).forEach(look);
});

const NAMES = ['[x](https:∕∕evil.sample.test).pdf', '**bold** _x_.pdf', '# one.pdf', '- a [b](mailto:x@sample.test).pdf'];

test('T-B3: the name of a file that goes as a link is never read as markup, for a sharing link and for a plain one', async () => {
  for (const name of NAMES) {
    const whole = textWithLinks('*x*', [{ name, size: 5, url: 'https://share.sample.test/1' }]);
    expect(composed(whole, undefined, '*x*').html).toBe(
      `${OPENS}<p style="margin:0"><em>x</em></p><div><br>A file to view online, for the people this email was sent to:<br>${name} (5 bytes): <a href="https://share.sample.test/1">https://share.sample.test/1</a></div></div></div>`,
    );
    const mail = await withLinked(LIBRARY, { name });
    const card = await mail.open(await mail.prepare({ body: '*x*', formatted: true, attachments: [{ ...LINKED, as: 'link' }] }));
    expect(card.text()).toContain(`${name} (`);
    await card.press('Send');
    expect(mail.box.sent).toBe(true);
    expect(mail.box.draft?.body.content).toContain(`access:<br>${name} (`);
    expect(mail.box.draft?.body.content).not.toMatch(/<strong|evil\.sample\.test\)?"/);
  }
});

const EARLIER = '1. Buy the sample\n2. Call the office';
const REPEATS = `[our long words](https://site.sample.test/${'long/'.repeat(12)})\n\n${EARLIER}`;
const OURS = `# Title\nSee [our site](https://site.sample.test/?a=1).\n\n- one\n- two\n\n${EARLIER}\n\na | b\n---|---\nc | d`;
/** Ways in which Microsoft could give the HTML back as text. */
const GIVEN: Record<string, (html: string) => string> = {
  'addresses in angle brackets': (html) => html.replace(/<a href="([^"]*)">(.*?)<\/a>/g, '$2<$1>').replace(/<li>/g, '\r\n'),
  'numbers and addresses': (html) => {
    let number: number | undefined;
    return html.replace(/<a href="([^"]*)">(.*?)<\/a>/g, '$2 <$1>').replace(/<(ol|ul|li)[^>]*>/g, (_, tag) => {
      if (tag === 'li') return `\r\n  ${number === undefined ? '*' : `${number++}.`} `;
      number = tag === 'ol' ? 1 : undefined;
      return '\r\n';
    });
  },
  bullets: (html) => html.replace(/<li>/g, '\r\n  \u2022\t'),
  'stars and tabs between cells': (html) => html.replace(/<li>/g, '\r\n*\t').replace(/<\/t[hd]>/g, '\t'),
};
const asText = (html: string) => html.replace(/<style>.*?<\/style>/gs, '').replace(/<(?!https?:)[^>]*>/g, '\r\n').replaceAll('&lt;', '<').replaceAll('&gt;', '>').replaceAll('&amp;', '&');

/** The three answers, formatted or not, where Microsoft gives the draft back like this. */
async function answered(text: string, give: (html: string) => string, formatted = true, message = EARLIER, signature?: Typed) {
  const results: boolean[] = [];
  for (const [tool, more] of [['cec_reply_mail', { all: false }], ['cec_reply_mail', { all: true }], ['cec_forward_mail', { to: ['new@sample.test'] }]] as const) {
    const mail = await connectedAnswering(original({ body: { contentType: 'text', content: message } }), {
      approvalCardEnabled: true,
      tamper: (draft) => (draft.body.content = asText(give(mail.box.draft?.body.content ?? ''))),
    });
    if (signature) await saveSignature(mail.browser, signature);
    const args = { alias: 'work', message_id: ORIGINAL_ID, text, ...(formatted ? { formatted } : {}), ...(signature ? { signature: 'Default' } : {}), ...more };
    const pressed = await callCard(mail.h, mail.token, 'cec_card_press', { key: keyOf(await callCard(mail.h, mail.token, tool, args)), button: 'send' });
    if (!mail.box.sent) expect(textOf(pressed)).toContain('the earlier message differ');
    results.push(mail.box.sent);
  }
  return results;
}
const GO = [true, true, true];
const STAY = [false, false, false];
/** Only our own part, as when Microsoft lost the earlier message. */
const without = (html: string) => html.slice(0, html.indexOf('<hr>'));

test('T-B6: a formatted answer goes out in whatever form Microsoft gives its lists, links and tables back', async () => {
  quiet();
  for (const [form, give] of Object.entries(GIVEN)) {
    expect(await answered(OURS, give), form).toEqual(GO);
    expect(await answered('**x**', give), form).toEqual(GO);
  }
});

test('T-B6: an earlier message that is an address of our own text too is found, with a link of the signature between them as well', async () => {
  quiet();
  const doc = 'https://site.sample.test/doc';
  /** The address after words that are not the address itself, and nothing after the others. */
  const besideWords = (html: string) => html.replace(/<a href="([^"]*)">(.*?)<\/a>/g, (_, address: string, words: string) => (words === address ? words : `${words} <${address}>`));
  const text = `See [our notes](https://site.sample.test/notes) or ${doc} for more.`;
  for (const signature of [undefined, SIGNATURE]) {
    expect(await answered(text, besideWords, true, doc, signature)).toEqual(GO);
    expect(await answered(`See ${doc}`, besideWords, true, doc, signature)).toEqual(GO);
    expect(await answered(text, (html) => besideWords(without(html)), true, doc, signature)).toEqual(STAY);
  }
});

test('T-B6: it does not go when the earlier message is missing, also when our own words repeat all of it', async () => {
  quiet();
  for (const [form, give] of Object.entries(GIVEN)) {
    for (const text of [REPEATS, OURS, '**x**']) expect(await answered(text, (html) => give(without(html))), form).toEqual(STAY);
    // Something else below it is not the earlier message.
    expect(await answered(REPEATS, (html) => give(`${without(html)}<div>other words that are long enough to hide it</div>`)), form).toEqual(STAY);
  }
});

test('T-B6: an answer without formatting is checked as before', async () => {
  quiet();
  expect(await answered('our words', (html) => html, false)).toEqual(GO);
  expect(await answered(EARLIER, (html) => html, false)).toEqual(GO);
  expect(await answered(EARLIER, without, false)).toEqual(STAY);
  expect(await answered('our words', without, false)).toEqual(STAY);
});

const REFUSAL = 'A table in the text has too many columns or rows. At most 10 columns, 100 rows and 1,000 cells in all, and no row longer than the first.';
const row = (columns: number, words = 'zz') => `|${`${words}|`.repeat(columns)}`;
const table = (columns: number, rows: number) => [row(columns), row(columns, '---'), ...Array.from({ length: rows - 1 }, () => row(columns))].join('\n');
const FITS = [table(10, 100), table(1, 100), `${table(10, 50)}\n\n${table(10, 50)}`, `${table(2, 3)}\n|zz|`];
const OVER = [table(11, 2), table(1, 101), `${table(10, 100)}\n\n${table(1, 2)}`, `${table(2, 3)}\n${row(3)}`];

test('T-B7: a table at each limit goes, and one beyond it is refused before any request, card, page or code', async () => {
  for (const text of FITS) expect(problemWithFormatting(true, text)).toBeUndefined();
  const answering = { alias: 'work', message_id: ORIGINAL_ID };
  const card = await connectedFiles({ approvalCardEnabled: true });
  const code = await connectedFiles({ approvalBoxEnabled: false });
  const fits = await callCard(card.h, card.token, 'cec_send_mail', { ...EMAIL, body: FITS[0], formatted: true });
  expect(fits.isError).toBeUndefined();
  card.h.calls.length = 0;
  code.h.calls.length = 0;
  for (const text of OVER) {
    for (const [tool, args] of [
      ['cec_send_mail', { ...EMAIL, body: text }],
      ['cec_reply_mail', { ...answering, text, all: false }],
      ['cec_forward_mail', { ...answering, text, to: ['new@sample.test'] }],
      ['cec_draft_mail', { ...EMAIL, body: text, kind: 'new' }],
      ['cec_draft_mail', { ...answering, text, kind: 'reply' }],
    ] as const) {
      const refused = await callCard(card.h, card.token, tool, { ...args, formatted: true });
      expect([refused.isError, textOf(refused), refused._meta?.['cec/key']]).toEqual([true, `${REFUSAL} Nothing was done.`, undefined]);
      const page = await callNewer(card.h, card.token, tool, { ...args, formatted: true }, { capabilities: {} });
      expect([page.text, pathIn(page)]).toEqual([`${REFUSAL} Nothing was done.`, '/no-link']);
      if (tool === 'cec_draft_mail') continue;
      expect((await callTool(code.h, code.token, tool, { ...args, formatted: true })).text).toBe(`${REFUSAL} Nothing was done.`);
    }
  }
  expect([...card.h.calls, ...code.h.calls]).toEqual([]);
});

test('T-B7: anything but true or false is refused', async () => {
  const { h, token } = await connectedFiles();
  h.calls.length = 0;
  for (const formatted of ['true', 1, null, {}]) {
    const { text, request } = await callNewer(h, token, 'cec_send_mail', { ...EMAIL, formatted }, { capabilities: FORM_AND_LINK });
    expect([text, request]).toEqual(['"formatted" must be true or false. Nothing was done.', undefined]);
  }
  expect(h.calls).toEqual([]);
});

const ODD = [
  ...['*', '**', '* ', '*a ', '*a* ', 'a*', '***a', '**a *b ', '[', ']', '[](', '[a](', '[a](b)', '[a](https://a.test/(', '(', ')', '![', '|', '| ', '|\n', '|-', '|-|\n', '#', '# ', '# a\n'],
  ...[' ', '\t', '\n', '\\', '\\*', '\\[', '- ', '- a\n', '  - a\n', '1. ', '1. a\n', '-', 'http://', 'http://[', 'https://a', 'h', '.', 'https://a.test/. ', '`', '_', '<', '&'],
];

test('T-B7: 20,000 characters of nothing but marks give an answer, and twenty-five times as many take no more than their length', () => {
  // Work that grew with the square of the length would not end here within the time of a test.
  for (const length of [20_000, 500_000]) {
    for (const piece of ODD) {
      const text = piece.repeat(Math.ceil(length / piece.length)).slice(0, length);
      // With words at the end, so that a run of marks does not end with the text.
      for (const each of length === 20_000 ? [text, `${text}x`, `a${text}\nx`] : [`${text}x`]) {
        const started = performance.now();
        if (problemWithFormatting(true, each) === undefined && length === 20_000) expect(composed(each, undefined, each).html).toContain('<div');
        expect(performance.now() - started, JSON.stringify(piece)).toBeLessThan(5000);
      }
    }
    const nested = Array.from({ length: length / 100 }, (_, index) => `${' '.repeat((index * 2) % 90)}- a`).join('\n');
    expect(problemWithFormatting(true, nested)).toBeUndefined();
  }
}, 60_000);

test('T-B7: a list goes three levels deep, and what is deeper stays at the third', () => {
  const list = (inner: string, top = '0 0 0 24pt') => `<ul style="margin:${top};padding:0">${inner}</ul>`;
  expect(sent('- a\n  - b\n    - c\n      - d\n        - e\n- f')).toBe(
    list(`<li>a${list(`<li>b${list('<li>c</li><li>d</li><li>e</li>')}</li>`)}</li><li>f</li>`),
  );
});
