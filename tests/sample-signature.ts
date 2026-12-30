import type { Browser } from './browser.js';

export const SIGNATURE_PATH = '/accounts/signature';

/** The start of a real PNG of this width and height, filled up to `size` bytes. */
export function png(width = 320, size = 100, height = 50): Uint8Array<ArrayBuffer> {
  const bytes = new Uint8Array(size);
  bytes.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52]);
  new DataView(bytes.buffer).setUint32(16, width);
  new DataView(bytes.buffer).setUint32(20, height);
  return bytes;
}

/** The start of a real JPG of this width and height: one part to skip, then the one that holds the size. */
export const jpg = (width = 90, height = 50): Uint8Array<ArrayBuffer> =>
  new Uint8Array([
    ...[0xff, 0xd8, 0xff, 0xe0, 0, 4, 1, 1],
    ...[0xff, 0xc0, 0, 11, 8, height >> 8, height & 255, width >> 8, width & 255, 1, 1, 0x11, 0],
    ...[0xff, 0xd9],
  ]);

/** A picture as a browser hands it over: inside the page itself. */
export const inPage = (bytes: Uint8Array) =>
  `data:image/${bytes[0] === 0xff ? 'jpeg' : 'png'};base64,${Buffer.from(bytes).toString('base64')}`;

/** Presses a button on the signature page with these fields, as a browser sends them. */
export async function pressOnPage(
  browser: Browser,
  answer: string,
  fields: Record<string, string | File> = {},
  headers: Record<string, string> = {},
) {
  const form = new FormData();
  for (const [name, value] of Object.entries({ alias: 'work', ...fields, answer })) form.set(name, value);
  return browser.submit(SIGNATURE_PATH, form, headers);
}

export interface Typed {
  alias?: string;
  text?: string;
  links?: readonly (readonly [words: string, address: string])[];
  logo?: Uint8Array<ArrayBuffer>;
}

export const SIGNATURE = {
  text: 'Sample Owner\n**Sample Firm** & more\nSee our site',
  links: [['our site', 'https://site.sample.test/?a=1&b=2']] as const,
};

const escaped = (text: string) =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** The page code of a text with `**bold**`, a link for some of its words, and a logo below it. */
export function typedHtml({ text = '', links = [], logo }: Typed): string {
  let html = escaped(text)
    .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
    .replaceAll('\n', '<br>');
  for (const [words, address] of links) {
    html = html.replace(escaped(words), () => `<a href="${escaped(address)}">${escaped(words)}</a>`);
  }
  return `<div>${html}</div>${logo ? `<div><img src="${inPage(logo)}" style="max-width:200px" alt="Logo"></div>` : ''}`;
}

/** Saves this as the signature "Default" of the account, new or in place of the one there is. */
export async function saveSignature(browser: Browser, typed: Typed = {}, headers: Record<string, string> = {}) {
  const alias = typed.alias ?? 'work';
  const page = await (await browser.get(`${SIGNATURE_PATH}?alias=${alias}&name=Default`)).text();
  const replaces: Record<string, string> = page.includes('name="replaces" value="Default"') ? { replaces: 'Default' } : {};
  return pressOnPage(browser, 'save', { alias, name: 'Default', ...replaces, html: typedHtml(typed) }, headers);
}
