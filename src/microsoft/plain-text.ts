import { defaultTreeAdapter, parseFragment, type DefaultTreeAdapterTypes } from 'parse5';

export type PageElement = DefaultTreeAdapterTypes.Element;

const BREAKS = ['p', 'div', 'li', 'tr', 'table', 'ul', 'ol', 'blockquote', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6'];
const UNSEEN = ['style', 'script', 'title', 'head', 'template'];

export const attributeOf = ({ attrs }: PageElement, name: string) => attrs.find((each) => each.name === name)?.value;

/** An address on the web as one word without a space or an angle bracket, or undefined for anything else. */
export function webAddress(value: unknown): string | undefined {
  const address = typeof value === 'string' ? URL.parse(value) : null;
  return address && /^https?:$/.test(address.protocol) ? address.href : undefined;
}

interface Options {
  /** What stands for an element and all that is in it. Undefined for one that is read as usual. */
  wordFor?(element: PageElement): string | undefined;
  /** Whether the address of a link comes after its words, where they are not the address itself. */
  withLinks?: boolean;
  /** Whether every empty line between others stays, and the spaces at the start of the first line. Empty lines at either end go. */
  keepsLines?: boolean;
}

/** What a person reads in page code, without any of the code. */
export function plainOf(html: unknown, { wordFor, withLinks = false, keepsLines = false }: Options = {}): string {
  if (typeof html !== 'string') return '';
  const read: string[] = [];
  // What is still to be read, the next one last. Not a function that calls itself: somebody else decides how deep it goes.
  const ahead: (DefaultTreeAdapterTypes.ChildNode | (() => void))[] = parseFragment(html).childNodes.toReversed();
  for (let next = ahead.pop(); next !== undefined; next = ahead.pop()) {
    if (typeof next === 'function') {
      next();
      continue;
    }
    // A line break in the code itself shows as a space.
    if (defaultTreeAdapter.isTextNode(next)) read.push(next.value.replace(/[ \t\r\n]+/g, ' '));
    if (!defaultTreeAdapter.isElementNode(next) || UNSEEN.includes(next.tagName)) continue;
    const word = wordFor?.(next);
    if (word !== undefined) read.push(word);
    else if (next.tagName === 'br') read.push('\n');
    // So that nobody takes a text with a picture alone for an empty one.
    else if (next.tagName === 'img') read.push('[picture]');
    else {
      // A mark of our own, which no text has by now: where one block ends and the next begins there is one new line.
      const edge = BREAKS.includes(next.tagName) ? '\r' : '';
      const written = attributeOf(next, 'href');
      const address = withLinks && next.tagName === 'a' ? webAddress(written) : undefined;
      read.push(edge);
      const start = read.length;
      ahead.push(() => {
        const words = address === undefined ? '' : read.slice(start).join('').trim();
        read.push(address === undefined || [address, written].includes(words) ? edge : ` <${address}>${edge}`);
      });
      for (const child of next.childNodes.toReversed()) ahead.push(child);
    }
  }
  const text = read
    .join('')
    .replace(/ *\r[ \r]*/g, '\n')
    .replace(/ *\n */g, '\n');
  if (keepsLines) return text.replace(/^(?:\s*\n)? */, '').trimEnd();
  return text.replace(/\n{3,}/g, '\n\n').trim();
}
