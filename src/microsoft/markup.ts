import { isLinkAddress, plainSignature, type SignatureElement, type SignatureNode } from '../accounts/signature.js';
import { visible } from '../guardrails/shown.js';

/**
 * The simple markup of an email with `formatted` true, read into the elements that a signature is made of.
 * Everything that is not markup stays the words it is. Each character is looked at a fixed number of times,
 * whatever the text: no pattern here can go back over itself.
 */

export const EMAIL_FONT = { 'font-family': 'Calibri,Arial,sans-serif', 'font-size': '11pt' };

const MOST_COLUMNS = 10;
/** Of one table, its first row included. */
const MOST_ROWS = 100;
/** Of all tables together. */
const MOST_CELLS = 1000;
const MOST_LEVELS = 3;
/** Stars on one line that wait for their other side. It keeps the elements from standing inside each other without end. */
const MOST_OPEN = 8;
const SIZES = ['18pt', '15pt', '13pt'];

const TABLE_TOO_LARGE =
  'A table in the text has too many columns or rows. At most 10 columns, 100 rows and 1,000 cells in all, and no row longer than the first.';

const element = (tag: string, children: SignatureNode[], style?: Record<string, string>): SignatureElement => ({ tag, ...(style ? { style } : {}), children });
/** The words in these elements. */
export const wordsOf = (nodes: SignatureNode[]) => plainSignature({ nodes, pictures: [] });

/** Without the spaces and tabs at both ends. Any other character stays, also one that shows nothing. */
function bare(text: string): string {
  let [from, to] = [0, text.length];
  while (from < to && ' \t'.includes(text.charAt(from))) from += 1;
  while (to > from && ' \t'.includes(text.charAt(to - 1))) to -= 1;
  return text.slice(from, to);
}

/** The web address at the start of `piece`: the full stop or bracket after it is not part of it, unless the bracket was opened in it. */
export function addressAtStart(piece: string, alsoAfter = ''): string {
  const after = `.,;:!?'${piece.includes('(') ? '' : ')]}'}${alsoAfter}`;
  let to = piece.length;
  while (to > 0 && after.includes(piece.charAt(to - 1))) to -= 1;
  return piece.slice(0, to);
}

/** Whether the words of a text may lead there: more is refused than for a signature, whose owner put it there. */
const isWordLink = (address: string) =>
  /^(?:https?:\/\/|mailto:)[!-~]+$/i.test(address) && isLinkAddress(address) && !/^https?:\/*[^/?#]*@/i.test(address) && !URL.parse(address)?.username && !URL.parse(address)?.password;

/** What a backslash makes an ordinary character. Not the backslash itself, so that the path of a file stays whole. */
const MARKS = '*#-|[]()';
const isEscape = (text: string, at: number) => text[at] === '\\' && at + 1 < text.length && MARKS.includes(text.charAt(at + 1));

/** For each round bracket that is closed on this line, where. */
function closingOf(line: string): Map<number, number> {
  const closing = new Map<number, number>();
  const open: number[] = [];
  for (let at = 0; at < line.length; at += isEscape(line, at) ? 2 : 1) {
    if (line[at] === '(') open.push(at);
    const from = line[at] === ')' ? open.pop() : undefined;
    if (from !== undefined) closing.set(from, at);
  }
  return closing;
}

/** Where `[words](address)` that starts here has its parts, or undefined. The words have no square bracket in them. */
function linkAt(line: string, at: number, closing: ReadonlyMap<number, number>) {
  let to = at + 1;
  while (to < line.length && line[to] !== ']' && line[to] !== '[') to += isEscape(line, to) ? 2 : 1;
  const end = line[to] === ']' ? closing.get(to + 1) : undefined;
  return end === undefined ? undefined : { words: line.slice(at + 1, to), address: line.slice(to + 2, end), end: end + 1 };
}

/** Stars that wait for their other side, with what came after them. */
interface Open {
  stars: number;
  children: SignatureNode[];
}

function add(to: SignatureNode[], node: SignatureNode): void {
  const last = to.at(-1);
  if (typeof node === 'string' && typeof last === 'string') to[to.length - 1] = last + node;
  else if (node !== '') to.push(node);
}

/** Those that never got their other side are the stars they are. */
function giveUp(open: Open[], from: number): void {
  const target = open[from - 1];
  for (const { stars, children } of open.splice(from)) {
    if (target) for (const node of ['*'.repeat(stars), ...children]) add(target.children, node);
  }
}

/** One run of stars on a line. */
function takeStars(open: Open[], count: number, canOpen: boolean, canClose: boolean): void {
  const now = () => (open.at(-1) as Open).children;
  let left = count;
  while (canClose && left > 0 && left <= 3) {
    const at = open.findLastIndex(({ stars }) => stars > 0 && (stars === left || stars === 3 || left === 3));
    const opened = open[at];
    if (!opened) break;
    giveUp(open, at + 1);
    const used = Math.min(left, opened.stars, 2);
    const node = element(used === 2 ? 'strong' : 'em', opened.children);
    left -= used;
    opened.stars -= used;
    opened.children = [node];
    if (opened.stars > 0) continue;
    open.pop();
    add(now(), node);
  }
  if (left === 0) return;
  if (canOpen && left <= 3 && open.length <= MOST_OPEN) open.push({ stars: left, children: [] });
  else add(now(), '*'.repeat(left));
}

/** Of one line or cell: bold, italics and links. Inside the words of a link there is no other link. */
function inline(line: string, isInLink = false): SignatureNode[] {
  const open: Open[] = [{ stars: 0, children: [] }];
  const closing = isInLink ? new Map<number, number>() : closingOf(line);
  const webAddress = /\bhttps?:\/\/[^\s<>"]+/iy;
  let from = 0;
  /** Everything up to here is words. What comes next, if anything, takes the text up to `next`. */
  const put = (at: number, next: number, node: SignatureNode = '') => {
    const { children } = open.at(-1) as Open;
    add(children, line.slice(from, at));
    add(children, node);
    from = next;
    return next;
  };
  let at = 0;
  while (at < line.length) {
    const mark = line.charAt(at);
    if (isEscape(line, at)) {
      put(at, at + 1);
      at += 2;
    } else if (mark === '*') {
      let end = at;
      while (line[end] === '*') end += 1;
      put(at, end);
      takeStars(open, end - at, /\S/.test(line.charAt(end)), at > 0 && /\S/.test(line.charAt(at - 1)));
      at = end;
    } else if (mark === '[' && !isInLink) {
      const link = linkAt(line, at, closing);
      if (!link) {
        at += 1;
        continue;
      }
      const words = inline(link.words, true);
      // A picture, an address of another kind and words that show nothing stay all of what was typed.
      const isLink = line[at - 1] !== '!' && isWordLink(link.address) && /[\p{L}\p{N}\p{P}\p{S}]/u.test(wordsOf(words));
      at = put(at, link.end, isLink ? { tag: 'a', attributes: { href: link.address }, children: words } : line.slice(at, link.end));
    } else if ((mark === 'h' || mark === 'H') && !isInLink) {
      webAddress.lastIndex = at;
      const address = addressAtStart(webAddress.exec(line)?.[0] ?? '', '*');
      if (!address) at += 1;
      else at = put(at, at + address.length, isWordLink(address) ? { tag: 'a', attributes: { href: address }, children: [address] } : address);
    } else {
      at += 1;
    }
  }
  put(line.length, line.length);
  giveUp(open, 1);
  return (open[0] as Open).children;
}

/** The space above a part that has an empty line before it. */
const marginOf = (isApart: boolean, left = '') => ({ margin: `${isApart ? '11pt 0 0' : left ? '0 0 0' : '0'}${left}` });

const HEADING = /^(#{1,3})[ \t]+(?=[^ \t])/;
const ITEM = /^([ \t]*)(?:[-*]|(\d{1,9})\.)[ \t]+(?=[^ \t])/;
const RULER = /^[ \t|:-]+$/;
const isEmpty = (line: string) => /^[ \t]*$/.test(line);

interface Item {
  /** How many spaces stand before it. A tab counts as four. */
  indent: number;
  /** Undefined in a bulleted list. */
  number?: number;
  text: string;
}
function itemOf(line: string): Item | undefined {
  const found = ITEM.exec(line);
  if (!found) return undefined;
  const [all, before = '', number] = found;
  return { indent: before.replaceAll('\t', '    ').length, number: number === undefined ? undefined : Number(number), text: line.slice(all.length) };
}

/** A part of the text, and the line after it. */
interface Part {
  node: SignatureElement;
  next: number;
}

/** The list that starts on this line, with the lists inside it. */
function listAt(lines: readonly string[], start: number, isApart: boolean): Part | undefined {
  const levels: { indent: number; list: SignatureElement; item: SignatureElement }[] = [];
  let whole: SignatureElement | undefined;
  let next = start;
  for (;;) {
    let at = next;
    // An empty line between two items does not end the list.
    while (whole && at < lines.length && isEmpty(lines[at] ?? '')) at += 1;
    const found = itemOf(lines[at] ?? '');
    if (!found) break;
    const { indent, number, text } = found;
    while (levels.length > 1 && indent < (levels.at(-2)?.indent ?? 0) + 2) levels.pop();
    const tag = number === undefined ? 'ul' : 'ol';
    const item = element('li', inline(text));
    const level = levels.at(-1);
    const isInside = level !== undefined && indent >= level.indent + 2 && levels.length < MOST_LEVELS;
    if (level && !isInside && level.list.tag === tag) {
      level.list.children?.push(item);
      Object.assign(level, { indent, item });
    } else {
      const above = isInside ? level : levels.at(-2);
      // Of another kind, and inside no item: a list of its own.
      if (whole && !above) break;
      if (!isInside) levels.pop();
      const list: SignatureElement = {
        tag,
        ...(number === undefined || number === 1 ? {} : { attributes: { start: String(number) } }),
        style: { ...marginOf(isApart && !whole, ' 24pt'), padding: '0' },
        children: [item],
      };
      above?.item.children?.push(list);
      whole ??= list;
      levels.push({ indent, list, item });
    }
    next = at + 1;
  }
  return whole && { node: whole, next };
}

/** The cells of a line, or undefined where it has no bar. A bar with a backslash before it is no end of a cell. */
function cellsOf(line: string): string[] | undefined {
  const row = bare(line);
  const cells: string[] = [];
  let from = 0;
  let hasBar = false;
  for (let at = 0; at < row.length; at += isEscape(row, at) ? 2 : 1) {
    if (row[at] !== '|') continue;
    hasBar = true;
    if (at > 0) cells.push(bare(row.slice(from, at)));
    from = at + 1;
  }
  if (!hasBar) return undefined;
  return from < row.length ? [...cells, bare(row.slice(from))] : cells;
}

/** A picture between the lines, by its place in the list of them. */
export interface PictureInText {
  /** In pixels, by its own content. */
  readonly width: number;
  readonly height: number;
  /** For people who cannot see it. It goes with the email. */
  readonly description: string;
  /** What only the person is told of it. */
  readonly caption: string;
}

const MOST_WIDE = 600;
/** The picture that stands on this line, from 1. */
const placeOn = (line: string) => Number(/^\[picture ([1-9]\d?)\]$/.exec(bare(line))?.[1] ?? 0);

/** What is wrong with the places of this many pictures, or undefined. Each stands once, on a line of its own. */
export function problemWithPlaces(text: string, count: number): string | undefined {
  const places = text.split(/\r\n?|\n/).map(placeOn).filter((number) => number > 0);
  const named = text.match(/\[picture \d+\]/g)?.length;
  if (named === count && places.length === count && new Set(places).size === count && places.every((number) => number <= count)) return undefined;
  return 'Each picture must stand once in the text, on a line of its own: [picture 1], [picture 2] and so on.';
}

/** At its own width, but at most 600, with its height in proportion. On a narrow screen it gets smaller. */
function pictureOn(line: string, pictures: readonly PictureInText[], isApart: boolean): SignatureElement | undefined {
  const index = placeOn(line) - 1;
  const picture = pictures[index];
  if (!picture) return undefined;
  const width = Math.min(picture.width, MOST_WIDE);
  const height = Math.max(1, Math.round((picture.height * width) / picture.width));
  const image: SignatureElement = {
    tag: 'img',
    attributes: { width: String(width), height: String(height), alt: picture.description },
    style: { 'max-width': '100%', height: 'auto' },
    picture: index,
  };
  return element('p', [image], marginOf(isApart));
}

/** The same nodes with words in the place of each picture. */
export const withWordsFor = (nodes: readonly SignatureElement[], say: (index: number) => string): SignatureElement[] =>
  nodes.map((node) => {
    const [first] = node.children ?? [];
    return typeof first === 'object' && first.picture !== undefined ? { ...node, children: [say(first.picture)] } : node;
  });

class TooLarge extends Error {}

/** The table that starts on this line, and how many cells it has. */
function tableAt(lines: readonly string[], start: number, isApart: boolean): (Part & { cells: number }) | undefined {
  const ruler = lines[start + 1] ?? '';
  const first = RULER.test(ruler) ? cellsOf(lines[start] ?? '') : undefined;
  const marks = first && cellsOf(ruler);
  if (!first?.length || marks?.length !== first.length || !marks.every((mark) => /^:?-+:?$/.test(mark))) return undefined;
  const columns = first.length;
  const rows = [first];
  let next = start + 2;
  for (let row = cellsOf(lines[next] ?? ''); row; row = cellsOf(lines[next] ?? '')) {
    rows.push(row);
    next += 1;
    if (rows.length > MOST_ROWS) throw new TooLarge();
  }
  if (columns > MOST_COLUMNS || rows.some((row) => row.length > columns)) throw new TooLarge();
  const styles = marks.map((mark) => ({
    border: '1px solid #bfbfbf',
    padding: '3pt 6pt',
    'text-align': !mark.endsWith(':') ? 'left' : mark.startsWith(':') ? 'center' : 'right',
  }));
  const drawn = rows.map((row, index) => element('tr', styles.map((style, column) => element(index === 0 ? 'th' : 'td', inline(row[column] ?? ''), style))));
  const table = element('table', [element('tbody', drawn)], { 'border-collapse': 'collapse', ...EMAIL_FONT });
  return { node: element('div', [table], marginOf(isApart)), next, cells: columns * rows.length };
}

/** The headings, paragraphs, lists and tables of the text, one after the other. Throws where a table is over a limit. */
function read(text: string, pictures: readonly PictureInText[] = []): SignatureElement[] {
  const lines = text.split(/\r\n?|\n/);
  const parts: SignatureElement[] = [];
  let cells = 0;
  let isApart = false;
  /** The paragraph that the next line goes on with. */
  let paragraph: SignatureElement | undefined;
  let at = 0;
  while (at < lines.length) {
    const line = lines[at] ?? '';
    if (isEmpty(line)) {
      isApart = parts.length > 0;
      paragraph = undefined;
      at += 1;
      continue;
    }
    const picture = pictureOn(line, pictures, isApart);
    if (picture) {
      parts.push(picture);
      paragraph = undefined;
      isApart = false;
      at += 1;
      continue;
    }
    const table = tableAt(lines, at, isApart);
    cells += table?.cells ?? 0;
    if (cells > MOST_CELLS) throw new TooLarge();
    const part = table ?? listAt(lines, at, isApart);
    const heading = HEADING.exec(line);
    if (part) {
      parts.push(part.node);
      at = part.next;
    } else {
      at += 1;
      if (heading) {
        const size = SIZES[(heading[1]?.length ?? 1) - 1] ?? '';
        parts.push(element('p', [element('strong', inline(line.slice(heading[0].length)))], { ...marginOf(isApart), 'font-size': size }));
      } else {
        // "1\. " is how a line starts with a number that is no list.
        const words = inline(line.replace(/^([ \t]*\d{1,9})\\(?=\.(?:[ \t]|$))/, '$1'));
        if (paragraph) {
          paragraph.children?.push({ tag: 'br' }, ...words);
        } else {
          paragraph = element('p', words, marginOf(isApart));
          parts.push(paragraph);
        }
        isApart = false;
        continue;
      }
    }
    paragraph = undefined;
    isApart = false;
  }
  return parts;
}

/** The text of an email as elements. It was looked at by `problemWithFormatting` before. */
export const formattedNodes = (text: string, pictures?: readonly PictureInText[]): SignatureElement[] => read(text, pictures);

/** What is wrong with asking for formatting of this text, or undefined. Never repeats any of it. */
export function problemWithFormatting(formatted: unknown, text: string): string | undefined {
  if (formatted !== undefined && typeof formatted !== 'boolean') return '"formatted" must be true or false.';
  if (!formatted) return undefined;
  try {
    read(text);
    return undefined;
  } catch (error) {
    if (error instanceof TooLarge) return TABLE_TOO_LARGE;
    throw error;
  }
}

/** Only the person sees it, so it is no part of what is sent. */
const BESIDE = { 'font-size': '9pt', 'font-weight': 'normal', 'font-style': 'normal', color: '#59636e' };
export const ADDRESSES_ARE_FOR_YOU = 'The addresses in brackets are shown to you only. They are not part of the email.';

/** Whether these words lead somewhere that they do not say themselves. */
const hidesAddress = ({ tag, attributes, children = [] }: SignatureElement) => tag === 'a' && wordsOf(children) !== attributes?.href;

/** The same for the person: after each link whose words are not its address stands the whole address, and below each picture what it is. */
const withAddresses = (nodes: readonly SignatureNode[], pictures: readonly PictureInText[]): SignatureNode[] =>
  nodes.flatMap((node) => {
    if (typeof node === 'string') return [node];
    const picture = node.picture === undefined ? undefined : pictures[node.picture];
    if (picture) {
      const { description, caption } = picture;
      return [{ ...node, attributes: { ...node.attributes, alt: visible(description) } }, { tag: 'br' }, element('span', [caption], BESIDE)];
    }
    if (!node.children) return [node];
    if (hidesAddress(node)) return [node, ' ', element('span', [`(${node.attributes?.href ?? ''})`], BESIDE)];
    return [{ ...node, children: withAddresses(node.children, pictures) }];
  });

const count = (nodes: readonly SignatureNode[], is: (node: SignatureElement) => boolean): number =>
  nodes.reduce((sum, node) => (typeof node === 'string' ? sum : sum + (is(node) ? 1 : 0) + count(node.children ?? [], is)), 0);

/** One heading, paragraph, list or table as the person sees it, and how long it is without what only the person sees. */
export interface FormattedPart {
  node: SignatureNode;
  characters: number;
  lines: number;
}

/** The text as the person sees it, and what must be said of it, if anything. */
export function formattedForPerson(text: string, pictures: readonly PictureInText[] = []): { parts: FormattedPart[]; note?: string } {
  const nodes = formattedNodes(text, pictures);
  const parts = nodes.flatMap((node) =>
    withAddresses([node], pictures).map((shown) => ({
      node: shown,
      characters: [...wordsOf([node])].length,
      lines: node.tag === 'p' ? 1 + count([node], ({ tag }) => tag === 'br') : count([node], ({ tag }) => tag === 'li' || tag === 'tr'),
    })),
  );
  const notes = [
    ...(pictures.length > 0 ? [`Pictures (${pictures.length}), shown in their places.`] : []),
    ...(count(nodes, hidesAddress) > 0 ? [ADDRESSES_ARE_FOR_YOU] : []),
  ];
  return { parts, ...(notes.length > 0 ? { note: notes.join(' ') } : {}) };
}

/**
 * The words in each form in which Microsoft may give them back as text: with or without the numbers of lists, and the
 * addresses after the words of no link, of those that do not say it themselves, or of all. Which it does is not documented.
 */
export const formsAsGiven = (nodes: readonly SignatureNode[]): string[] =>
  [false, true].flatMap((numbers) => (['none', 'hidden', 'all'] as const).map((addresses) => wordsAsGiven(nodes, { numbers, addresses })));

function wordsAsGiven(nodes: readonly SignatureNode[], has: { numbers: boolean; addresses: 'none' | 'hidden' | 'all' }, first?: number): string {
  return nodes
    .map((node, index) => {
      if (typeof node === 'string') return node;
      const { tag, attributes, children = [] } = node;
      const words = wordsAsGiven(children, has, tag === 'ol' ? Number(attributes?.start ?? 1) : undefined);
      if (tag === 'li' && has.numbers && first !== undefined) return `${first + index}. ${words}`;
      const hasAddress = tag === 'a' && (has.addresses === 'all' || (has.addresses === 'hidden' && hidesAddress(node)));
      return hasAddress ? `${words} <${attributes?.href ?? ''}>` : words;
    })
    .join(' ');
}
