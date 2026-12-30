import { defaultTreeAdapter, parseFragment, type DefaultTreeAdapterTypes } from 'parse5';
import { quoted } from '../guardrails/shown.js';
import { colorInAttribute, colorOver, isSameColor } from './colors.js';
import { joinedLinks } from './joined-links.js';
import { isLinkAddress, pictureOf, picturesSize, plainSignature, signatureHtml, type Picture, type Signature, type SignatureNode } from './signature.js';

type Element = DefaultTreeAdapterTypes.Element;
type ParentNode = DefaultTreeAdapterTypes.ParentNode;

const MAX_PICTURE_WIDTH = 600;
const MAX_PICTURES = 8;
const MAX_PICTURES_KILOBYTES = 500;
const MANY_KILOBYTES = 150;
const MAX_LINKS = 15;
const MAX_CHARACTERS = 4000;
const MAX_CODE_KILOBYTES = 100;
/** Far more than any real signature has. It also keeps the parser and the walk below from being worn out. */
const MAX_DEPTH = 200;
const MAX_STYLE = 5000;
const MAX_DESCRIPTION = 300;

export interface Cleaned {
  signature: Signature;
  /** What was taken out, each named once, in words for the person. A quoted part is from what was pasted. */
  removed: string[];
  /** The pictures that did not come along as a PNG or JPG. Each still has its place in the signature. */
  missing: string[];
  /** For each picture, the number the signature page gave it, or nothing. Only to be compared, never shown. */
  marks: string[];
}

// What a value may be. Each gives the value to keep, or undefined.
type Check = (value: string) => string | undefined;

const matching =
  (pattern: RegExp): Check =>
  (value) =>
    pattern.test(value) ? value.toLowerCase() : undefined;
const listOf =
  (most: number, one: Check): Check =>
  (value) => {
    const parts = value.split(/ (?![^(]*\))/).map(one);
    return parts.length <= most && parts.every((part) => part !== undefined) ? parts.join(' ') : undefined;
  };
const firstOf =
  (...checks: Check[]): Check =>
  (value) =>
    checks.reduce<string | undefined>((found, check) => found ?? check(value), undefined);

/** One that lets something through was mixed with what is behind it before, in `opaque`. */
const colorOf: Check = (value) => colorOver(value, '#ffffff');
/** The color that the text around it has. */
const SAME_INK = /^(?:inherit|currentcolor)$/i;

const NUMBER = String.raw`(?:\d{1,4}(?:\.\d+)?|\.\d+)`;
/** Never less than nothing: that could draw the signature over the words above it. */
const sizeOf = matching(new RegExp(`^(?:0+(?:\\.0+)?|${NUMBER}(?:px|pt|pc|em|rem|ex|ch|cm|mm|in|%))$`, 'i'));
const sizeOrAuto = firstOf(sizeOf, matching(/^auto$/i));
const fontSize = firstOf(sizeOf, matching(/^(?:x{0,2}-(?:small|large)|small|medium|large|smaller|larger)$/i));
const fontWeight = matching(/^(?:normal|bold|bolder|lighter|[1-9]00)$/i);
const lineHeight = firstOf(sizeOf, matching(new RegExp(`^(?:normal|${NUMBER})$`, 'i')));
const fontFamily: Check = (value) => {
  const names = value.split(',').map((name) => name.trim().replace(/^(["'])(.*)\1$/, '$2').trim());
  if (!names.every((name) => /^[\p{L}\p{N} ._-]{1,60}$/u.test(name))) return undefined;
  return names.map((name) => (/^-?[a-z][\w-]*$/i.test(name) ? name : `'${name}'`)).join(',');
};
const lineStyle = matching(/^(?:none|hidden|solid|dashed|dotted|double|groove|ridge|inset|outset)$/i);
const lineWidth = firstOf(sizeOf, matching(/^(?:thin|medium|thick)$/i));
const lineColor = firstOf(colorOf, matching(/^currentcolor$/i));
const border = listOf(3, firstOf(lineWidth, lineStyle, lineColor));

const sides = (name: (side: string) => string, check: Check) => Object.fromEntries(['top', 'right', 'bottom', 'left'].map((side) => [name(side), check]));

/** Every style there can be, with what its value may be. None of them can hold an address. */
const STYLES: Record<string, Check> = {
  color: firstOf(colorOf, matching(SAME_INK)),
  'background-color': colorOf,
  'font-family': fontFamily,
  'font-size': fontSize,
  'font-weight': fontWeight,
  'font-style': matching(/^(?:normal|italic|oblique)$/i),
  'font-variant': matching(/^(?:normal|small-caps)$/i),
  'text-decoration': listOf(3, matching(/^(?:none|underline|line-through|overline|solid)$/i)),
  'text-align': matching(/^(?:left|right|center|justify|start|end)$/i),
  'text-transform': matching(/^(?:none|uppercase|lowercase|capitalize)$/i),
  'vertical-align': matching(/^(?:top|middle|bottom|baseline|text-top|text-bottom|sub|super)$/i),
  'white-space': matching(/^(?:normal|nowrap)$/i),
  'line-height': lineHeight,
  'letter-spacing': firstOf(sizeOf, matching(/^normal$/i)),
  margin: listOf(4, sizeOrAuto),
  ...sides((side) => `margin-${side}`, sizeOrAuto),
  padding: listOf(4, sizeOf),
  ...sides((side) => `padding-${side}`, sizeOf),
  border,
  ...sides((side) => `border-${side}`, border),
  'border-width': listOf(4, lineWidth),
  'border-style': listOf(4, lineStyle),
  'border-color': listOf(4, lineColor),
  'border-collapse': matching(/^(?:collapse|separate)$/i),
  'border-spacing': listOf(2, sizeOf),
  'border-radius': listOf(4, sizeOf),
  width: sizeOrAuto,
  'max-width': firstOf(sizeOf, matching(/^none$/i)),
  height: sizeOrAuto,
  display: matching(/^(?:block|inline|inline-block|table|table-row|table-cell)$/i),
};
export const STYLE_NAMES = Object.keys(STYLES);

/** A style that is not in the list, or has another value, is not worth a word to the person when it is one of these. */
const CHANGES_NOTHING = /^(?:normal|initial|inherit|unset|revert|auto|none|static|0(?:px|pt|cm|in|em|%)?)$/i;
const PRINTING_OR_MOUSE = /^(?:orphans|widows|cursor|page|page-break-.*|break-.*|tab-stops)$/;

const measure = matching(/^\d{1,4}%?$/);
const align = matching(/^(?:left|right|center|justify)$/i);
const box = { align, bgcolor: colorInAttribute };
const cell = { ...box, width: measure, height: measure, valign: matching(/^(?:top|middle|bottom|baseline)$/i) };
const spanning = { ...cell, colspan: matching(/^\d{1,2}$/), rowspan: matching(/^\d{1,2}$/) };
const small = matching(/^\d{1,2}$/);

/** Every element there can be, with its attributes besides `style`. Links and pictures have their own rules. */
const ELEMENTS: Record<string, Record<string, Check>> = {
  ...Object.fromEntries(
    ['a', 'b', 'blockquote', 'br', 'em', 'i', 'img', 'li', 'ol', 's', 'small', 'span', 'strong', 'sub', 'sup', 'u', 'ul'].map((tag) => [tag, {}]),
  ),
  div: { align },
  p: { align },
  hr: { align, width: measure },
  table: { ...box, width: measure, height: measure, cellpadding: small, cellspacing: small, border: small },
  caption: { align },
  thead: box,
  tbody: box,
  tfoot: box,
  tr: cell,
  td: spanning,
  th: spanning,
  colgroup: { width: measure },
  col: { width: measure },
};
export const TAGS = Object.keys(ELEMENTS);
/** Of all elements, for the approval card. Not the address of a link, which leads nowhere there. */
export const ATTRIBUTE_NAMES = [...new Set(['alt', ...Object.values(ELEMENTS).flatMap((each) => Object.keys(each))])];
/** Those that change how something looks: the person is told when one goes. */
const NAMED_ATTRIBUTES = ['align', 'hspace', 'vspace', 'nowrap'];
const TABLE_PARTS = ['table', 'thead', 'tbody', 'tfoot', 'tr', 'colgroup'];

/** Another element that does the same. */
const RENAMED: Record<string, string> = {
  ...Object.fromEntries(['address', 'article', 'center', 'footer', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'header', 'main', 'section'].map((tag) => [tag, 'div'])),
  font: 'span',
  del: 's',
  strike: 's',
};
const FONT_SIZES = ['10px', '13px', '16px', '18px', '24px', '32px', '48px'];
/** The size of a `font`: 1 to 7, or with a sign so much more or less than 3. */
function sizeOfFont(value: string): string | undefined {
  const [, sign, number] = /^\s*([+-]?)(\d{1,4})/.exec(value) ?? [];
  if (number === undefined) return undefined;
  const size = sign ? 3 + Number(sign + number) : Number(number);
  return FONT_SIZES[Math.min(7, Math.max(1, size)) - 1];
}

const HIDDEN = 'hidden content';
const naming = (name: string, tags: string) => Object.fromEntries(tags.split(' ').map((tag) => [tag, name]));
/** What goes with everything in it, and how it is named. */
const GONE: Record<string, string | undefined> = {
  ...naming('a script', 'script noscript'),
  ...naming('a style sheet', 'style link'),
  ...naming('a form field', 'input button select textarea datalist output'),
  ...naming('a frame, a video or the like', 'iframe frame frameset object embed applet audio video canvas portal'),
  ...naming('a drawing (SVG or the like)', 'svg math'),
  template: HIDDEN,
};
/** Goes without a word: it never shows anything. */
const NEVER_SHOWN = ['base', 'meta', 'title', 'param', 'source', 'track', 'xml'];
/** Only what is in it stays, without a word. */
const ONLY_AROUND = ['o:p', 'wbr', 'nobr'];

/** Outlook's own comments, "[if ...]>" to "<![endif]". The mark alone holds nothing. */
const OUTLOOK_COMMENT = /^\s*(?:<!)?\[(?:if\b|endif\])/i;
const OUTLOOK_MARK = /^\s*(?:<!)?\[(?:if\b[^\]]*|endif)\]>?(?:\s*<!(?:\[endif\])?)?(?:--)?\s*$/i;

/** Characters that show nothing or turn the text around them. The two that join emoji and letters stay. */
const SHOWS_NOTHING = /(?![\u200c\u200d])[\p{Cc}\p{Cf}\u034f\u115f\u1160\u2028\u2029\u3164\uffa0]/gu;

/** What the elements around a text do to it. */
interface Around {
  inLink: boolean;
  ink?: string;
  paper: string;
  isTiny: boolean;
}

/** The styles of one element, each as it was written, the last of a name alone. */
function declarationsOf(style: string): Map<string, string> | undefined {
  if (style.length > MAX_STYLE) return undefined;
  const found = new Map<string, string>();
  const pieces = style.replace(/\/\*[\s\S]*?\*\//g, ' ').match(/(?:[^;"'(]|"[^"]*"|'[^']*'|\([^)]*\)|["'(])+/g) ?? [];
  for (const piece of pieces) {
    if (!piece.trim()) continue;
    const [, name = '', value = ''] = /^\s*([\w-]+)\s*:\s*([^]*?)\s*(?:!\s*important\s*)?$/i.exec(piece) ?? [];
    if (!name) return undefined;
    // Out first, so that it stands where it was written last.
    found.delete(name.toLowerCase());
    found.set(name.toLowerCase(), value.replace(/\s+/g, ' '));
  }
  return found;
}

/** The short form of the font styles, one by one, or undefined where it is written in a way not known here. */
function fontOf(value: string): [string, string][] | undefined {
  const [, words = '', size = '', height, family = ''] = /^((?:[a-z]+ |[1-9]00 )*)([\d.]+[a-z%]+)(?: ?\/ ?([\d.]+[a-z%]*))? (.+)$/i.exec(value) ?? [];
  if (!size) return undefined;
  const list = words.toLowerCase().split(' ').filter((word) => word && word !== 'normal');
  const found = list.map((word): [string, string] => [/^(?:italic|oblique)$/.test(word) ? 'font-style' : word === 'small-caps' ? 'font-variant' : 'font-weight', word]);
  return [...found, ['font-size', size], ...(height ? [['line-height', height] as [string, string]] : []), ['font-family', family]];
}

/** What the short form of the background can say besides a color and a picture. */
const BACKGROUND_WORDS =
  /^(?:none|(?:no-)?repeat|repeat-[xy]|round|space|scroll|fixed|local|top|right|bottom|left|center|auto|cover|contain|(?:border|padding|content)-box|-?[\d.]+(?:[a-z]+|%)?)$/i;

/** The color in the short form of the background, and whether there is nothing in it that is not known. */
function backgroundOf(value: string, behind: string): { color?: string; isKnown: boolean } {
  const parts = value.split(/[ ,/]+(?![^(]*\))/).filter(Boolean);
  const colors = parts.map((part) => colorOver(part, behind));
  const isKnown = parts.length > 0 && parts.every((part, index) => colors[index] !== undefined || BACKGROUND_WORDS.test(part));
  // Without a color it takes away one that was given before.
  return { color: colors.findLast((color) => color !== undefined) ?? (isKnown ? 'transparent' : undefined), isKnown };
}

/** What is behind the words of an element. */
function paperOf(written: ReadonlyMap<string, string>, attribute: string | undefined, behind: string): string {
  let paper = attribute ?? behind;
  for (const [name, value] of written) {
    const color = name === 'background' ? backgroundOf(value, behind).color : name === 'background-color' ? colorOver(value, behind) : undefined;
    if (color !== undefined) paper = color === 'transparent' ? behind : color;
  }
  return paper;
}

/** With each color in it that lets something through mixed with what is behind it. */
const opaque = (value: string, behind: string) =>
  value.replace(/rgba?\([^()]*\)|#[\da-f]{3,8}\b/gi, (color) => colorOver(color, behind) ?? color);

const isZero = (value: string | undefined) => value !== undefined && /^0+(?:\.0+)?(?:[a-z]+|%)?$/i.test(value);

function isHidden(element: Element, styles: ReadonlyMap<string, string>): boolean {
  const is = (name: string, pattern: RegExp) => pattern.test(styles.get(name) ?? '');
  return (
    element.attrs.some(({ name }) => name === 'hidden') ||
    is('display', /^none$/i) ||
    is('visibility', /^(?:hidden|collapse)$/i) ||
    is('mso-hide', /^all$/i) ||
    Number.parseFloat(styles.get('opacity') ?? '1') < 0.05 ||
    (['overflow', 'overflow-x', 'overflow-y'].some((name) => is(name, /^(?:hidden|clip)/i)) &&
      ['width', 'height', 'max-width', 'max-height'].some((name) => isZero(styles.get(name))))
  );
}

/** Too small to be read. */
function isTinySize(size: string): boolean {
  const least: Record<string, number> = { px: 4, pt: 3, pc: 0.25, em: 0.25, rem: 0.25, ex: 0.5, ch: 0.5, '%': 25, cm: 0.1, mm: 1, in: 0.04 };
  const [, number, unit = ''] = /^([\d.]+)(.*)$/.exec(size) ?? [];
  return number !== undefined && (Number(number) === 0 || Number(number) < (least[unit] ?? 0));
}
/** A size that is a part of the size around it. */
const isRelativeSize = (size: string) => /(?:\dem|ex|ch|%|smaller|larger)$/.test(size);

/** A width or height in pixels. Undefined for one that depends on what is around it. */
function pixelsOf(value: string | undefined): number | undefined {
  const [, number, unit = 'px'] = /^([\d.]+)(px|pt|in|cm|mm)?$/i.exec(value?.trim() ?? '') ?? [];
  const each: Record<string, number> = { px: 1, pt: 4 / 3, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 };
  const pixels = Number(number) * (each[unit.toLowerCase()] ?? Number.NaN);
  return Number.isFinite(pixels) ? pixels : undefined;
}

/** A PNG or JPG that stands in the page code itself. The connector never fetches one from an address. */
function pictureIn(source: string) {
  const [, data] = /^\s*data:image\/[\w.+-]+;base64,([\w+/=\s]+)$/i.exec(source) ?? [];
  if (data === undefined) return undefined;
  const bytes = Buffer.from(data, 'base64');
  const picture = pictureOf(bytes);
  return picture && picture.width > 0 && picture.height > 0 ? { ...picture, data: bytes.toString('base64') } : undefined;
}

/** Joined and with single spaces, as a browser reads them, so that another cleaning finds the same. */
function joined(nodes: readonly SignatureNode[]): SignatureNode[] {
  const all: SignatureNode[] = [];
  for (const node of nodes) {
    const last = all.at(-1);
    if (typeof node === 'string' && typeof last === 'string') all[all.length - 1] = (last + node).replace(/ +/g, ' ');
    else all.push(node);
  }
  return all;
}

/** Undefined where the elements are nested too deeply. */
function parsed(html: string): ParentNode | undefined {
  let depth = 0;
  const treeAdapter = {
    ...defaultTreeAdapter,
    onItemPush() {
      depth += 1;
      if (depth > MAX_DEPTH) throw new RangeError('nested too deeply');
    },
    onItemPop() {
      depth -= 1;
    },
  };
  const inside = parseFragment('<div></div>').childNodes[0] as Element;
  try {
    return parseFragment(inside, html, { treeAdapter });
  } catch (error) {
    if (error instanceof RangeError) return undefined;
    throw error;
  }
}

/**
 * Makes a signature of page code that was pasted or edited, out of the fixed lists above and nothing else. It
 * runs when something is pasted and again when it is saved. What it gives is the same after another cleaning.
 */
export function cleaned(html: string): Cleaned {
  const pictures: Picture[] = [];
  const removed = new Set<string>();
  const missing: string[] = [];
  const marks: string[] = [];

  const drop = (name: string): SignatureNode[] => {
    removed.add(name);
    return [];
  };

  function textIn(value: string, { ink, paper, isTiny }: Around): SignatureNode[] {
    const text = value.replace(/[ \t\n\r\f]+/g, ' ');
    const shown = text.replace(SHOWS_NOTHING, '');
    if (shown !== text) removed.add('characters that show nothing');
    if (shown.trim() && (isTiny || isSameColor(ink, paper))) return drop(HIDDEN);
    return shown ? [shown.replace(/ +/g, ' ')] : [];
  }

  /** The styles to keep, by name. `paper` is the ground of the element itself, and `behind` what is around that. */
  function stylesOf(written: ReadonlyMap<string, string>, paper: string, behind: string): Record<string, string> {
    const kept = new Map<string, string>();
    const keep = (name: string, value: string, as = name) => {
      const good = Object.hasOwn(STYLES, name) ? STYLES[name]?.(value) : undefined;
      if (good !== undefined) {
        kept.delete(name);
        kept.set(name, good);
      } else if (as.startsWith('mso-')) {
        removed.add("Outlook's own styles (mso-)");
      } else if (!CHANGES_NOTHING.test(value) && !PRINTING_OR_MOUSE.test(as)) {
        removed.add(as.startsWith('-') ? "a browser's own styles" : `the style ${quoted(as.slice(0, 40))}`);
      }
    };
    for (const [name, value] of written) {
      if (name === 'font') {
        const parts = fontOf(value);
        if (parts) for (const [part, own] of parts) keep(part, own);
        else keep(name, value);
      } else if (name === 'background') {
        const { color, isKnown } = backgroundOf(value, behind);
        if (color !== undefined) keep('background-color', color);
        if (!isKnown && !CHANGES_NOTHING.test(value)) removed.add('the style "background"');
      } else if (name === 'background-color') keep(name, opaque(value, behind));
      else if (name === 'text-decoration-line') keep('text-decoration', value, name);
      else keep(name, opaque(value, paper));
    }
    return Object.fromEntries(kept);
  }

  function attributesOf(tag: string, { attrs }: Element): Record<string, string> {
    const kept: Record<string, string> = {};
    for (const { name, value } of attrs) {
      const check = Object.hasOwn(ELEMENTS[tag] ?? {}, name) ? ELEMENTS[tag]?.[name] : undefined;
      const good = check?.(value.trim().replace(/^(\d+)px$/i, '$1'));
      if (good !== undefined) kept[name] = good;
      else if (NAMED_ATTRIBUTES.includes(name) && (value.trim() ? !CHANGES_NOTHING.test(value.trim()) : name === 'nowrap')) {
        removed.add(`the attribute "${name}"`);
      }
    }
    return kept;
  }

  function pictureAt(source: string, given: Record<string, string | undefined>, styles: Record<string, string>): SignatureNode[] {
    const found = pictureIn(source);
    const ratio = found ? found.height / found.width : undefined;
    const limit = pixelsOf(styles['max-width']);
    const asked = styles.width === 'auto' ? undefined : (pixelsOf(styles.width) ?? pixelsOf(given.width));
    const tall = pixelsOf(styles.height ?? given.height);
    const full = asked ?? (tall !== undefined && ratio !== undefined ? tall / ratio : found?.width) ?? limit;
    // A limit makes it smaller as a whole.
    const share = full ? Math.min(1, (limit ?? full) / full, MAX_PICTURE_WIDTH / full) : 1;
    const wide = full === undefined ? undefined : full * share;
    const high = tall !== undefined ? tall * share : wide !== undefined && ratio !== undefined ? wide * ratio : undefined;
    const known = [wide, high].filter((size) => size !== undefined);
    // Nobody can see it, so it can only be there to tell somebody that the email was opened.
    if (known.length > 0 && (known.includes(0) || known.every((size) => size <= 2))) return drop('a tracking picture');
    marks.push(given.mark ?? '');
    const alt = (given.alt ?? '').replace(/\s+/g, ' ').replace(SHOWS_NOTHING, '').trim().slice(0, MAX_DESCRIPTION);
    if (found) pictures.push({ name: `picture-${pictures.length + 1}.${found.type === 'image/png' ? 'png' : 'jpg'}`, type: found.type, data: found.data });
    else missing.push(alt ? quoted(alt) : `picture ${marks.length}`);
    const [width, height] = [wide, high].map((size) => (size === undefined ? undefined : Math.max(1, Math.round(size))));
    // One that was drawn out on purpose, such as a line made of one dot, keeps the height it was given.
    const isDrawnOut = width !== undefined && height !== undefined && ratio !== undefined && Math.abs(height - Math.max(1, width * ratio)) > 1;
    const own = Object.entries(styles).filter(([name]) => !['width', 'max-width', 'height'].includes(name));
    return [
      {
        tag: 'img',
        attributes: { ...(width ? { width: String(width) } : {}), ...(isDrawnOut ? { height: String(height) } : {}), alt, ...(small(given.border ?? '') ? { border: given.border ?? '' } : {}) },
        // Narrower where the screen is, as on a phone.
        style: { ...Object.fromEntries(own), ...(width ? { width: `${width}px` } : {}), 'max-width': '100%', height: isDrawnOut ? `${height}px` : 'auto' },
        ...(found ? { picture: pictures.length - 1 } : {}),
      },
    ];
  }

  function elementIn(element: Element, around: Around): SignatureNode[] {
    const { tagName: given, attrs } = element;
    const attribute = (name: string) => attrs.find((each) => each.name === name)?.value;
    const gone = Object.hasOwn(GONE, given) ? GONE[given] : undefined;
    if (gone !== undefined) return drop(gone);
    if (NEVER_SHOWN.includes(given)) return [];
    if (attrs.some(({ name }) => name.startsWith('on'))) removed.add('a script');
    if (attribute('background')) removed.add('a background picture');

    const written = declarationsOf(attribute('style') ?? '');
    if (!written) removed.add('a style that cannot be read');
    const declarations = new Map(written);
    if (isHidden(element, declarations)) return drop(HIDDEN);
    const tag = Object.hasOwn(RENAMED, given) ? (RENAMED[given] ?? given) : given;
    // What was said by the element itself, where a style does not say otherwise.
    const usual: [string, string | undefined][] = [
      ...(given === 'font'
        ? ([
            ['color', colorInAttribute(attribute('color') ?? '')],
            ['font-family', fontFamily(attribute('face') ?? '')],
            ['font-size', sizeOfFont(attribute('size') ?? '')],
          ] as [string, string | undefined][])
        : []),
      ...(/^h\d$/.test(given) ? ([['font-weight', 'bold']] as [string, string][]) : []),
      // Outlook says this in its style sheet, which goes.
      ...(/^Mso/.test(attribute('class') ?? '') && given === 'p' ? ([['margin', '0']] as [string, string][]) : []),
    ];
    const attributes: Record<string, string> = { ...(given === 'center' ? { align: 'center' } : {}), ...attributesOf(tag, element) };
    const paper = paperOf(declarations, attributes.bgcolor, around.paper);
    const style = {
      ...(Object.fromEntries(usual.filter(([, value]) => value !== undefined)) as Record<string, string>),
      ...stylesOf(declarations, paper, around.paper),
    };
    if (tag === 'img') {
      const { width, height, alt, border: line } = Object.fromEntries(attrs.map(({ name, value }) => [name, value.trim()]));
      return pictureAt(attribute('src') ?? '', { width, height, alt, border: line, mark: attribute('data-place') }, style);
    }

    const address = (attribute('href') ?? '').trim().replaceAll(' ', '%20');
    const isLink = tag === 'a' && isLinkAddress(address) && !around.inLink;
    if (tag === 'a' && !isLink && address) {
      removed.add(around.inLink ? 'a link inside another link' : `a link that is not https, http, mailto or tel: ${quoted(address.slice(0, 80))}`);
    }
    const size = style['font-size'];
    const inner: Around = {
      inLink: around.inLink || isLink,
      // A link has a color of its own unless it is given another.
      ink: style.color === undefined ? (isLink ? undefined : around.ink) : SAME_INK.test(style.color) ? around.ink : style.color,
      paper,
      isTiny: size === undefined ? around.isTiny : isTinySize(size) || (around.isTiny && isRelativeSize(size)),
    };
    const isKnown = Object.hasOwn(ELEMENTS, tag) && (tag !== 'a' || isLink);
    const children = nodesIn(element, inner).filter((node) => !(typeof node === 'string' && TABLE_PARTS.includes(tag)));
    if (!isKnown) {
      if (given === 'form') removed.add('a form');
      else if (tag !== 'a' && !ONLY_AROUND.includes(given)) removed.add(`the element ${quoted(given.slice(0, 40))}`);
      return children;
    }
    return [
      {
        tag,
        ...(isLink ? { attributes: { href: address, ...attributes } } : Object.keys(attributes).length > 0 ? { attributes } : {}),
        ...(Object.keys(style).length > 0 ? { style } : {}),
        ...(children.length > 0 ? { children } : {}),
      },
    ];
  }

  function nodesIn(parent: ParentNode, around: Around): SignatureNode[] {
    const nodes = parent.childNodes.flatMap((child): SignatureNode[] => {
      if ('value' in child) return textIn(child.value, around);
      if ('tagName' in child) return elementIn(child, around);
      // The two marks are the browser's own, around what was copied.
      if ('data' in child && child.data.trim() && !/^\s*(?:Start|End)Fragment\s*$/.test(child.data) && !OUTLOOK_MARK.test(child.data)) {
        removed.add(OUTLOOK_COMMENT.test(child.data) ? 'a part that only Outlook shows' : HIDDEN);
      }
      return [];
    });
    return joined(nodes);
  }

  const root = parsed(html);
  if (!root) removed.add('everything, because its parts are nested too deeply');
  const nodes = root ? nodesIn(root, { inLink: false, paper: '#ffffff', isTiny: false }) : [];
  return { signature: { nodes: joinedLinks(nodes), pictures }, removed: [...removed], missing, marks };
}

const linksIn = (nodes: readonly SignatureNode[]): number =>
  nodes.reduce((sum, node) => (typeof node === 'string' ? sum : sum + (node.tag === 'a' ? 1 : 0) + linksIn(node.children ?? [])), 0);

/** Why a cleaned signature cannot be saved, in words for the person, or undefined. */
export function problemWithCleaned({ signature, missing }: Cleaned): string | undefined {
  const text = plainSignature(signature);
  if (missing.length > 0) return `The connector does not have these pictures as a PNG or JPG: ${missing.join(', ')}. Choose a file for each, or take it out.`;
  if (!text.trim() && signature.pictures.length === 0) return 'The signature is empty.';
  if ([...text].length > MAX_CHARACTERS) return `The text is longer than ${MAX_CHARACTERS.toLocaleString('en-US')} characters.`;
  if (linksIn(signature.nodes) > MAX_LINKS) return `There can be at most ${MAX_LINKS} links.`;
  if (signature.pictures.length > MAX_PICTURES) return `There can be at most ${MAX_PICTURES} pictures.`;
  if (picturesSize(signature) > MAX_PICTURES_KILOBYTES * 1024) return `The pictures are larger than ${MAX_PICTURES_KILOBYTES} KB together.`;
  if (Buffer.byteLength(signatureHtml(signature, [])) > MAX_CODE_KILOBYTES * 1024) {
    return `The signature is larger than ${MAX_CODE_KILOBYTES} KB without its pictures. Take out some of its formatting.`;
  }
  return undefined;
}

/** What the person is told about a signature that can be saved all the same, or undefined. */
export function warningAbout(signature: Signature): string | undefined {
  const size = picturesSize(signature);
  if (size <= MANY_KILOBYTES * 1024) return undefined;
  return `The pictures are ${Math.ceil(size / 1024)} KB together. They go with every email, and above ${MANY_KILOBYTES} KB that makes each one slow to open. At most ${MAX_PICTURES_KILOBYTES} KB can be saved.`;
}
