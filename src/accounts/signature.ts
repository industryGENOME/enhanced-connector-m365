import type { SignatureOnCard } from '../guardrails/shown.js';
import { joinedLinks } from './joined-links.js';

/**
 * A signature of a linked account: elements from a fixed list, with its pictures beside them. Only the
 * connector makes one, in `cleaned` or `asSignature`, so nothing in it is ever page code that somebody else wrote.
 */
export interface Signature {
  nodes: SignatureNode[];
  pictures: Picture[];
}

/** Text, or one element. */
export type SignatureNode = string | SignatureElement;

export interface SignatureElement {
  tag: string;
  attributes?: Record<string, string>;
  style?: Record<string, string>;
  children?: SignatureNode[];
  /** Of an `img`: which of the pictures stands here. Without it the place still waits for its picture. */
  picture?: number;
}

export interface Picture {
  /** The name it has as a file inside the email. */
  name: string;
  type: 'image/png' | 'image/jpeg';
  /** In base64. */
  data: string;
}

/**
 * A signature as it was typed on the page of the mail build, which an account may still have: text, links for some of its words, and a logo. Everything
 * typed is text: the few tags around it are written here.
 */
export interface TextSignature {
  text: string;
  links: SignatureLink[];
  logo?: Logo;
}

export interface SignatureLink {
  /** Words of the text to turn into a link. */
  words: string;
  address: string;
}

export interface Logo extends Omit<Picture, 'name'> {
  /** In pixels, as it is shown. */
  width: number;
}

/** No space, quote, bracket, backslash or control character, so that an address cannot be anything else. */
const LINK = /^(?:https?:\/\/[^\s<>"'`\\\p{C}]+|(?:mailto|tel):[^\s<>"'`\\\p{C}]+)$/iu;
/** Whether a signature may lead there. */
export const isLinkAddress = (address: string) => LINK.test(address) && URL.canParse(address);

const ESCAPED: Record<string, string> = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' };
export const escapeHtml = (text: string) => text.replace(/[&<>"']/g, (mark) => ESCAPED[mark] ?? '');

/** The text without the stars, and for each character whether it is bold and which link it is in. */
function marked({ text, links }: TextSignature) {
  let plain = '';
  const bold: boolean[] = [];
  text.split(/\*\*(?=\S)([^\n]*?\S)\*\*/).forEach((piece, index) => {
    plain += piece;
    for (let i = 0; i < piece.length; i += 1) bold.push(index % 2 === 1);
  });
  const linkAt: (number | undefined)[] = Array.from({ length: plain.length });
  // The first place where the words are not in a link yet.
  links.forEach(({ words }, link) => {
    let at = plain.indexOf(words);
    while (at >= 0 && linkAt.slice(at, at + words.length).some((other) => other !== undefined)) at = plain.indexOf(words, at + 1);
    if (at >= 0) linkAt.fill(link, at, at + words.length);
  });
  return { plain, bold, linkAt };
}

/** One that was typed, in the form every signature is sent and shown in. */
function fromText(signature: TextSignature): Signature {
  const { plain, bold, linkAt } = marked(signature);
  const { links, logo } = signature;
  const nodes: SignatureNode[] = [];
  let open: { link: number; children: SignatureNode[] } | undefined;
  let start = 0;
  // Piece by piece: each is all bold or not, and all in one link or in none.
  while (start < plain.length) {
    let end = start + 1;
    while (end < plain.length && bold[end] === bold[start] && linkAt[end] === linkAt[start]) end += 1;
    const lines = plain.slice(start, end).split('\n');
    const words = lines.flatMap((line, index): SignatureNode[] => [...(index > 0 ? [{ tag: 'br' }] : []), ...(line ? [line] : [])]);
    const piece = bold[start] ? [{ tag: 'strong', children: words }] : words;
    const link = linkAt[start];
    if (link === undefined) {
      open = undefined;
      nodes.push(...piece);
    } else if (open?.link === link) {
      open.children.push(...piece);
    } else {
      open = { link, children: piece };
      nodes.push({ tag: 'a', attributes: { href: links[link]?.address ?? '' }, children: open.children });
    }
    start = end;
  }
  if (!logo) return { nodes: [{ tag: 'div', children: nodes }], pictures: [] };
  const picture = { tag: 'img', attributes: { width: String(logo.width), alt: 'Logo' }, picture: 0 };
  return {
    nodes: [
      { tag: 'div', children: nodes },
      { tag: 'div', children: [picture] },
    ],
    pictures: [{ name: logo.type === 'image/png' ? 'logo.png' : 'logo.jpg', type: logo.type, data: logo.data }],
  };
}

/** A stored one, with its links joined: one from before that was done on saving need not be saved again. */
export function asSignature(content: Signature | TextSignature): Signature {
  const signature = 'nodes' in content ? content : fromText(content);
  return { ...signature, nodes: joinedLinks(signature.nodes) };
}

const wordsOf = (nodes: readonly SignatureNode[]): string =>
  nodes.map((node) => (typeof node === 'string' ? node : wordsOf(node.children ?? []))).join('');
/** Its text alone. */
export const plainSignature = ({ nodes }: Signature) => wordsOf(nodes);

/** On the card a link leads nowhere: its address is there to be read, and is no address to the card's page. */
export const nodeOnCard = (node: SignatureNode): SignatureNode =>
  typeof node === 'string'
    ? node
    : {
        ...node,
        ...(node.tag === 'a' ? { attributes: { title: node.attributes?.href ?? '' } } : {}),
        ...(node.children ? { children: node.children.map(nodeOnCard) } : {}),
      };

/** The signature for the approval card, which builds it from these elements and takes no HTML. */
export const signatureOnCard = (signature: Signature): SignatureOnCard => ({
  nodes: signature.nodes.map(nodeOnCard),
  pictures: pictureData(signature),
});

const EMPTY = new Set(['br', 'hr', 'img', 'col']);

function htmlOf(node: SignatureNode, sources: readonly string[]): string {
  if (typeof node === 'string') return escapeHtml(node);
  const { tag, attributes = {}, style = {}, children = [], picture } = node;
  const source = picture === undefined ? undefined : sources[picture];
  const styles = Object.entries(style).map(([name, value]) => `${name}:${value}`);
  const all = [
    ...(source === undefined ? [] : [['src', source]]),
    ...Object.entries(attributes),
    ...(styles.length > 0 ? [['style', styles.join(';')]] : []),
  ].map(([name, value]) => ` ${name}="${escapeHtml(value ?? '')}"`);
  return `<${tag}${all.join('')}>${EMPTY.has(tag) ? '' : `${children.map((child) => htmlOf(child, sources)).join('')}</${tag}>`}`;
}

/** Safe HTML of the signature. `sources` says where each picture is: in the email, or in the page itself. */
export const signatureHtml = ({ nodes }: Signature, sources: readonly string[]) => nodes.map((node) => htmlOf(node, sources)).join('');

/** The pictures as part of a page, so that they are loaded from nowhere. */
export const pictureData = ({ pictures }: Signature) => pictures.map(({ type, data }) => `data:${type};base64,${data}`);

/** How large the pictures are together as files, in bytes. */
export const picturesSize = (signature: Signature | undefined) =>
  (signature?.pictures ?? []).reduce((sum, { data }) => sum + Buffer.byteLength(data, 'base64'), 0);

/** The kind and size of a PNG or JPG, by what is in it. Undefined for anything else. */
export function pictureOf(bytes: Buffer): { type: Picture['type']; width: number; height: number } | undefined {
  if (bytes.length >= 24 && bytes.toString('latin1', 0, 16) === '\x89PNG\r\n\x1a\n\0\0\0\rIHDR') {
    return { type: 'image/png', width: bytes.readUInt32BE(16), height: bytes.readUInt32BE(20) };
  }
  if (bytes.length < 4 || bytes.readUInt16BE(0) !== 0xffd8) return undefined;
  // A JPG is a row of parts, each with its length. One of the first says how large the picture is.
  for (let at = 2; at + 9 <= bytes.length && bytes[at] === 0xff; at += 2 + bytes.readUInt16BE(at + 2)) {
    const kind = bytes[at + 1] ?? 0;
    if (kind >= 0xc0 && kind <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(kind)) {
      return { type: 'image/jpeg', width: bytes.readUInt16BE(at + 7), height: bytes.readUInt16BE(at + 5) };
    }
  }
  return undefined;
}
