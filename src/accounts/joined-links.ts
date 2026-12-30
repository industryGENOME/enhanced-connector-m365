import type { SignatureElement, SignatureNode } from './signature.js';

/** Elements that look the same inside a link as around it. */
const AROUND = ['span', 'b', 'strong', 'i', 'em', 'small'];
const SAME_INK = /^(?:inherit|currentcolor)$/i;

/** A link, or an element that holds nothing but one, as a part of a longer link. */
interface Piece {
  address: string;
  /** What takes its place inside the longer link. */
  node: SignatureElement;
  /** Where its color comes from: the usual one of links, the text around it, or one of its own. */
  ink: 'link' | 'around' | 'own';
}

function pieceOf(node: SignatureNode | undefined): Piece | undefined {
  if (node === undefined || typeof node === 'string') return undefined;
  const { tag, attributes, style = {}, children = [] } = node;
  const { color } = style;
  if (tag === 'a') {
    return {
      address: attributes?.href ?? '',
      // The line below it is its own, so that it keeps its color and a space between two pieces gets none.
      node: { tag: 'span', style: { 'text-decoration': 'underline', ...style }, children },
      ink: color === undefined ? 'link' : SAME_INK.test(color) ? 'around' : 'own',
    };
  }
  if (!AROUND.includes(tag) || children.length !== 1 || 'text-decoration' in style) return undefined;
  const inner = pieceOf(children[0]);
  // The usual color of links would turn into this one.
  if (!inner || (color !== undefined && inner.ink === 'link')) return undefined;
  const hasInk = color !== undefined && !SAME_INK.test(color);
  return { ...inner, node: { ...node, children: [inner.node] }, ink: inner.ink === 'around' && hasInk ? 'own' : inner.ink };
}

const isSpace = (node: SignatureNode): boolean =>
  typeof node === 'string' ? node.trim() === '' : AROUND.includes(node.tag) && !('text-decoration' in (node.style ?? {})) && (node.children ?? []).every(isSpace);

/**
 * With neighboring links to the same address made into one, where nothing or only a space is between them, because
 * whoever makes plain text of an email writes the address after each link. It looks as it did: where it could
 * not, the links stay apart. Done twice it gives the same.
 */
export function joinedLinks(nodes: readonly SignatureNode[]): SignatureNode[] {
  const inside = nodes.map((node) => (typeof node === 'string' || !node.children ? node : { ...node, children: joinedLinks(node.children) }));
  const all: SignatureNode[] = [];
  let at = 0;
  while (at < inside.length) {
    const first = pieceOf(inside[at]);
    const children: SignatureNode[] = first ? [first.node] : [];
    let inks = new Set([first?.ink]);
    let end = at + 1;
    while (first) {
      const next = inside.findIndex((node, index) => index >= end && !isSpace(node));
      const piece = next < 0 ? undefined : pieceOf(inside[next]);
      if (piece?.address !== first.address) break;
      const both = new Set([...inks, piece.ink]);
      // One link cannot have the usual color of links and that of the text around it.
      if (both.has('link') && both.has('around')) break;
      inks = both;
      children.push(...inside.slice(end, next), piece.node);
      end = next + 1;
    }
    if (first && children.length > 1) {
      const style = { 'text-decoration': 'none', ...(inks.has('around') ? { color: 'inherit' } : {}) };
      all.push({ tag: 'a', attributes: { href: first.address }, style, children });
    } else all.push(...inside.slice(at, end));
    at = end;
  }
  return all;
}
