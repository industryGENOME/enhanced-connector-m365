import { randomUUID } from 'node:crypto';
import { escapeHtml, pictureData, signatureHtml, type Signature, type SignatureNode } from '../accounts/signature.js';
import { visible, visibleNode } from '../guardrails/shown.js';
import { addressAtStart, EMAIL_FONT, formattedForPerson, formattedNodes } from './markup.js';
import type { InlineFile, TextPicture } from './text-pictures.js';

/** Without it Outlook shows an email in a typewriter-like font of its own choice. */
export const EMAIL_STYLE = Object.entries(EMAIL_FONT).map(([name, value]) => `${name}:${value}`).join(';');

/** Safe HTML of a plain text: escaped, line breaks kept, web addresses made into links. */
export function textHtml(text: string): string {
  const pieces = text.split(/(\bhttps?:\/\/[^\s<>"]+)/i).map((piece, index) => {
    if (index % 2 === 0) return escapeHtml(piece);
    const address = addressAtStart(piece);
    return `<a href="${escapeHtml(address)}">${escapeHtml(address)}</a>${escapeHtml(piece.slice(address.length))}`;
  });
  return pieces.join('').replace(/\r\n?|\n/g, '<br>');
}

/**
 * The text of a Teams message as HTML: `textHtml`, with the spaces kept that a page would leave out. A tab counts as four.
 * No link gets one in its address, because a space of either kind ends the address.
 */
export const teamsHtml = (text: string) => textHtml(text.replaceAll('\t', '    ').replace(/(?<![^ \r\n]) /g, '\u00a0'));

const htmlOf = (nodes: SignatureNode[], sources: readonly string[]) => signatureHtml({ nodes, pictures: [] }, sources);
/** The connector's own lines below a formatted text, never read as markup, whatever a file is called. */
const linesBelow = (text: string, formatted: string) => (text.length > formatted.length ? `<div>${textHtml(text.slice(formatted.length + 1))}</div>` : '');

const together = (text: string, signature: Signature | undefined, sources: readonly string[]) =>
  `<div style="${EMAIL_STYLE}"><div>${text}</div>${signature ? `<br>${signatureHtml(signature, sources)}` : ''}</div>`;

/**
 * Our part of an email, with its pictures as files inside the email and never as web addresses. `formatted` is the
 * markup that the text starts with, where the email has formatting, and `between` its pictures, whose content is not
 * looked at here: `inline` says how each must be added.
 */
export function composed(
  text: string,
  signature: Signature | undefined,
  formatted?: string,
  between: readonly TextPicture[] = [],
): { html: string; pictures: { name: string; [field: string]: unknown }[]; inline: InlineFile[] } {
  const inline = between.map(({ type }, index) => ({
    name: `picture-${index + 1}.${type === 'image/png' ? 'png' : 'jpg'}`,
    contentType: type,
    contentId: `picture-${index + 1}-${randomUUID()}`,
  }));
  const pictures = (signature?.pictures ?? []).map(({ name, type, data }) => ({
    '@odata.type': '#microsoft.graph.fileAttachment',
    name,
    contentType: type,
    contentBytes: data,
    isInline: true,
    // New each time: an earlier message below can hold the same picture too, under the name it had then.
    contentId: `${name.replace(/\..*$/, '')}-${randomUUID()}`,
  }));
  const sources = pictures.map(({ contentId }) => `cid:${contentId}`);
  const own = formatted === undefined ? textHtml(text) : `${htmlOf(formattedNodes(formatted, between), inline.map(({ contentId }) => `cid:${contentId}`))}${linesBelow(text, formatted)}`;
  return { html: together(own, signature, sources), pictures, inline };
}

/**
 * The same as it will look, for the full page. A character that shows nothing is given as its number there. `at` are the
 * addresses of the pictures between the lines.
 */
export function lookOf(text: string, signature: Signature | undefined, formatted?: string, between: readonly TextPicture[] = [], at: readonly string[] = []): string {
  const own =
    formatted === undefined
      ? textHtml(visible(text))
      : `${htmlOf(formattedForPerson(formatted, between).parts.map(({ node }) => visibleNode(node)), at)}${linesBelow(`${formatted}${visible(text.slice(formatted.length))}`, formatted)}`;
  return together(own, signature, signature ? pictureData(signature) : []);
}

/** Puts our part above what Microsoft wrote, inside its body. */
export function above(ours: string, theirs: string): string {
  // Comments and styles are stepped over: a body named in one is not the body.
  const parts = theirs.matchAll(/<!--[\s\S]*?-->|<(style|script|title)\b[\s\S]*?<\/\1\s*>|<body(?:[^>"']|"[^"]*"|'[^']*')*>/gi);
  const body = [...parts].find(([part]) => /^<body/i.test(part));
  const at = body ? body.index + body[0].length : 0;
  return `${theirs.slice(0, at)}${ours}${theirs.slice(at)}`;
}
