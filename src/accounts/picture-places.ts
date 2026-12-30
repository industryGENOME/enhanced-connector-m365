import { quoted } from '../guardrails/shown.js';
import type { Cleaned } from './clean-signature.js';
import {
  isLinkAddress,
  pictureData,
  pictureOf,
  plainSignature,
  signatureHtml,
  type Signature,
  type SignatureElement,
  type SignatureNode,
} from './signature.js';

/** What the signature page asks about one picture: each has its own link and description. */
export interface PicturePlace {
  description: string;
  link: string;
  /** Whether the connector has the picture itself. */
  isThere: boolean;
}

export interface PictureChange {
  description: string;
  link: string;
  isOut: boolean;
  file?: Buffer;
}

interface Place {
  image: SignatureElement;
  link?: SignatureElement;
}

function placesIn(nodes: readonly SignatureNode[], link?: SignatureElement): Place[] {
  return nodes.flatMap((node): Place[] => {
    if (typeof node === 'string') return [];
    return node.tag === 'img' ? [{ image: node, link }] : placesIn(node.children ?? [], node.tag === 'a' ? node : link);
  });
}

/** In the order they stand in: the first is picture 1. */
export const picturePlaces = ({ nodes }: Signature): PicturePlace[] =>
  placesIn(nodes).map(({ image, link }) => ({
    description: image.attributes?.alt ?? '',
    link: link?.attributes?.href ?? '',
    isThere: image.picture !== undefined,
  }));

/** With another node, or several or none, where `old` was. */
const replaced = (nodes: readonly SignatureNode[], old: SignatureNode, by: readonly SignatureNode[]): SignatureNode[] =>
  nodes.flatMap((node) => {
    if (node === old) return by;
    return typeof node === 'string' || !node.children ? [node] : [{ ...node, children: replaced(node.children, old, by) }];
  });

/**
 * For the box of the signature page: each picture carries its number, so that what is typed about it below the box
 * still finds it after the text around it was changed.
 */
export function numberedHtml(signature: Signature): string {
  const nodes = placesIn(signature.nodes).reduce<SignatureNode[]>(
    (all, { image }, index) =>
      replaced(all, image, [{ ...image, attributes: { ...image.attributes, 'data-place': String(index + 1) } }]),
    signature.nodes,
  );
  return signatureHtml({ ...signature, nodes }, pictureData(signature));
}

const TABLE_PARTS = ['table', 'thead', 'tbody', 'tfoot', 'tr', 'td', 'th', 'caption'];

/** What was in `link`, with `image` led to `address` instead and everything beside it still where it led. */
function linkedApart(link: SignatureElement, nodes: readonly SignatureNode[], image: SignatureElement, address: string): SignatureNode[] {
  const all: SignatureNode[] = [];
  let run: SignatureNode[] = [];
  const endRun = () => {
    const hasContent = plainSignature({ nodes: run, pictures: [] }).trim() !== '' || placesIn(run).length > 0;
    all.push(...(hasContent ? [{ ...link, children: run }] : run));
    run = [];
  };
  for (const node of nodes) {
    if (node === image) {
      endRun();
      all.push(...linked(image, address, link));
    } else if (typeof node !== 'string' && (TABLE_PARTS.includes(node.tag) || placesIn([node]).some((place) => place.image === image))) {
      endRun();
      all.push({ ...node, children: linkedApart(link, node.children ?? [], image, address) });
    } else run.push(node);
  }
  endRun();
  return all;
}

const linked = (image: SignatureElement, address: string, like: SignatureElement = { tag: 'a' }): SignatureNode[] =>
  address ? [{ ...like, attributes: { ...like.attributes, href: address }, children: [image] }] : [image];

/**
 * The signature as page code, with what the person typed about its pictures. `changeOf` gives that by the number a
 * picture was marked with. What comes out still has to be cleaned. A link that is refused is given back by the number
 * its picture has now, so that the page can show it again.
 */
export function withPictureChanges(
  { signature, marks }: Cleaned,
  changeOf: (mark: string) => PictureChange | undefined,
): { html: string; problems: string[]; refusedLinks: Map<number, string> } {
  const sources = pictureData(signature);
  const problems: string[] = [];
  const refused: { image: SignatureElement; address: string }[] = [];
  let { nodes } = signature;
  // From the last to the first, so that one that is taken out moves none that is still to come.
  for (let index = marks.length - 1; index >= 0; index -= 1) {
    const mark = marks[index] ?? '';
    // One that was copied along with its number is not the one the person typed about.
    const change = marks.indexOf(mark) === index ? changeOf(mark) : undefined;
    const place = placesIn(nodes)[index];
    if (!change || !place) continue;
    const { image, link } = place;
    if (change.isOut) {
      nodes = replaced(nodes, link?.children?.length === 1 && link.children[0] === image ? link : image, []);
      continue;
    }

    const attributes: Record<string, string> = { ...image.attributes, alt: change.description };
    let changed: SignatureElement = { ...image, attributes };
    if (change.file) {
      const found = pictureOf(change.file);
      if (found && found.width > 0 && found.height > 0) {
        // The place keeps its width. The height is that of the new picture.
        delete attributes.height;
        sources.push(`data:${found.type};base64,${change.file.toString('base64')}`);
        changed = { ...image, attributes, style: { ...image.style, height: 'auto' }, picture: sources.length - 1 };
      } else problems.unshift(`The file for picture ${mark} is not a PNG or JPG.`);
    }
    nodes = replaced(nodes, image, [changed]);

    const address = change.link.trim();
    if (address === (link?.attributes?.href ?? '')) continue;
    if (address && !isLinkAddress(address)) {
      refused.push({ image: changed, address });
      problems.unshift(
        `The address of picture ${mark}, ${quoted(address.slice(0, 80))}, must start with https://, http://, mailto: or tel:, with no space or quote mark in it.`,
      );
      continue;
    }
    const now = placesIn(nodes)[index]?.link;
    nodes = now ? replaced(nodes, now, linkedApart(now, now.children ?? [], changed, address)) : replaced(nodes, changed, linked(changed, address));
  }
  const order = placesIn(nodes).map(({ image }) => image);
  return {
    html: signatureHtml({ nodes, pictures: [] }, sources),
    problems,
    refusedLinks: new Map(refused.map(({ image, address }) => [order.indexOf(image) + 1, address])),
  };
}
