import type { LinkedAccount } from '../accounts/store.js';
import { isOutside, type FileOnCard, type WaysOnCard } from '../guardrails/shown.js';
import { onOneLine } from '../guardrails/untrusted.js';
import type { FoundFile } from './attachments.js';
import { countOf, sizeOf, type Recipients } from './mail.js';
import { linkOnCard } from './sharing-links.js';

/** How a file can be asked to go: in the email, or as a plain link, which is the file's own address. */
export const WAYS = ['copy', 'link'] as const;
export type Way = (typeof WAYS)[number];
export const isWay = (value: unknown): value is Way => WAYS.some((way) => way === value);

/** Where the email is worked out for. Only the card and a draft on request use the recommended ways. */
export type For = 'card' | 'draft' | 'box';

/** Whether an email is to internal people alone: the address domain of the account's own, and never a personal account. */
export const isAllInside = (account: LinkedAccount, people: Recipients) =>
  account.type === 'work' && countOf(people) > 0 && ![...people.to, ...people.cc, ...people.bcc].some((address) => isOutside(account, address));

export interface Advice {
  way: Way;
  /** Completes "because", in the connector's own words. */
  why: string;
  /** Why it cannot go as a plain link, where it cannot. */
  noLink?: string;
}

/** The recommended way for one file, its size aside. */
export function adviceFor({ drive, from, page, text }: FoundFile, { type }: LinkedAccount, isInside: boolean): Advice {
  const copy = (why: string, noLink?: string): Advice => ({ way: 'copy', why, noLink });
  const always = (why: string) => copy(why, why);
  if (from) return always('a file of another account always goes as a copy');
  if (!drive) return always(`a file ${text === undefined ? 'from an email' : 'that Claude wrote'} always goes as a copy`);
  if (drive.place.kind === 'unknown') return always('Microsoft does not say where this file is kept');
  const noLink = page === undefined ? 'Microsoft gives no address for this file that the connector knows' : undefined;
  if (type === 'personal') return copy('nobody counts as internal for a personal account', noLink);
  if (!isInside) return copy('this email goes to somebody outside', noLink);
  if (drive.place.kind === 'oneDrive') return copy('the file is in OneDrive, where others usually have no access', noLink);
  return noLink === undefined ? { way: 'link', why: 'everyone is internal and the file is in a SharePoint library' } : always(noLink);
}

const labelOf = ({ asLink, ownLink }: FoundFile) => (ownLink !== undefined ? 'Link to the file' : asLink ? 'View-only link for the recipients' : 'Attached copy');

/**
 * What the card says of the way of one file. `entry` is its place in `attachments`, from 1. `now` is how it goes, by
 * the wish `used`, and `other` how it would go by the other wish, or undefined where that is not possible.
 */
export function waysOnCard(entry: number, { way: best, why, noLink }: Advice, used: Way, now: FoundFile, other: FoundFile | undefined): WaysOnCard {
  const choices = WAYS.flatMap((way) => {
    const file = way === used ? now : other;
    return file ? [{ way, label: labelOf(file), isUsed: way === used, isBest: way === best, isShared: file.asLink !== undefined }] : [];
  });
  const recommended = choices.find(({ isBest }) => isBest);
  const because = recommended?.isShared ? 'the files do not fit in 25 MB as copies' : why;
  const cannot =
    used === 'link' && !other
      ? 'It cannot go as a copy, because the files would not fit in 25 MB.'
      : noLink !== undefined && noLink !== because
        ? `It cannot go as a link: ${noLink}.`
        : undefined;
  return {
    entry,
    choices: choices.map(({ way, label, isUsed, isBest }) => ({ way, label, isUsed, isBest })),
    why: [...(recommended ? [`Recommended: ${recommended.label}, because ${because}.`] : []), ...(cannot === undefined ? [] : [cannot])].join(' '),
  };
}

const OWN_LINK_ON_CARD =
  'Goes as a link to where the file is kept. The connector gives nobody access: people without access will have to ask for it. Later changes to the file show.';
const GROUPS = ' Groups may include people from outside.';

/** The same files for the approval card. `isInside` says whether all of the email's people are internal. */
export const filesOnCard = (files: readonly FoundFile[], isInside: boolean): FileOnCard[] =>
  files.map(({ name, size, source, page, text, asLink, ownLink, warning, ways }) => ({
    name,
    warning,
    size: sizeOf(size),
    source,
    asLink: asLink && `${linkOnCard(asLink.until)}${isInside ? GROUPS : ''}`,
    ownLink: ownLink === undefined ? undefined : `${OWN_LINK_ON_CARD}${isInside ? GROUPS : ''}`,
    ways,
    address: page,
    written: text,
  }));

/** The text of an email with the plain links below it. */
export function textWithOwnLinks(text: string, files: readonly FoundFile[]): string {
  const lines = files.flatMap(({ name, size, ownLink }) => (ownLink === undefined ? [] : [`${onOneLine(name)} (${sizeOf(size)}): ${ownLink}`]));
  return lines.length === 0 ? text : `${text}\n\n${lines.length === 1 ? 'A file' : 'Files'} to open online, for people who have access:\n${lines.join('\n')}`;
}
