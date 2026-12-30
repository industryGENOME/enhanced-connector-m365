import type { SignatureNode } from '../accounts/signature.js';
import type { LinkedAccount } from '../accounts/store.js';
import { isMessage, whereToLook, type FileChange } from './file-card.js';
import { onOneLine } from './untrusted.js';

/** The longest message the box takes. Anything longer uses the full page: it is never cut. */
export const MAX_MESSAGE = 4000;

export interface Addressee {
  address: string;
  /** What to show in its place, such as a name and address from the firm's directory. */
  shown?: string;
  /** Whether this is somebody outside the firm, where Microsoft says who is. Without it the address tells. */
  isOutside?: boolean;
}

/** What the person is shown before an action, in this order. */
export interface Shown {
  /** What will be done and from which alias, in the connector's own words, without the last full stop. */
  action: string;
  people?: { label: string; list: readonly Addressee[] }[];
  /**
   * What must not be missed about these people, in the connector's own words, without the last full stop. A name
   * in it goes through `quoted` first.
   */
  warning?: string;
  subject?: string;
  /** More of the connector's own facts. A name that somebody else chose goes through `quoted` first. */
  facts?: (readonly [label: string, value: string])[];
  text?: string;
  /** More than one text, each under its own label: those of an out-of-office reply. */
  texts?: readonly LabelledText[];
  /** For the full page: the email as it will look, in HTML the connector made itself. In place of the text. */
  look?: string;
  /**
   * That `look` is of an email that goes as plain text. The page of a copy with the card shows it as it will look all the
   * same. The full page of a copy with the box shows its text, as before.
   */
  isPlain?: boolean;
  /** That the text is markup. The box cannot show how it will look, so it is always the full page then. */
  isFormatted?: boolean;
  /** What stands below `look`, in the connector's own words. */
  note?: string;
  /** The pictures between the lines, where there are any. Their content is not here: it stays on the disk. */
  pictures?: ShownPictures;
  /** For the full page: the earlier message that goes along below, as text. */
  earlier?: string;
  /** Text files that Claude wrote. With any of them it is always the full page, which shows all of each. */
  written?: readonly WrittenFile[];
  /** For the approval card: what it shows in place of the facts and the text, and what an email has besides. */
  onCard?: Partial<EmailOnCard>;
  /** Set for a change to files or in the calendar: its card has words of its own, and no text but that of an invite. */
  fileChange?: FileChange;
  /** How many items it is about, where the end of its card says so. */
  count?: number;
}

/** One picture between the lines, read from the disk only for the request that shows it. */
export interface ShownPicture {
  /** By its own content, never by what somebody said of it. */
  readonly type: 'image/png' | 'image/jpeg';
  bytes(): Promise<Uint8Array<ArrayBuffer> | undefined>;
}

export interface ShownPictures {
  readonly list: readonly ShownPicture[];
  /** `look` with each picture at one of these addresses, in order. */
  lookAt(sources: string[]): string;
  /** Whether they are more than 1 MB with those of the signature. The page shows them then. */
  readonly isTooLargeForCard: boolean;
}

export interface LabelledText {
  label: string;
  text: string;
}

/** An email as the card shows it. Whatever somebody else wrote stands here as it is: `cardContentOf` makes it safe. */
export interface EmailOnCard {
  facts: (readonly [label: string, value: string])[];
  /** The new text, with the lines about files that go as links. */
  text: string;
  /** The text without those lines, where there are any: a draft has none of them. */
  draftText?: string;
  /** The new text of a formatted email. `text` and `draftText` are the lines about files alone then. */
  formatted?: FormattedOnCard;
  signature?: SignatureOnCard;
  signatures: ChoicesOnCard;
  files: readonly FileOnCard[];
  earlier?: EarlierOnCard;
}

/** The signatures the person can choose from, besides none. */
export interface ChoicesOnCard {
  names: readonly string[];
  /** The one in use, or undefined for none. */
  used?: string;
  /** Where the one in use is outside its days, in the connector's own words. */
  warning?: string;
  /** The address of the account's signature page, where it has one. */
  page?: string;
}

/** The signature as elements, so that the card's page can build it without any page code. */
export interface SignatureOnCard {
  nodes: SignatureNode[];
  /** Each holds the picture itself: the page loads nothing. */
  pictures: string[];
}

/** A formatted text as elements, part by part, so that a long one is shortened at a whole one. */
export interface FormattedOnCard {
  parts: { node: SignatureNode; characters: number; lines: number }[];
  /** What must be said of it, in the connector's own words. */
  note?: string;
  /** Its pictures, each in the card itself. They are put in only for the answer that the card draws. */
  pictures?: string[];
}

export interface FileOnCard {
  name: string;
  size: string;
  /** Where it comes from, in the connector's own words. */
  source: string;
  /** Set for a file that goes as a sharing link: what the person must know of it, in the connector's own words. */
  asLink?: string;
  /** The same for a file that goes as a plain link to its own address. */
  ownLink?: string;
  /** How it can go, where the card has the choice between a copy and a link. */
  ways?: WaysOnCard;
  /** That a copy of it leaves the firm, with the name of its SharePoint site where that could be read. */
  warning?: string;
  /** Its page at Microsoft, for the Open button. */
  address?: string;
  /** All of a text file that Claude wrote. */
  written?: string;
}

/** The ways one file can go, in the connector's own words. */
export interface WaysOnCard {
  /** Its place in `attachments`, from 1. */
  entry: number;
  /** Those that are possible, with the one in use and the recommended one marked. */
  choices: { way: string; label: string; isUsed: boolean; isBest: boolean }[];
  /** Which one is recommended and why, and why another is not possible. */
  why: string;
}

/** The earlier message that goes along below. */
export interface EarlierOnCard {
  from: string;
  /** When it was received, where Microsoft says so. */
  at?: number;
  subject: string;
  text: string;
  /** The pictures inside its text, which go along with it, by name and size. */
  pictures?: string;
}

export interface WrittenFile {
  name: string;
  text: string;
}

export interface Fact {
  label?: string;
  value: string;
  isWarning?: boolean;
}

const numberOf = (mark: string) => `[U+${mark.codePointAt(0)?.toString(16).toUpperCase().padStart(4, '0')}]`;

/** Characters that show nothing or turn the text around them, as their number. The two that join emoji stay. */
export const visible = (text: string) => text.replace(/(?![\u200c\u200d])\p{Cf}/gu, numberOf);

/**
 * The same for the text of a file, where line breaks and tabs stay and every other such character is a number, those
 * that join or colour emoji too.
 */
const wholeVisible = (text: string) => text.replace(/(?![\n\r\t])[\p{Cc}\p{Cf}\p{Default_Ignorable_Code_Point}\u2028\u2029]/gu, numberOf);

/** On one line, in quotes that nothing inside can end. */
export const quoted = (text: string) => `"${visible(onOneLine(text)).replace(/["\\]/g, '\\$&')}"`;

/** The address the account signs in with, on one line. For Claude and the person, never for a log. */
export const addressOf = ({ signInName }: LinkedAccount) => visible(onOneLine(signInName));

/** What stands after "From:" at the start of everything about a change. */
export const senderOf = (account: LinkedAccount) => `${addressOf(account)} (${account.alias})`;

const domainOf =(address: string) => /@([^@]+)$/.exec(address)?.[1]?.toLowerCase();

/** An address outside a work account's own firm is marked. */
export function isOutside(account: LinkedAccount, address: string): boolean {
  const own = domainOf(account.signInName);
  // Without a domain in the sign-in name there is no telling, so everyone is marked.
  return account.type === 'work' && (own === undefined || domainOf(address) !== own);
}

/** Whether somebody is marked as outside, on a card and everywhere else. */
const isMarked = (account: LinkedAccount, { address, isOutside: isKnownOutside }: Addressee) => isKnownOutside ?? isOutside(account, address);

/** What the card in the chat shows. It is all text: the card's page puts none of it in as page code. */
export interface CardContent {
  from: string;
  people: { label: string; list: { name: string; isOutside: boolean }[] }[];
  warning?: string;
  subject?: string;
  facts: (readonly [label: string, value: string])[];
  /** Undefined for a change to files or to a meeting, which has none. */
  text?: string;
  texts?: readonly LabelledText[];
  /** Where to look when it is not certain what became of a press, for a card of the calendar. */
  look?: string;
  draftText?: string;
  formatted?: FormattedOnCard;
  signature?: SignatureOnCard;
  /** Undefined for what has no signature, such as an invite. */
  signatures?: ChoicesOnCard;
  /** Undefined where there can be none, as with a Teams message. */
  files?: readonly FileOnCard[];
  earlier?: EarlierOnCard;
}

const visibleLine = (text: string) => visible(onOneLine(text));
/** With one kind of line break, so that the card counts the lines the person sees. */
const visibleText = (text: string) => visible(text.replace(/\r\n?|[\v\f\u0085\u2028\u2029]/g, '\n'));

/** An element with the same for all of its words. */
export const visibleNode = (node: SignatureNode): SignatureNode =>
  typeof node === 'string' ? visibleText(node) : { ...node, ...(node.children ? { children: node.children.map(visibleNode) } : {}) };

/** `signaturePage` is the address of the account's signature page, where it has one. */
export function cardContentOf(
  account: LinkedAccount,
  { people = [], warning, subject, facts = [], text = '', texts, onCard, fileChange }: Shown,
  signaturePage?: string,
): CardContent {
  const { formatted, signature, signatures, files, earlier } = onCard ?? {};
  return {
    from: senderOf(account),
    people: people.map(({ label, list }) => ({
      label,
      list: list.map((each) => ({ name: visibleLine(each.shown ?? each.address), isOutside: isMarked(account, each) })),
    })),
    warning: warning && `${warning}.`,
    subject: subject === undefined ? undefined : visibleLine(subject),
    facts: onCard?.facts ?? facts,
    text: fileChange && !isMessage(fileChange) ? undefined : visibleText(onCard?.text ?? text),
    texts: texts?.map((each) => ({ label: each.label, text: visibleText(each.text) })),
    look: fileChange && whereToLook(fileChange),
    draftText: onCard?.draftText === undefined ? undefined : visibleText(onCard.draftText),
    formatted: formatted && { ...formatted, parts: formatted.parts.map((part) => ({ ...part, node: visibleNode(part.node) })) },
    signature: signature && { ...signature, nodes: signature.nodes.map(visibleNode) },
    signatures: signatures && { ...signatures, page: signaturePage },
    files: files?.map((file) => ({
      ...file,
      name: visibleLine(file.name),
      written: file.written === undefined ? undefined : wholeVisible(file.written),
    })),
    earlier: earlier && {
      ...earlier,
      from: visibleLine(earlier.from),
      subject: visibleLine(earlier.subject),
      text: visibleText(earlier.text),
    },
  };
}

/** Everything but the text. */
export function factsOf(account: LinkedAccount, { action, people = [], warning, subject, facts = [] }: Shown): Fact[] {
  const show = (each: Addressee) => `${each.shown === undefined ? each.address : quoted(each.shown)}${isMarked(account, each) ? ' (outside)' : ''}`;
  return [
    { label: 'From', value: senderOf(account) },
    { value: action },
    ...(warning === undefined ? [] : [{ value: warning, isWarning: true }]),
    ...people.map(({ label, list }) => ({ label: `${label} (${list.length})`, value: list.map(show).join(', ') })),
    ...(subject === undefined ? [] : [{ label: 'Subject', value: quoted(subject) }]),
    ...facts.map(([label, value]) => ({ label, value })),
  ];
}

/** The facts for the page of a copy with the card. An invite and a Teams message have there what the card says of them. */
export const factsOnPage = (account: LinkedAccount, shown: Shown, isEmail: boolean) =>
  factsOf(account, isEmail ? shown : { ...shown, facts: shown.onCard?.facts ?? shown.facts });

/** What the full page shows below the facts. `showsPlain` is for the page of a copy with the card. */
export const wholeText = ({ text = '', look, note, isPlain = false, earlier, written = [] }: Shown, showsPlain = false) => ({
  text: visible(text),
  look: isPlain && !showsPlain ? undefined : look,
  ...(note === undefined ? {} : { note }),
  earlier: earlier === undefined ? undefined : visible(earlier),
  written: written.map((file) => ({ name: quoted(file.name), text: wholeVisible(file.text) })),
});

/** The message of the box: on one line, with the text last. */
export function messageOf(facts: readonly Fact[], { text, texts = [] }: Shown): string {
  const lines = facts.map(({ label, value }) => `${label ? `${label}: ` : ''}${value}.`);
  if (text !== undefined) lines.push(`Text: ${visible(onOneLine(text)) || '(empty)'}`);
  lines.push(...texts.map((each) => `${each.label}: ${visible(onOneLine(each.text)) || '(empty)'}`));
  return lines.join(' ');
}
