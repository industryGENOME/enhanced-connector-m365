import { CopyNotWritten } from '../guardrails/audit-copy.js';
import { exactSignature, signatureFact, type PickedSignature, type SignatureChoice } from '../accounts/signature-choice.js';
import { picturesSize, plainSignature, type Signature } from '../accounts/signature.js';
import type { LinkedAccount } from '../accounts/store.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { factsOf, quoted, type EmailOnCard, type Shown } from '../guardrails/shown.js';
import { ToolFailure, type PlannedAction, type Refusal, type RunContext, type WriteTool } from '../tools.js';
import { attachedOf, filesFact, linkedOf, otherAliasOf, writtenLines, writtenOf, type Attachments, type FoundFile } from './attachments.js';
import { outlookAddress } from './file-client.js';
import { textWithOwnLinks, type For } from './file-ways.js';
import { GraphError, idOf, reasonOf, type GraphClient } from './graph.js';
import {
  APPROVED_ON_CARD,
  approvedInBox,
  FORMATTED_INPUT,
  OR_MARKUP,
  SENT_ON_PAGE,
  isAddress,
  MAX_RECIPIENTS,
  MAX_TEXT,
  problemWithBody,
  problemWithMessageId,
  problemWithRecipients,
  takesOnly,
} from './input.js';
import { above, composed, lookOf, textHtml } from './mail-body.js';
import {
  AS_TEXT,
  authorOf,
  countOf,
  dateOf,
  FILES,
  fileNameOf,
  messageIdOf,
  messagePath,
  READ_PERMISSIONS,
  receivedAt,
  recipientFields,
  sameNames,
  shownPeople,
  sizeOf,
  subjectOf,
  textOf,
  type Message,
  type Recipients,
} from './mail.js';
import { formattedNodes, formsAsGiven, problemWithFormatting, withWordsFor, wordsOf } from './markup.js';
import { emailOnCard, FORMATTING_ON, formattingShown, notLogged, notSent, waitsInDrafts, type SavedDraft } from './send-mail.js';
import { sendWithLinks, textWithLinks, type SharedFile } from './sharing-links.js';
import { bothMissing, picturesShown, type InlineFile, type TextPicture, type TextPictures } from './text-pictures.js';
import { timeZoneWish } from './time-zone.js';

const SEND_PERMISSIONS = [...READ_PERMISSIONS, 'Mail.Send'];
const PEOPLE = 'toRecipients,ccRecipients,bccRecipients';

type Kind = 'reply' | 'replyAll' | 'forward';
/** Microsoft's own names for the step that makes the draft. */
const STEP = { reply: 'createReply', replyAll: 'createReplyAll', forward: 'createForward' };

interface File {
  id: string;
  name: string;
  size: unknown;
  isInline: boolean;
}

/** One answer or forward, worked out. */
interface Answer {
  kind: Kind;
  original: { id: string; text: string; files: File[] };
  people: Recipients;
  /** With the plain links below it. */
  text: string;
  /** The text without those links, where it is markup. */
  formatted: string | undefined;
  /** Those between its lines. */
  pictures: readonly TextPicture[];
  signature: Signature | undefined;
  /** Those Claude adds, next to what goes along with the message. */
  added: readonly FoundFile[];
}
/** The answer as it goes: its text with the links that were made, if any. */
type Final = Answer & { whole: string; inline: readonly InlineFile[] };

const addressesOf = (list: unknown): string[] =>
  (Array.isArray(list) ? list : []).flatMap((entry: { emailAddress?: { address?: unknown } } | null) => {
    const address = entry?.emailAddress?.address;
    return typeof address === 'string' && address ? [address] : [];
  });

/** The files of a message, or undefined when Microsoft did not give the whole list. */
function filesOf({ attachments, 'attachments@odata.nextLink': more }: Message): File[] | undefined {
  if (!Array.isArray(attachments) || more !== undefined) return undefined;
  return (attachments as Record<string, unknown>[]).map((file) => ({
    id: String(file.id),
    name: fileNameOf(file),
    size: file.size,
    isInline: file.isInline === true,
  }));
}

/**
 * Who a reply goes to: the reply-to addresses or else the sender; for a message the person sent, its To
 * again. Everyone once, where they stand first, and never the person's own address, unless Claude adds it.
 */
function replyPeople(account: LinkedAccount, message: Message, all: boolean, extra: Partial<Recipients>): Recipients {
  const own = account.signInName.toLowerCase();
  const isOwn = (address: string) => address.toLowerCase() === own;
  const [to, cc] = [addressesOf(message.toRecipients), addressesOf(message.ccRecipients)];
  const sender = addressesOf([message.from]);
  const replyTo = addressesOf(message.replyTo);
  const first = sender.some(isOwn) ? to : replyTo.length > 0 ? replyTo : sender;
  const seen = new Set<string>();
  const once = (address: string) => {
    const known = seen.has(address.toLowerCase());
    seen.add(address.toLowerCase());
    return !known;
  };
  const others = (list: string[]) => list.filter((address) => !isOwn(address)).filter(once);
  const people = { to: others([...first, ...(all ? to : [])]), cc: others(all ? cc : []) };
  // After everyone from the message, so that nobody moves from To to Cc.
  return { to: people.to, cc: [...people.cc, ...(extra.cc ?? []).filter(once)], bcc: (extra.bcc ?? []).filter(once) };
}

const refused = (why: string): Refusal => ({ refused: why });

/** The message's own files that go along: with a reply only the pictures inside the earlier text. */
const alongOf = (kind: Kind, files: File[]) => files.filter(({ isInline }) => kind === 'forward' || isInline);

/** Looks the message up and works out what would go to whom. It only looks. */
async function answerTo(
  graph: GraphClient,
  account: LinkedAccount,
  personId: string,
  kind: Kind,
  args: Record<string, unknown>,
  signature: Signature | undefined,
): Promise<{ answer: Omit<Answer, 'added' | 'pictures'>; message: Message } | Refusal> {
  const { message_id: id, text, to = [], cc = [], bcc = [] } = args as { message_id: string; text: string } & Partial<Recipients>;
  const pass = await graph.passFor(personId, account, READ_PERMISSIONS, 'Nothing was done.');
  let message: Message;
  try {
    const path = `${messagePath(id)}?$select=id,isDraft,receivedDateTime,from,replyTo,${PEOPLE},subject,body&${FILES}`;
    message = (await (await graph.request(pass, 'GET', path, undefined, AS_TEXT)).json()) as Message;
    const original = { id: messageIdOf(message), text: textOf(message.body) };
    if (message.isDraft === true) return refused('This message is a draft that was never sent.');
    const files = filesOf(message);
    if (!files) return refused('Microsoft did not give the whole list of files of this message.');
    const isForward = kind === 'forward';
    const people = isForward ? { to, cc, bcc } : replyPeople(account, message, kind === 'replyAll', { cc, bcc });
    // Those Claude adds do not count: a reply is to somebody of the message.
    const answered = isForward ? people : replyPeople(account, message, kind === 'replyAll', {});
    if (countOf(answered) === 0) return refused('There is no one to reply to besides the account itself.');
    if (![...people.to, ...people.cc, ...people.bcc].every(isAddress)) {
      return refused('Someone this would go to has an address that is not a plain email address.');
    }
    if (countOf(people) > MAX_RECIPIENTS) {
      return refused(`This would go to ${countOf(people)} people. At most ${MAX_RECIPIENTS} in all.`);
    }
    return { answer: { kind, original: { ...original, files }, people, text, formatted: args.formatted === true ? text : undefined, signature }, message };
  } catch (error) {
    if (error instanceof GraphError && error.status === 404) return refused(`There is no message with this ID in "${account.alias}".`);
    throw new ToolFailure('Microsoft did not give the message. Nothing was done.', reasonOf(error));
  }
}

const sorted = (list: string[]) => list.map((each) => each.toLowerCase()).sort().join('\n');
const samePeople = (draft: Message, { to, cc, bcc }: Recipients) =>
  (
    [
      [draft.toRecipients, to],
      [draft.ccRecipients, cc],
      [draft.bccRecipients, bcc],
    ] as const
  ).every(([there, approved]) => Array.isArray(there) && there.length === approved.length && sorted(addressesOf(there)) === sorted(approved));

/** What we added must be there. A forward takes all files along too, a reply at most the pictures inside the earlier text. */
function sameFiles(draft: Message, { kind, original, added }: Answer, ours: readonly { name: string }[]): boolean {
  const there = filesOf(draft)?.map(({ name }) => name);
  if (!there) return false;
  for (const name of [...ours, ...attachedOf(added)].map((file) => onOneLine(file.name))) {
    const at = there.indexOf(name);
    if (at < 0) return false;
    there.splice(at, 1);
  }
  const pictures = alongOf(kind, original.files).map(({ name }) => name);
  if (kind === 'forward') return sameNames(there, pictures);
  return there.every((name) => {
    const at = pictures.indexOf(name);
    if (at >= 0) pictures.splice(at, 1);
    return at >= 0;
  });
}

/** What is left for certain when Microsoft lays a text out anew: its letters and numbers. */
const lettersOf = (text: string) => text.replace(/[^\p{L}\p{N}]/gu, '');

const timesIn = (all: string, part: string) => all.split(part).length - 1;

/** Whether the earlier message is there, below ours: our own words that repeat it do not count. */
function hasEarlier(draft: Message, { original, whole, formatted, pictures, inline, signature }: Final): boolean {
  const drawn = formatted === undefined ? undefined : formattedNodes(formatted, pictures);
  const nodes = drawn && withWordsFor(drawn, () => '');
  const below = `${whole.slice(formatted?.length ?? 0)}${signature ? plainSignature(signature) : ''}`;
  const ours = lettersOf(`${nodes ? wordsOf(nodes) : ''}${below}`).length;
  const all = lettersOf(textOf(draft.body));
  const earlier = lettersOf(original.text);
  if (!(all.length > ours && all.lastIndexOf(earlier) >= ours)) return false;
  // Without letters there is nothing to count, with or without formatting.
  if (!nodes || !earlier) return true;
  // Numbers of lists and addresses of links make our part longer than its words, so it could reach that far by itself.
  // For a picture Microsoft gives nothing, its description, its name inside the email, or both.
  const said = (index: number) => pictures[index]?.description ?? '';
  const named = (index: number) => `cid:${inline[index]?.contentId ?? ''}`;
  const both = [(index: number) => said(index) + named(index), (index: number) => named(index) + said(index)];
  const ways = pictures.length === 0 ? [said] : [() => '', said, named, ...both];
  const rest = [whole.slice(formatted?.length ?? 0), ...(signature?.nodes ?? [])];
  const forms = ways.flatMap((say) => formsAsGiven([...withWordsFor(drawn ?? [], say), ...rest])).map(lettersOf);
  const given = forms.filter((form) => all.startsWith(form));
  return timesIn(all, earlier) > Math.max(...(given.length > 0 ? given : forms).map((form) => timesIn(form, earlier)));
}

/**
 * Makes the draft, puts our part above Microsoft's and reads it back. Gives its ID, which is in the audit row by
 * then, and what differs from the answer that was worked out, if anything does. `shared` are the links made for
 * it, or undefined for a draft that nobody said yes to: it gets none. `timeZone` is what `timeZoneWish` gave.
 */
async function makeDraft(
  graph: GraphClient,
  attachments: Attachments,
  textPictures: TextPictures,
  { timeZone, ...passes }: { mail: string; files?: string; other?: string; timeZone?: string },
  answer: Answer,
  shared: readonly SharedFile[] | undefined,
  { saveItemIds }: RunContext,
) {
  const { kind, original, people, signature, added } = answer;
  const whole = textWithLinks(answer.text, shared ?? []);
  const pass = passes.mail;
  // Microsoft ties this wish to a request marked as JSON, so for a reply an empty one goes along. Its page for forwards
  // does not name the wish and asks for people in any content, so there it goes without.
  const content = timeZone !== undefined && kind !== 'forward' ? {} : undefined;
  const made = await graph.request(pass, 'POST', `${messagePath(original.id)}/${STEP[kind]}`, content, timeZone);
  const { body, subject, webLink } = (await made.clone().json()) as Message & { body?: { contentType?: unknown; content?: unknown } };
  const id = await idOf(made);
  await saveItemIds([original.id, id]);
  if (typeof body?.content !== 'string') throw new GraphError('Microsoft Graph gave the draft no text');
  const theirs = String(body.contentType).toLowerCase() === 'html' ? body.content : textHtml(body.content);
  const { html, pictures, inline } = composed(whole, signature, answer.formatted, answer.pictures);
  await graph.request(pass, 'PATCH', messagePath(id), {
    body: { contentType: 'HTML', content: above(html, theirs) },
    ...recipientFields(people),
  });
  for (const picture of pictures) await graph.request(pass, 'POST', `${messagePath(id)}/attachments`, picture);
  const pictureMissing = await textPictures.add(pass, id, answer.pictures, inline);
  const missing = bothMissing(pictureMissing, await attachments.add(passes, id, added, shared !== undefined, alongOf(kind, original.files).length));
  const path = `${messagePath(id)}?$select=id,${PEOPLE},body&${FILES}`;
  const draft = (await (await graph.request(pass, 'GET', path, undefined, AS_TEXT)).json()) as Message;
  const differs = [
    ...(samePeople(draft, people) ? [] : ['the people']),
    // Where one is missing that is said already.
    ...(missing || sameFiles(draft, answer, [...pictures, ...inline]) ? [] : ['the files']),
    ...(hasEarlier(draft, { ...answer, whole, inline }) ? [] : ['the earlier message']),
  ].join(' and ');
  return { itemIds: [original.id, id], id, people, subject: subjectOf({ subject }), page: outlookAddress(webLink), files: added, missing, hasAllPictures: !pictureMissing, differs };
}

/**
 * Works a reply or a forward out, and gives the way to save it as a draft. Nothing here can send it. `use` is
 * as for `prepareEmail`.
 */
export async function prepareAnswer(
  graph: GraphClient,
  attachments: Attachments,
  textPictures: TextPictures,
  account: LinkedAccount,
  personId: string,
  kind: Kind,
  args: Record<string, unknown>,
  signature: Signature | undefined,
  use: For,
): Promise<{ answer: Answer; message: Message; save(context: RunContext): Promise<SavedDraft> } | Refusal> {
  const pictures = await textPictures.find(account, personId, args.pictures);
  if ('refused' in pictures) return pictures;
  const found = await answerTo(graph, account, personId, kind, args, signature);
  if ('refused' in found) return found;
  const files = await attachments.find(account, personId, args.attachments, use);
  if ('refused' in files) return files;
  const { original, people } = found.answer;
  const others = [picturesSize(signature), ...pictures.map(({ size }) => size), ...alongOf(kind, original.files).map(({ size }) => size)];
  const going = attachments.route(account, others, files, people, args.share_large_files, use);
  if ('refused' in going) return going;
  const added = use === 'draft' ? going : await attachments.withWarnings(account, personId, going, people);
  const answer: Answer = { ...found.answer, text: textWithOwnLinks(found.answer.text, added), pictures, added };
  return {
    answer,
    message: found.message,
    async save(context) {
      const pass = await graph.passFor(context.personId, account, READ_PERMISSIONS, 'Nothing was sent.');
      const filePasses = await attachments.passesFor(account, context.personId, attachedOf(added));
      const timeZone = await timeZoneWish(graph, context.personId, account);
      try {
        const { hasAllPictures, ...draft } = await makeDraft(graph, attachments, textPictures, { mail: pass, ...filePasses, timeZone }, answer, undefined, context);
        // Where one is missing the same call can be made again, and needs all of them.
        if (hasAllPictures) await textPictures.used(pictures);
        return draft;
      } catch (error) {
        throw new ToolFailure('Nothing was sent. Saving the draft did not finish: look in Drafts before trying again.', reasonOf(error));
      }
    },
  };
}

const DOES = {
  reply: { action: (alias: string) => `Reply from "${alias}" to 1 message`, summary: (alias: string) => `reply from "${alias}" to 1 message, to` },
  replyAll: {
    action: (alias: string) => `Reply to all from "${alias}" to 1 message`,
    summary: (alias: string) => `reply to all from "${alias}" to 1 message, to`,
  },
  forward: { action: (alias: string) => `Forward 1 message from "${alias}"`, summary: (alias: string) => `forward 1 message from "${alias}" to` },
};

const CARD_TITLE = { reply: 'Send this reply?', replyAll: 'Send this reply to all?', forward: 'Forward this email?' };

function shownOf(account: LinkedAccount, answer: Answer, picked: PickedSignature, message: Message): Shown {
  const { kind, original, people, text, formatted, pictures, signature, added } = answer;
  const along = alongOf(kind, original.files).map(({ name, size, isInline }) => ({ name, size, note: isInline ? 'shown in the text' : undefined }));
  return {
    action: DOES[kind].action(account.alias),
    people: shownPeople(people),
    facts: [
      ['Message', `from ${quoted(authorOf(message))}, ${dateOf(message)}, ${quoted(subjectOf(message))}`],
      ['Earlier messages', 'go along, below the text'],
      filesFact([...along, ...added]),
      signatureFact(picked),
    ],
    text,
    look: lookOf(textWithLinks(text, linkedOf(added)), signature, formatted, pictures),
    ...picturesShown(pictures, signature, (at) => lookOf(textWithLinks(text, linkedOf(added)), signature, formatted, pictures, at)),
    ...formattingShown(formatted, pictures),
    earlier: original.text,
    written: writtenOf(added),
    onCard: answerOnCard(account, answer, picked, message),
  };
}

/**
 * The same on the approval card. The files of a forward are in its list. A picture inside the earlier text is no file
 * of its own, but any file can be marked as one, so each is named with the message it belongs to.
 */
function answerOnCard(account: LinkedAccount, { kind, original, people, text, formatted, pictures: between, added }: Answer, picked: PickedSignature, message: Message): EmailOnCard {
  const along = alongOf(kind, original.files);
  const files = along.filter(({ isInline }) => !isInline).map(({ name, size }) => ({ name, size: sizeOf(size), source: 'the forwarded email' }));
  const pictures = along.filter(({ isInline }) => isInline);
  const email = emailOnCard(account, people, text, picked, added, formatted, between);
  return {
    ...email,
    // Microsoft makes the subject when it makes the draft, so the card cannot give it word for word.
    facts: [['Subject', `${quoted(subjectOf(message))}, with ${kind === 'forward' ? 'FW:' : 'RE:'} or the like before it`], ...email.facts],
    files: [...files, ...email.files],
    earlier: {
      from: authorOf(message),
      at: receivedAt(message) || undefined,
      subject: subjectOf(message),
      text: original.text,
      pictures: pictures.length > 0 ? pictures.map(({ name, size }) => `${quoted(name)} (${sizeOf(size)})`).join(', ') : undefined,
    },
  };
}

/** The plan of both tools. */
async function planAnswer(
  graph: GraphClient,
  attachments: Attachments,
  textPictures: TextPictures,
  account: LinkedAccount,
  personId: string,
  kind: Kind,
  args: Record<string, unknown>,
  signatures: SignatureChoice,
  usesCard: boolean,
): Promise<PlannedAction | Refusal> {
  // Without a card nobody could choose one, so the rule is that of a new email there.
  const picked = signatures.pick(account, args.signature, usesCard);
  const prepared = await prepareAnswer(graph, attachments, textPictures, account, personId, kind, args, picked.signature, usesCard ? 'card' : 'box');
  if ('refused' in prepared) return prepared;
  const { answer, message, save } = prepared;
  const { original, people, text, formatted, pictures, added } = answer;
  const { alias } = account;
  const shown = shownOf(account, answer, picked, message);
  const recipients = `${countOf(people)} recipient${countOf(people) === 1 ? '' : 's'}`;
  // Without the first two, which the preview says itself.
  const facts = factsOf(account, shown).slice(2);
  return {
    itemIds: [original.id],
    fromAlias: otherAliasOf(added),
    summary: `${DOES[kind].summary(alias)} ${recipients}`,
    microsoftText: [...facts.map(({ label, value }) => `${label}: ${value}`), ...(formatted === undefined ? [] : [FORMATTING_ON]), `Text:\n${text}`, ...writtenLines(added)].join('\n'),
    // What goes along and is not in the box word for word: the yes is for that too.
    boundIds: [original.text, JSON.stringify(original.files), exactSignature(picked), ...added.map(({ exact, size }) => JSON.stringify([exact, size])), ...pictures.map(({ exact }) => exact)],
    shown,
    cardTitle: CARD_TITLE[kind],
    kind: 'email',
    async run(context) {
      const pass = await graph.passFor(context.personId, account, SEND_PERMISSIONS, 'Nothing was sent.');
      const filePasses = await attachments.passesFor(account, context.personId, added);
      const timeZone = await timeZoneWish(graph, context.personId, account);
      const email = { alias, people, large: linkedOf(added), itemIds: [original.id] };
      return sendWithLinks(graph, filePasses.files, email, context, async (shared, inner) => {
        try {
          const { itemIds, id, missing, differs } = await makeDraft(graph, attachments, textPictures, { mail: pass, ...filePasses, timeZone }, answer, shared, inner);
          if (missing || differs) throw notSent(alias, missing, differs);
          await graph.request(pass, 'POST', `${messagePath(id)}/send`);
          await textPictures.used(pictures);
          return {
            itemIds,
            text: `Microsoft accepted the message from "${alias}" to ${recipients}. That does not mean it was delivered.`,
          };
        } catch (error) {
          if (error instanceof ToolFailure) throw error;
          if (error instanceof CopyNotWritten) throw notLogged(alias);
          throw new ToolFailure(
            'Sending did not finish. The message may or may not have gone: check Sent Items and Drafts before trying again.',
            reasonOf(error),
          );
        }
      });
    },
    saveDraft: async (context) => waitsInDrafts(alias, await save(context), signatures.says(picked)),
  };
}

/** What is wrong with what is common to a reply and a forward, or undefined. `to` is there for a forward alone. */
export const problemWithAnswer = (
  args: Record<string, unknown>,
  account: LinkedAccount,
  isForward: boolean,
  attachments: Attachments,
  signatures: SignatureChoice,
  pictures: TextPictures,
) =>
  problemWithMessageId(args.message_id) ??
  problemWithRecipients({ ...(isForward ? { to: args.to } : {}), cc: args.cc, bcc: args.bcc }, isForward) ??
  problemWithBody(args.text, '"text"') ??
  problemWithFormatting(args.formatted, String(args.text)) ??
  pictures.problemWith(args.pictures, args.formatted, String(args.text)) ??
  attachments.problemWith(args.attachments, args.share_large_files, account) ??
  signatures.problemWith(account, args.signature);

/** What a description says of the signature: without the card, and with it. */
const SIGNED = "The account's signature is added if it has one.";
const UNSIGNED = 'It starts without a signature: name one only if the person says which. The person can also choose one on the card.';

const approval = (box: boolean) =>
  box
    ? approvedInBox('Without an answer it is saved as a draft.')
    : 'The first call only returns a preview and a confirm code; call again with the code to send.';

const list = (description: string) => ({
  type: 'array',
  items: { type: 'string' },
  maxItems: MAX_RECIPIENTS,
  description: `${description}: one plain email address per entry, with no display name.`,
});
const MESSAGE_ID = { type: 'string', description: 'The ID of the message, exactly as cec_search_mail or cec_read_mail gives it.' };
const TEXT = { type: 'string', maxLength: MAX_TEXT, description: `Plain text${OR_MARKUP}, to go above the earlier message. Web addresses become links.` };

/** cec_reply_mail. It exists only where both sending and reading mail are switched on: see `createApp`. */
export function replyMailTool(graph: GraphClient, box: boolean, signatures: SignatureChoice, attachments: Attachments, textPictures: TextPictures): WriteTool {
  const describe = (how: string, signed: string) =>
    `Replies to one email, to its sender or to all. It goes from the linked account that has the email, with the earlier messages below. ${how} ${signed} At most ${MAX_RECIPIENTS} people in all. ${attachments.takes}${textPictures.takes}`;
  return {
    kind: 'write',
    guarded: true,
    name: 'cec_reply_mail',
    title: 'Email: reply',
    description: describe(approval(box), SIGNED),
    onCard: describe(APPROVED_ON_CARD, UNSIGNED),
    onPage: describe(SENT_ON_PAGE, SIGNED),
    inputOnCard: { ...signatures.input, ...attachments.inputOnCard },
    input: {
      message_id: MESSAGE_ID,
      text: TEXT,
      ...FORMATTED_INPUT,
      ...textPictures.input,
      all: { type: 'boolean', description: 'True to reply to everyone the message went to, false to its sender alone.' },
      cc: list('More people to copy in'),
      bcc: list('People to copy in without the others seeing it'),
      ...attachments.input,
    },
    required: ['message_id', 'text', 'all'],
    problemWith(args, account) {
      const names = ['alias', 'message_id', 'text', 'formatted', ...Object.keys(textPictures.input), 'all', 'cc', 'bcc', ...Object.keys(attachments.input), ...Object.keys(signatures.input)];
      if (Object.keys(args).some((name) => !names.includes(name))) return takesOnly(names, box);
      if (typeof args.all !== 'boolean') return '"all" must be true or false.';
      return problemWithAnswer(args, account, false, attachments, signatures, textPictures);
    },
    plan: (account, args, personId, usesCard) =>
      planAnswer(graph, attachments, textPictures, account, personId, args.all === true ? 'replyAll' : 'reply', args, signatures, usesCard),
  };
}

/** cec_forward_mail. It exists where cec_reply_mail does. */
export function forwardMailTool(graph: GraphClient, box: boolean, signatures: SignatureChoice, attachments: Attachments, textPictures: TextPictures): WriteTool {
  const describe = (how: string, signed: string) =>
    `Forwards one email to other people. It goes from the linked account that has the email, with its files and the earlier messages. ${how} ${signed} At most ${MAX_RECIPIENTS} people in all. ${attachments.takes}${textPictures.takes}`;
  return {
    kind: 'write',
    guarded: true,
    name: 'cec_forward_mail',
    title: 'Email: forward',
    description: describe(approval(box), SIGNED),
    onCard: describe(APPROVED_ON_CARD, UNSIGNED),
    onPage: describe(SENT_ON_PAGE, SIGNED),
    inputOnCard: { ...signatures.input, ...attachments.inputOnCard },
    input: {
      message_id: MESSAGE_ID,
      to: { ...list('The recipients'), minItems: 1 },
      text: TEXT,
      ...FORMATTED_INPUT,
      ...textPictures.input,
      cc: list('People to copy in'),
      bcc: list('People to copy in without the others seeing it'),
      ...attachments.input,
    },
    required: ['message_id', 'to', 'text'],
    problemWith(args, account) {
      const names = ['alias', 'message_id', 'to', 'text', 'formatted', ...Object.keys(textPictures.input), 'cc', 'bcc', ...Object.keys(attachments.input), ...Object.keys(signatures.input)];
      if (Object.keys(args).some((name) => !names.includes(name))) return takesOnly(names, box);
      return problemWithAnswer(args, account, true, attachments, signatures, textPictures);
    },
    plan: (account, args, personId, usesCard) => planAnswer(graph, attachments, textPictures, account, personId, 'forward', args, signatures, usesCard),
  };
}
