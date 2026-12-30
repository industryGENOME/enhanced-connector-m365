import { CopyNotWritten } from '../guardrails/audit-copy.js';
import { choicesOnCard, exactSignature, signatureFact, type PickedSignature, type SignatureChoice } from '../accounts/signature-choice.js';
import { nodeOnCard, picturesSize, signatureOnCard, type Signature } from '../accounts/signature.js';
import type { LinkedAccount } from '../accounts/store.js';
import type { EmailOnCard, Shown } from '../guardrails/shown.js';
import { DraftStays, ToolFailure, type Refusal, type RunContext, type ToolResult, type WriteTool } from '../tools.js';
import { attachedOf, filesFact, linkedOf, otherAliasOf, writtenLines, writtenOf, type Attachments, type FoundFile, type Missing } from './attachments.js';
import { outlookAddress } from './file-client.js';
import { filesOnCard, isAllInside, textWithOwnLinks, type For } from './file-ways.js';
import { idOf, reasonOf, type GraphClient } from './graph.js';
import {
  APPROVED_ON_CARD,
  approvedInBox,
  FORMATTED_INPUT,
  OR_MARKUP,
  SENT_ON_PAGE,
  MAX_RECIPIENTS,
  MAX_TEXT,
  problemWithBody,
  problemWithRecipients,
  problemWithSubject,
  takesOnly,
} from './input.js';
import { composed, lookOf } from './mail-body.js';
import { formattedForPerson, problemWithFormatting } from './markup.js';
import { countOf, fileNameOf, FILES, messagePath, recipientFields, sameNames, shownPeople, type Message, type Recipients } from './mail.js';
import { sendWithLinks, textWithLinks, type SharedFile } from './sharing-links.js';
import { bothMissing, picturesShown, type TextPicture, type TextPictures } from './text-pictures.js';

/** GP-07 for a work account; GP-29 for the personal one. All that saving a draft needs. */
const DRAFT_PERMISSIONS = ['Mail.ReadWrite'];
/** With GP-08 and GP-30. */
const PERMISSIONS = [...DRAFT_PERMISSIONS, 'Mail.Send'];

interface Email extends Recipients {
  subject: string;
  /** With the plain links below it. */
  body: string;
  /** The text without those links, where it is markup. */
  formatted?: string;
  /** Those between its lines. */
  pictures: readonly TextPicture[];
  signature?: Signature;
  files: readonly FoundFile[];
}

/** What is wrong with the arguments, or undefined. Never repeats any of the text it was given. */
export function problemWithEmail(
  args: Record<string, unknown>,
  account: LinkedAccount,
  box: boolean,
  { input, problemWith: problemWithFiles }: Attachments,
  signatures: SignatureChoice,
  pictures: TextPictures,
): string | undefined {
  const { to, cc, bcc, subject, body, attachments, share_large_files: share } = args;
  const names = ['alias', 'to', 'cc', 'bcc', 'subject', 'body', 'formatted', ...Object.keys(pictures.input), ...Object.keys(input), ...Object.keys(signatures.input)];
  if (Object.keys(args).some((name) => !names.includes(name))) return `${takesOnly(names, box)} It has no HTML or sending as someone else.`;
  return (
    problemWithRecipients({ to, cc, bcc }, true) ??
    problemWithSubject(subject) ??
    problemWithBody(body) ??
    problemWithFormatting(args.formatted, String(body)) ??
    pictures.problemWith(args.pictures, args.formatted, String(body)) ??
    problemWithFiles(attachments, share, account) ??
    signatures.problemWith(account, args.signature)
  );
}

/**
 * Makes the draft, adds the files and, if there are any, reads their names back. Gives its ID, which is in the
 * audit row by then, and what is wrong with its files, if anything is. `shared` are the links made for it, or
 * undefined for a draft that nobody said yes to: it gets none.
 */
async function makeDraft(
  graph: GraphClient,
  attachments: Attachments,
  textPictures: TextPictures,
  passes: { mail: string; files?: string; other?: string },
  email: Email,
  shared: readonly SharedFile[] | undefined,
  { saveItemIds }: RunContext,
): Promise<{ id: string; page?: string; missing?: Missing; hasAllPictures: boolean; differs: boolean }> {
  const { subject, signature, files } = email;
  const body = textWithLinks(email.body, shared ?? []);
  const pass = passes.mail;
  const { toRecipients, ccRecipients, bccRecipients } = recipientFields(email);
  // Without a signature or formatting it stays the plain text it is.
  const signed = signature || email.formatted !== undefined ? composed(body, signature, email.formatted, email.pictures) : undefined;
  const draft = await graph.request(pass, 'POST', '/me/messages', {
    subject,
    body: signed ? { contentType: 'HTML', content: signed.html } : { contentType: 'Text', content: body },
    toRecipients,
    ...(ccRecipients.length > 0 ? { ccRecipients } : {}),
    ...(bccRecipients.length > 0 ? { bccRecipients } : {}),
    ...(signed && signed.pictures.length > 0 ? { attachments: signed.pictures } : {}),
  });
  const { webLink } = (await draft.clone().json()) as Message;
  const page = outlookAddress(webLink);
  const id = await idOf(draft);
  await saveItemIds([id]);
  const pictureMissing = await textPictures.add(pass, id, email.pictures, signed?.inline ?? []);
  const missing = bothMissing(pictureMissing, await attachments.add(passes, id, files, shared !== undefined));
  const hasAllPictures = !pictureMissing;
  const attached = attachedOf(files);
  if (missing || attached.length + email.pictures.length === 0) return { id, page, missing, hasAllPictures, differs: false };
  const made = (await (await graph.request(pass, 'GET', `${messagePath(id)}?$select=id&${FILES}`)).json()) as Message;
  const there = Array.isArray(made.attachments) && made['attachments@odata.nextLink'] === undefined ? made.attachments : [];
  const approved = [...(signed?.pictures ?? []), ...(signed?.inline ?? []), ...attached].map(({ name }) => name);
  return { id, page, hasAllPictures, differs: !sameNames(there.map(fileNameOf), approved) };
}

/** A draft that was saved and not sent, for whoever tells of it. */
export interface SavedDraft {
  itemIds: string[];
  people: Recipients;
  subject: string;
  /** Where it opens in Outlook on the web, if Microsoft gave an address the connector knows. */
  page?: string;
  /** Those that Claude asked for, as they were to go. */
  files: readonly FoundFile[];
  missing?: Missing;
  /** The parts that read back differently, or an empty text. */
  differs: string;
}

/**
 * Works a new email out, and gives the way to save it as a draft. Nothing here can send it. With `use`
 * "draft" it will only ever be a draft, which gets no sharing link: a file that is too large is left out.
 */
export async function prepareEmail(
  graph: GraphClient,
  attachments: Attachments,
  textPictures: TextPictures,
  account: LinkedAccount,
  personId: string,
  args: Record<string, unknown>,
  signature: Signature | undefined,
  use: For,
): Promise<{ email: Email; save(context: RunContext): Promise<SavedDraft> } | Refusal> {
  const { to, cc = [], bcc = [], subject, body } = args as unknown as Omit<Email, 'cc' | 'bcc'> & Partial<Recipients>;
  const pictures = await textPictures.find(account, personId, args.pictures);
  if ('refused' in pictures) return pictures;
  const found = await attachments.find(account, personId, args.attachments, use);
  if ('refused' in found) return found;
  const people = { to, cc, bcc };
  const going = attachments.route(account, [picturesSize(signature), ...pictures.map(({ size }) => size)], found, people, args.share_large_files, use);
  if ('refused' in going) return going;
  // Only a card shows them, and a draft on request has none.
  const files = use === 'draft' ? going : await attachments.withWarnings(account, personId, going, people);
  const email: Email = { ...people, subject, body: textWithOwnLinks(body, files), formatted: args.formatted === true ? body : undefined, pictures, signature, files };
  return {
    email,
    async save(context) {
      const pass = await graph.passFor(context.personId, account, DRAFT_PERMISSIONS, 'Nothing was sent.');
      const filePasses = await attachments.passesFor(account, context.personId, attachedOf(files));
      try {
        const { id, differs, hasAllPictures, ...made } = await makeDraft(graph, attachments, textPictures, { mail: pass, ...filePasses }, email, undefined, context);
        // Where one is missing the same call can be made again, and needs all of them.
        if (hasAllPictures) await textPictures.used(pictures);
        return { ...made, itemIds: [id], people: email, subject, files, differs: differs ? 'the files' : '' };
      } catch (error) {
        throw new ToolFailure('Nothing was sent. Saving the draft did not finish: look in Drafts before trying again.', reasonOf(error));
      }
    },
  };
}

export const alsoDiffers = (differs: string) => (differs ? ` Besides, ${differs} differ from what was asked.` : '');

/**
 * Why an email was not sent after the yes, though its draft was made: files that are missing from it, and any other
 * part that reads back differently.
 */
export function notSent(alias: string, missing: Missing | undefined, differs: string): DraftStays {
  const stays = `stays in Drafts of "${alias}", where the person can check it, and then send or delete it.`;
  const again = 'Do not try again without asking the person.';
  return missing
    ? new DraftStays(`Nothing was sent. The draft ${stays} ${missing.text}${alsoDiffers(differs)} ${again}`, `files are missing from the draft${differs && `, and it reads back differently: ${differs}`}`, missing.microsoftText)
    : new DraftStays(
        `Nothing was sent. The draft that Microsoft made is not what the person approved: ${differs} differ. It ${stays} ${again}`,
        `the draft reads back differently: ${differs}`,
      );
}

/** The same where the audit log did not take the line with the draft's ID, so that sending was never asked for. */
export const notLogged = (alias: string) =>
  new DraftStays(
    `Nothing was sent: the audit log cannot be written. The draft stays in Drafts of "${alias}", where the person can check it, and then send or delete it. Do not try again without asking the person.`,
    'the audit log took no line for the draft',
  );

/**
 * What Claude is told of an email that was saved instead of sent, and the person on the card. `hasSignature` says
 * which signature it has, where that is to be said.
 */
export function waitsInDrafts(alias: string, { itemIds, missing, differs }: SavedDraft, hasSignature: string): ToolResult {
  const waits = `Nothing was sent. The email waits in Drafts of "${alias}", where the person can send it. Do not try again: that would make another draft.${hasSignature}`;
  if (missing) {
    return {
      itemIds,
      text: `${waits} The person must check it first. ${missing.text}${alsoDiffers(differs)}`,
      microsoftText: missing.microsoftText,
      check: `Check it before you send it: it is not complete. ${missing.microsoftText}.${alsoDiffers(differs)}`,
    };
  }
  if (!differs) return { itemIds, text: waits };
  return {
    itemIds,
    text: `${waits} The person must check it first: ${differs} differ from what was asked.`,
    check: `Check it before you send it: ${differs} differ from what you were shown.`,
  };
}

/** For the preview with a code, which gives the markup as it was written. */
export const FORMATTING_ON = 'Formatting: on';
/** What the pages need to know of a formatted text. */
export const formattingShown = (formatted: string | undefined, pictures: readonly TextPicture[]): Pick<Shown, 'isFormatted' | 'note'> =>
  formatted === undefined ? {} : { isFormatted: true, note: formattedForPerson(formatted, pictures).note };

/** An email on the approval card. `large` files stand in the text as well, as they will in the email. */
export function emailOnCard(
  account: LinkedAccount,
  people: Recipients,
  text: string,
  picked: PickedSignature,
  files: readonly FoundFile[],
  formatted: string | undefined,
  pictures: readonly TextPicture[],
): EmailOnCard {
  // Of a formatted email only the lines below it are text: the rest is in `formatted`.
  const asText = (all: string) => (formatted === undefined ? all : all.slice(formatted.length).replace(/^\n+/, ''));
  return {
    // Not even that there is no signature: the part with the choices says that.
    facts: [],
    text: asText(textWithLinks(text, linkedOf(files))),
    draftText: linkedOf(files).length > 0 ? asText(text) : undefined,
    formatted: formatted === undefined ? undefined : formattedOnCard(formatted, pictures),
    signature: picked.signature && signatureOnCard(picked.signature),
    signatures: choicesOnCard(picked),
    files: filesOnCard(files, isAllInside(account, people)),
  };
}

function formattedOnCard(formatted: string, pictures: readonly TextPicture[]): NonNullable<EmailOnCard['formatted']> {
  const { parts, note } = formattedForPerson(formatted, pictures);
  return { parts: parts.map((part) => ({ ...part, node: nodeOnCard(part.node) })), note };
}

/**
 * cec_send_mail. It exists only on a copy where sending is switched on: see `createApp`. `box` says
 * whether the person approves in the connector's own box, and `signatures` which of the
 * person's signatures goes with an email.
 */
export function sendMailTool(
  graph: GraphClient,
  box: boolean,
  signatures: SignatureChoice,
  attachments: Attachments,
  textPictures: TextPictures,
): WriteTool {
  const approval = box
    ? approvedInBox('Without an answer it is saved as a draft.')
    : 'The first call only returns a preview and a confirm code; call again with the code to send.';
  const describe = (how: string) =>
    `Sends one new email. It goes from a linked account, with the account's signature if it has one. ${how} At most ${MAX_RECIPIENTS} people in all. ${attachments.takes}${textPictures.takes} No HTML or sending as someone else.`;
  return {
    kind: 'write',
    guarded: true,
    name: 'cec_send_mail',
    title: 'Email: send',
    description: describe(approval),
    onCard: describe(APPROVED_ON_CARD),
    onPage: describe(SENT_ON_PAGE),
    inputOnCard: { ...signatures.input, ...attachments.inputOnCard },
    input: {
      to: {
        type: 'array',
        items: { type: 'string' },
        minItems: 1,
        maxItems: MAX_RECIPIENTS,
        description: 'The recipients: one plain email address per entry, with no display name.',
      },
      cc: { type: 'array', items: { type: 'string' }, maxItems: MAX_RECIPIENTS, description: 'People to copy in, as in "to".' },
      bcc: {
        type: 'array',
        items: { type: 'string' },
        maxItems: MAX_RECIPIENTS,
        description: 'People to copy in without the others seeing it, as in "to".',
      },
      subject: { type: 'string', description: 'One line of text.' },
      body: { type: 'string', maxLength: MAX_TEXT, description: `Plain text${OR_MARKUP}.` },
      ...FORMATTED_INPUT,
      ...textPictures.input,
      ...attachments.input,
    },
    required: ['to', 'subject', 'body'],
    problemWith: (args, account) => problemWithEmail(args, account, box, attachments, signatures, textPictures),

    /** Contacts nobody unless there are files to look up: the rest of the preview is made from the arguments alone. */
    async plan(account, args, personId, usesCard) {
      const picked = signatures.pick(account, args.signature);
      const { signature } = picked;
      const prepared = await prepareEmail(graph, attachments, textPictures, account, personId, args, signature, usesCard ? 'card' : 'box');
      if ('refused' in prepared) return prepared;
      const { email, save } = prepared;
      const { to, cc, bcc, subject, body, formatted, pictures, files } = email;
      const large = linkedOf(files);
      const listed = filesFact(files);
      const count = countOf(email);
      const recipients = `${count} recipient${count === 1 ? '' : 's'}`;
      return {
        itemIds: [],
        fromAlias: otherAliasOf(files),
        summary: `send 1 email from "${account.alias}" to ${recipients}`,
        // Not Microsoft's text, but wrapped like it, so that a code hidden in it is cancelled.
        microsoftText: [
          `To: ${to.join(', ')}`,
          ...(cc.length > 0 ? [`Cc: ${cc.join(', ')}`] : []),
          ...(bcc.length > 0 ? [`Bcc: ${bcc.join(', ')}`] : []),
          `Subject: ${subject}`,
          ...(files.length > 0 ? [listed.join(': ')] : []),
          ...(signature ? ['Signature: added'] : []),
          ...(formatted === undefined ? [] : [FORMATTING_ON]),
          `Body:\n${body}`,
          ...writtenLines(files),
        ].join('\n'),
        // What is shown says only that there is a signature, and of a file its name and size. The yes is for that
        // very signature, and for each file as it is now.
        ...(signature || files.length + pictures.length > 0
          ? { boundIds: [exactSignature(picked), ...files.map(({ exact, size }) => JSON.stringify([exact, size])), ...pictures.map(({ exact }) => exact)] }
          : {}),
        shown: {
          action: `Send 1 email from "${account.alias}"`,
          people: shownPeople(email),
          subject,
          facts: [listed, signatureFact(picked)],
          text: body,
          look: lookOf(textWithLinks(body, large), signature, formatted, pictures),
          ...picturesShown(pictures, signature, (at) => lookOf(textWithLinks(body, large), signature, formatted, pictures, at)),
          isPlain: !signature && large.length === 0 && formatted === undefined,
          ...formattingShown(formatted, pictures),
          written: writtenOf(files),
          onCard: emailOnCard(account, email, body, picked, files, formatted, pictures),
        },
        cardTitle: 'Send this email?',
        kind: 'email',
        async run(context) {
          const pass = await graph.passFor(context.personId, account, PERMISSIONS, 'Nothing was sent.');
          const filePasses = await attachments.passesFor(account, context.personId, files);
          return sendWithLinks(graph, filePasses.files, { alias: account.alias, people: email, large, itemIds: [] }, context, async (shared, inner) => {
            try {
              // A draft first, because Microsoft's one-step send gives no message ID.
              const { id, missing, differs } = await makeDraft(graph, attachments, textPictures, { mail: pass, ...filePasses }, email, shared, inner);
              if (missing || differs) throw notSent(account.alias, missing, differs ? 'the files' : '');
              await graph.request(pass, 'POST', `${messagePath(id)}/send`);
              await textPictures.used(pictures);
              return {
                itemIds: [id],
                text: `Microsoft accepted the message from "${account.alias}" to ${recipients}. That does not mean it was delivered.`,
              };
            } catch (error) {
              if (error instanceof ToolFailure) throw error;
              if (error instanceof CopyNotWritten) throw notLogged(account.alias);
              throw new ToolFailure(
                'Sending did not finish. The message may or may not have gone: check Sent Items and Drafts before trying again.',
                reasonOf(error),
              );
            }
          });
        },
        saveDraft: async (context) => waitsInDrafts(account.alias, await save(context), signatures.says(picked)),
      };
    },
  };
}
