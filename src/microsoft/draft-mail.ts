import type { SignatureChoice } from '../accounts/signature-choice.js';
import { quoted } from '../guardrails/shown.js';
import type { ToolResult, WriteTool } from '../tools.js';
import type { Attachments } from './attachments.js';
import type { GraphClient } from './graph.js';
import { FORMATTED_INPUT, MAX_RECIPIENTS, MAX_TEXT, OR_MARKUP, takesOnly } from './input.js';
import { prepareAnswer, problemWithAnswer } from './reply-mail.js';
import { alsoDiffers, prepareEmail, problemWithEmail, type SavedDraft } from './send-mail.js';
import type { TextPictures } from './text-pictures.js';

type Kind = 'new' | 'reply' | 'reply_all' | 'forward';

/** What each kind takes besides cc, bcc and files: what the matching sending tool does, with `kind` in place of `all`. */
const TAKES: Record<Kind, readonly string[]> = {
  new: ['to', 'subject', 'body'],
  reply: ['message_id', 'text'],
  reply_all: ['message_id', 'text'],
  forward: ['message_id', 'to', 'text'],
};

/** How each file went that is in the draft. */
function waysOf({ files, missing }: SavedDraft): string[] {
  const went = files.filter((file) => !missing?.files.includes(file));
  const each = went.map(({ name, ownLink }) => `${quoted(name)} as ${ownLink === undefined ? 'an attached copy' : 'a link to the file, with nobody given access'}`);
  return each.length > 0 ? [`Files: ${each.join('; ')}`] : [];
}

function told(alias: string, draft: SavedDraft, hasSignature: string): ToolResult {
  const { itemIds, people, subject, page, missing, differs } = draft;
  const wrong = missing
    ? // Nobody is asked for a yes here, so the reason of the sending tools does not fit.
      `${missing.text.replace(", and a sharing link is made only after the person's yes.", '. A draft never gets a sharing link, so it has to be added another way.')}${alsoDiffers(differs)}`
    : differs && `${differs} differ from what was asked.`;
  const lists = [
    ['To', people.to],
    ['Cc', people.cc],
    ['Bcc', people.bcc],
  ] as const;
  return {
    itemIds,
    text: `Saved as a draft, not sent. It is in Drafts of "${alias}", where only the person can send it.${hasSignature}${wrong && ` The person must check it first: ${wrong}`}`,
    microsoftText: [
      ...lists.flatMap(([label, list]) => (list.length > 0 ? [`${label}: ${list.join(', ')}`] : [])),
      `Subject: ${subject}`,
      ...waysOf(draft),
      ...(missing ? [missing.microsoftText] : []),
      ...(page === undefined ? [] : [`Open it in Outlook on the web: ${page}`]),
    ].join('\n'),
  };
}

/**
 * cec_draft_mail. It exists only where the approval card and sending are switched on: see `createApp`. It asks
 * for no approval, because it cannot send: it uses only the steps of the sending tools that work an email out and save
 * it. `readsMail` says whether the copy reads mail, without which it saves new emails alone.
 */
export function draftMailTool(
  graph: GraphClient,
  signatures: SignatureChoice,
  attachments: Attachments,
  textPictures: TextPictures,
  readsMail: boolean,
): WriteTool {
  const kinds: readonly Kind[] = readsMail ? ['new', 'reply', 'reply_all', 'forward'] : ['new'];
  const people = (description: string) => ({
    type: 'array',
    items: { type: 'string' },
    maxItems: MAX_RECIPIENTS,
    description: `${description}: one plain email address per entry, with no display name.`,
  });
  const text = (description: string) => ({ type: 'string', maxLength: MAX_TEXT, description });
  return {
    kind: 'write',
    guarded: false,
    name: 'cec_draft_mail',
    title: 'Email: save a draft',
    description: `Saves one complete email as a draft and never sends it. It goes to Drafts of a linked account${readsMail ? ': a new one, a reply, a reply to all or a forward' : ''}. A new email gets the account's signature if it has one${readsMail ? '; a reply, a reply to all and a forward start without one' : ''}. This tool asks for no approval. Use it only when the person asks for a draft. To send an email use the sending tools. At most ${MAX_RECIPIENTS} people and 10 files, 25 MB in all.${textPictures.takes}`,
    input: {
      kind: { type: 'string', enum: [...kinds], description: 'What to save. Each kind takes what the matching sending tool takes.' },
      ...(readsMail
        ? {
            message_id: { type: 'string', description: 'For a reply or a forward: the ID of the message, exactly as cec_search_mail or cec_read_mail gives it.' },
            text: text(`For a reply or a forward: plain text${OR_MARKUP}, to go above the earlier message.`),
          }
        : {}),
      to: people(readsMail ? 'For a new email or a forward, the recipients' : 'The recipients'),
      cc: people('People to copy in'),
      bcc: people('People to copy in without the others seeing it'),
      subject: { type: 'string', description: 'For a new email: one line of text.' },
      body: text(`For a new email: plain text${OR_MARKUP}.`),
      ...FORMATTED_INPUT,
      ...textPictures.input,
      ...attachments.input,
      ...attachments.inputInDraft,
      ...signatures.input,
      ...('share_large_files' in attachments.input
        ? { share_large_files: { type: 'boolean', description: 'Changes nothing here: a draft never gets a sharing link. On a work account a file from the work area or a link that does not fit is left out and named. Any other files over 25 MB are refused.' } }
        : {}),
    },
    required: ['kind'],
    problemWith({ kind: given, ...args }, account) {
      const kind = kinds.find((each) => each === given);
      if (!kind) return `"kind" must be ${kinds.length > 1 ? `one of ${kinds.join(', ')}` : 'new'}.`;
      const names = [...TAKES[kind], 'formatted', ...Object.keys(textPictures.input), 'cc', 'bcc', ...Object.keys(attachments.input), ...Object.keys(signatures.input)];
      if (Object.keys(args).some((name) => !names.includes(name))) {
        return takesOnly(['alias', 'kind', ...names], true).replace('This', `With "${kind}" this`);
      }
      // It changes nothing here, so it is not refused for a personal account either.
      const { share_large_files: share, ...rest } = args;
      if (share !== undefined && typeof share !== 'boolean') return '"share_large_files" must be true or false.';
      return kind === 'new' ? problemWithEmail(rest, account, true, attachments, signatures, textPictures) : problemWithAnswer(rest, account, kind === 'forward', attachments, signatures, textPictures);
    },

    async plan(account, { kind, ...args }, personId) {
      // As on the card for the same kind.
      const picked = signatures.pick(account, args.signature, kind !== 'new');
      const { signature } = picked;
      const prepared =
        kind === 'new'
          ? await prepareEmail(graph, attachments, textPictures, account, personId, args, signature, 'draft')
          : await prepareAnswer(graph, attachments, textPictures, account, personId, kind === 'reply_all' ? 'replyAll' : (kind as 'reply' | 'forward'), args, signature, 'draft');
      if ('refused' in prepared) return prepared;
      return {
        itemIds: 'answer' in prepared ? [prepared.answer.original.id] : [],
        summary: `save 1 draft in "${account.alias}"`,
        run: async (context) => told(account.alias, await prepared.save(context), signatures.says(picked)),
      };
    },
  };
}
