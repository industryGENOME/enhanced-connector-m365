import type { LinkedAccount } from '../accounts/store.js';
import { BUSY, BUSY_REASON } from '../busy.js';
import { quoted } from '../guardrails/shown.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { NotBegun, ToolFailure, type Refusal, type RunContext, type ToolResult, type WriteTool } from '../tools.js';
import { CopyNotWritten } from '../guardrails/audit-copy.js';
import { whyNot } from './copy-move.js';
import { dayAndTime } from './create-event.js';
import { fewAtATime } from './drive.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { problemWithFolderId, problemWithMessageIds, takesOnly } from './input.js';
import { folderLooker, inOneLine, problemWithMailbox, type MailFolder } from './mail-folders.js';
import { authorOf, messageIdOf, messagePath, READ_PERMISSIONS, subjectOf, type Message } from './mail.js';

/** More at once need the card, and more than the second not even that. */
const MAX_DIRECT = 10;
const MAX_ON_CARD = 50;
const FIELDS = '$select=id,subject,from,receivedDateTime,parentFolderId';

const count = (messages: readonly unknown[]) => `${messages.length} email${messages.length === 1 ? '' : 's'}`;

/** What is about to be done, once everything has been looked at. */
interface Looked {
  pass: string;
  folder: MailFolder;
  messages: Message[];
}

/** Looks at the folder and at every email, or says why none of them is moved. */
async function look(graph: GraphClient, personId: string, account: LinkedAccount, ids: readonly string[], folderId: string): Promise<Looked | Refusal> {
  const pass = await graph.passFor(personId, account, READ_PERMISSIONS, 'Nothing was done.');
  try {
    const folders = await folderLooker(graph, pass);
    const folder = await folders.target(folderId);
    if ('refused' in folder) return folder;
    const found = await fewAtATime(ids, async (id): Promise<Message | undefined> => {
      try {
        return (await (await graph.request(pass, 'GET', `${messagePath(id)}?${FIELDS}`)).json()) as Message;
      } catch (error) {
        if (error instanceof GraphError && error.status === 404) return undefined;
        throw error;
      }
    });
    const messages: Message[] = [];
    for (const [index, message] of found.entries()) {
      const refuse = (why: string): Refusal => ({ refused: `Entry ${index + 1} of "message_ids" ${why}.` });
      if (!message) return refuse('is not in the mailbox any more, or never was');
      const id = messageIdOf(message);
      if (messages.some((other) => other.id === id)) return refuse('is the same email as an earlier one');
      if (typeof message.parentFolderId !== 'string' || !message.parentFolderId) throw new GraphError('Microsoft Graph did not say where an email is');
      const why = await folders.whyNotOutOf(message.parentFolderId, folder);
      if (why !== undefined) return refuse(why);
      messages.push(message);
    }
    return { pass, folder, messages };
  } catch (error) {
    throw new NotBegun('Microsoft did not give what the connector has to look at first. Nothing was done.', reasonOf(error));
  }
}

/** The ID after the move. The email is moved also where Microsoft does not give one, so that is no failure. */
async function newIdOf(moved: Response): Promise<string | undefined> {
  try {
    const { id } = (await moved.json()) as { id?: unknown };
    return typeof id === 'string' && id ? id : undefined;
  } catch {
    return undefined;
  }
}

/** Moves one email after the other. It ends at the first that fails, where after a 429 that is the second try. */
async function moveAll(graph: GraphClient, { alias }: LinkedAccount, { pass, folder, messages }: Looked, { saveItemIds }: RunContext): Promise<ToolResult> {
  const ids = messages.map(messageIdOf);
  const moved: (string | undefined)[] = [];
  const allIds = () => [...new Set([...ids, ...moved.filter((id) => id !== undefined), folder.id])];
  const where = `in the mailbox of "${alias}"`;
  const titleOf = (message: Message, index: number) => `${index + 1}. ${subjectOf(message)}`;
  const describe = (stateOf: (index: number) => string) =>
    messages
      .map((message, index) =>
        [titleOf(message, index), `State: ${stateOf(index)}`, `Message ID: ${onOneLine((index < moved.length ? moved[index] : ids[index]) ?? 'not given')}`].join('\n'),
      )
      .join('\n\n');
  for (const [at, id] of ids.entries()) {
    try {
      const answer = await graph.request(pass, 'POST', `${messagePath(id)}/move`, { destinationId: folder.id });
      moved.push(await newIdOf(answer));
    } catch (error) {
      const isBusy = error instanceof GraphError && error.status === 429;
      if (isBusy && at === 0) throw new NotBegun(BUSY, BUSY_REASON);
      const { isCertain } = whyNot(error);
      const refused = isBusy ? 'Microsoft was busy' : 'Microsoft refused it';
      const why = isCertain ? refused : 'Microsoft did not say whether it was done';
      const stateOf = (index: number) => (index < at ? 'moved' : index === at ? why : 'not begun');
      // Where not even the first was moved, or may have been, it is certain that nothing was changed.
      const Failure = at === 0 && isCertain ? NotBegun : ToolFailure;
      throw new Failure(
        [
          `${at} of ${count(ids)} ${at === 1 ? 'is' : 'are'} moved. It ended at the next one: ${why}.`,
          ...(isCertain ? [] : ['Look at the mail folders before you do anything more.']),
          'Nothing is tried again by itself.',
        ].join(' '),
        `filing mail ended early: ${reasonOf(error)}`,
        describe(stateOf),
      );
    }
    const done = moved.length;
    // At once, so that a crash on the way leaves both IDs of an email that has another one now. After the last one the end of the row has them.
    if (moved[at] === id || done === ids.length) continue;
    try {
      await saveItemIds(allIds());
    } catch (error) {
      if (!(error instanceof CopyNotWritten)) throw error;
      // What is moved is moved, and the next one is not begun.
      throw new ToolFailure(
        `${done} of ${count(ids)} ${done === 1 ? 'is' : 'are'} moved. The next one was not begun: the audit log cannot be written. Nothing is tried again by itself.`,
        `filing mail ended early: ${reasonOf(error)}`,
        describe((index) => (index < done ? 'moved' : 'not begun')),
      );
    }
  }
  const isSame = moved.every((id, index) => id === ids[index]);
  return {
    itemIds: allIds(),
    // The IDs themselves are wrapped, and after a press on the card Claude is given only these words.
    text: `Moved ${count(ids)} into the folder ${where}.${isSame ? '' : ' Some have another message ID now: use the new ones, or search for the emails again.'}`,
    microsoftText: [
      `To the folder: ${inOneLine(folder.names)}`,
      ...messages.map((message, index) => `${titleOf(message, index)}\nMessage ID: ${onOneLine(moved[index] ?? 'not given')}`),
    ].join('\n\n'),
  };
}

/** When it was received, for the card. Microsoft gives it in UTC. */
function receivedOn({ receivedDateTime }: Message): string {
  const time = typeof receivedDateTime === 'string' ? Date.parse(receivedDateTime) : NaN;
  return Number.isNaN(time) ? 'date not given' : `${dayAndTime(new Date(time).toISOString().slice(0, 16))} UTC`;
}

const inputOf = (least: number, most: number) => ({
  message_ids: {
    type: 'array',
    items: { type: 'string' },
    minItems: least,
    maxItems: most,
    description: 'The emails to move, each by its message ID exactly as cec_search_mail or cec_read_mail gives it.',
  },
  folder_id: { type: 'string', description: 'The folder they go to: its ID exactly as cec_list_mail_folders gives it. Never a name.' },
});
const LIMITS =
  'It never moves mail into Deleted Items, Junk, Drafts, Sent Items or Outbox, or out of the last three, and it deletes nothing. It ends at the first email that fails and says which were moved.';

const isTooMany = (ids: unknown, most: number) => Array.isArray(ids) && ids.length > most;
const TOO_MANY = `One call moves at most ${MAX_ON_CARD} emails.`;

/** What is wrong with the arguments, or undefined. `wrongCount` says so for a number of emails that the tool does not take. */
function problemWith({ message_ids: ids, folder_id: folderId, ...others }: Record<string, unknown>, account: LinkedAccount, wrongCount: (ids: unknown[]) => string | undefined) {
  const problem = problemWithMailbox(account);
  if (problem !== undefined) return problem;
  if (Object.keys(others).length > 0) return takesOnly(['alias', 'message_ids', 'folder_id'], true);
  if (isTooMany(ids, MAX_ON_CARD)) return TOO_MANY;
  return problemWithMessageIds(ids) ?? wrongCount(ids as unknown[]) ?? problemWithFolderId(folderId);
}

/** cec_file_mail, without a card. It exists only on a copy where the mailbox tools are switched on: see `createApp`. */
export function fileMailTool(graph: GraphClient): WriteTool {
  return {
    kind: 'write',
    guarded: false,
    name: 'cec_file_mail',
    title: 'Email: file in a folder',
    description: `Moves up to ${MAX_DIRECT} emails into a mail folder of the same account. It is done at once, and only into a folder that is there. ${LIMITS} For more emails there is cec_file_many_mails, where the person approves on a card. The answer gives the message ID that each email has after the move.`,
    input: inputOf(1, MAX_DIRECT),
    required: ['message_ids', 'folder_id'],
    problemWith: (args, account) =>
      problemWith(args, account, (ids) =>
        ids.length > MAX_DIRECT ? `This tool moves at most ${MAX_DIRECT} emails at once. The tool for more is cec_file_many_mails, where the person approves on a card.` : undefined,
      ),
    async plan(account, args, personId) {
      const { message_ids: ids, folder_id: folderId } = args as { message_ids: string[]; folder_id: string };
      const looked = await look(graph, personId, account, ids, folderId);
      if ('refused' in looked) return looked;
      return {
        // Without the folder, which is not one of the items that the bulk limit counts.
        itemIds: looked.messages.map(messageIdOf),
        summary: `move ${count(ids)} into a folder in the mailbox of "${account.alias}"`,
        run: (context) => moveAll(graph, account, looked, context),
      };
    },
  };
}

/** cec_file_many_mails, by the card or the approval page alone. It is there where cec_file_mail is. */
export function fileManyMailsTool(graph: GraphClient): WriteTool {
  const description = `Moves ${MAX_DIRECT + 1} to ${MAX_ON_CARD} emails into a mail folder of the same account. This call only prepares it: a card in the chat shows the folder and every email to the person, who moves them or leaves them there. ${LIMITS} For up to ${MAX_DIRECT} emails there is cec_file_mail.`;
  return {
    kind: 'write',
    guarded: true,
    isCardOnly: true,
    name: 'cec_file_many_mails',
    title: 'Email: file many in a folder',
    description,
    onCard: description,
    input: inputOf(MAX_DIRECT + 1, MAX_ON_CARD),
    required: ['message_ids', 'folder_id'],
    problemWith: (args, account) =>
      problemWith(args, account, (ids) =>
        ids.length <= MAX_DIRECT ? `This tool moves ${MAX_DIRECT + 1} to ${MAX_ON_CARD} emails. The tool for fewer is cec_file_mail.` : undefined,
      ),
    async plan(account, args, personId) {
      const { message_ids: ids, folder_id: folderId } = args as { message_ids: string[]; folder_id: string };
      const looked = await look(graph, personId, account, ids, folderId);
      if ('refused' in looked) return looked;
      const { folder, messages } = looked;
      const action = `ove ${count(ids)} into a folder in the mailbox of "${account.alias}"`;
      return {
        itemIds: messages.map(messageIdOf),
        summary: `m${action}`,
        // The folder itself, and where each email is now: a press after any of it changed does nothing.
        boundIds: [folder.id, ...messages.map(({ parentFolderId }) => String(parentFolderId))],
        shown: {
          action: `M${action}`,
          facts: [
            ['Folder', quoted(inOneLine(folder.names))],
            ...messages.map((message, index) => [`Email ${index + 1}`, `${quoted(subjectOf(message))}, from ${quoted(authorOf(message))}, ${receivedOn(message)}`] as const),
          ],
          fileChange: 'fileMail',
          count: ids.length,
        },
        cardTitle: `Move these ${ids.length} emails?`,
        run: (context) => moveAll(graph, account, looked, context),
      };
    },
  };
}
