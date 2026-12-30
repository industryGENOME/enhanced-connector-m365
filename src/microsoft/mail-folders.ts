import type { LinkedAccount } from '../accounts/store.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { ToolFailure, type ReadTool, type Refusal } from '../tools.js';
import { problemWithPart } from './calendar.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { takesOnly } from './input.js';
import { listMessages, READ_PERMISSIONS } from './mail.js';

const PER_PART = 100;
const PAGE_SIZE = 100;
/** The most lists of folders in one call, one for each folder with others inside. Our own choice of number. */
const MAX_LISTS = 100;
/** The most folders inside each other. Outlook takes 300, but nobody has them, and a ring must come to an end. */
const MAX_DEPTH = 30;
const LIST_FIELDS = '$select=id,displayName,childFolderCount,totalItemCount,unreadItemCount';
const FIELDS = '$select=id,displayName,parentFolderId,isHidden';

/** Microsoft's own names of the folders that nothing is moved into. They are the same in every language. */
const NEVER_INTO = ['deleteditems', 'junkemail', 'drafts', 'sentitems', 'outbox'] as const;
/** Those that nothing is moved out of. */
const NEVER_OUT_OF: readonly string[] = ['drafts', 'sentitems', 'outbox'];
const TOP = 'msgfolderroot';

type Folder = Record<string, unknown>;

export function problemWithMailbox({ type }: LinkedAccount): string | undefined {
  return type === 'personal' ? 'The mailbox tools are for work accounts only.' : undefined;
}

const folderPath = (id: string) => `/me/mailFolders/${encodeURIComponent(id)}`;

function folderIdOf({ id }: Folder): string {
  if (typeof id !== 'string' || !id) throw new GraphError('Microsoft Graph gave a mail folder without an ID');
  return id;
}

/** From Microsoft, so only ever shown wrapped or `quoted`. */
const nameOf = ({ displayName }: Folder) => (typeof displayName === 'string' && onOneLine(displayName)) || '(no name)';
/** The names from the top down, as one line. */
export const inOneLine = (names: readonly string[]) => names.join(' > ');

/** A folder that mail can be moved into. */
export interface MailFolder {
  id: string;
  /** Its name, after those of the folders it is in. */
  names: string[];
}

/** Looks folders up for one call. Each is asked for once. Any answer that is not clear throws, so that nothing is moved. */
export async function folderLooker(graph: GraphClient, pass: string) {
  /** By the ID or name that was asked for. Undefined where there is no such folder. */
  const known = new Map<string, Promise<Folder | undefined>>();
  const look = (id: string) => {
    const asked = known.get(id) ?? ask(id);
    known.set(id, asked);
    return asked;
  };
  const ask = async (id: string): Promise<Folder | undefined> => {
    try {
      return (await (await graph.request(pass, 'GET', `${folderPath(id)}?${FIELDS}`)).json()) as Folder;
    } catch (error) {
      if (error instanceof GraphError && error.status === 404) return undefined;
      throw error;
    }
  };
  // Microsoft names them here and nowhere in the folder itself. Every mailbox has all of them, so one that is missing is
  // not taken as a good sign: without it nobody could tell that a folder is that one.
  const fixed = new Map<string, string>();
  for (const name of [...NEVER_INTO, TOP]) {
    const found = await look(name);
    if (!found) throw new GraphError('Microsoft Graph did not say which are the fixed mail folders');
    fixed.set(folderIdOf(found), name);
  }

  /**
   * The folder and those it is in, from itself up to the top, and which of the fixed ones it is or is in. Undefined where
   * it is not below the top, as with the folders that keep what was deleted for good, or a part of the way is hidden.
   */
  const wayUp = async (first: string): Promise<{ way: Folder[]; within: string | undefined } | undefined> => {
    const way: Folder[] = [];
    let within: string | undefined;
    for (let id = first; way.length < MAX_DEPTH; ) {
      const found = await look(id);
      if (!found) return undefined;
      const mark = fixed.get(folderIdOf(found));
      if (mark === TOP) return way.length > 0 ? { way, within } : undefined;
      if (found.isHidden === true) return undefined;
      within ??= mark;
      way.push(found);
      if (typeof found.parentFolderId !== 'string' || !found.parentFolderId) throw new GraphError('Microsoft Graph did not say where a mail folder is');
      id = found.parentFolderId;
    }
    throw new GraphError('Microsoft Graph gave mail folders inside each other without an end');
  };

  return {
    /** The folder with this ID, or why nothing may be moved into it. */
    async target(id: string): Promise<MailFolder | Refusal> {
      if (!(await look(id))) return { refused: 'There is no folder with this ID in the mailbox. cec_list_mail_folders gives those that are there.' };
      const up = await wayUp(id);
      if (!up) return { refused: 'This is not one of the mail folders that cec_list_mail_folders gives, so nothing is moved into it.' };
      if (up.within !== undefined) return { refused: 'This tool never moves mail into Deleted Items, Junk, Drafts, Sent Items or Outbox, or into a folder inside one of them.' };
      return { id: folderIdOf(up.way[0] as Folder), names: up.way.map(nameOf).reverse() };
    },
    /** Why nothing may be moved out of this folder, to go after "Entry 2 of ...", or undefined. */
    async whyNotOutOf(id: string, target: MailFolder): Promise<string | undefined> {
      const up = await wayUp(id);
      if (!up) return 'is not in one of the mail folders, so it is not moved';
      if (folderIdOf(up.way[0] as Folder) === target.id) return 'is in this folder already. Leave it out';
      return up.within !== undefined && NEVER_OUT_OF.includes(up.within) ? 'is in Drafts, Sent Items or Outbox, or in a folder inside one of them, and nothing is moved out of those' : undefined;
    },
  };
}

interface Listed {
  folder: Folder;
  /** The names of the folders it is in, from the top. */
  above: readonly string[];
}

/** The folders in the order a person sees them, each followed by those inside it, until there are `most`. */
async function listFolders(graph: GraphClient, pass: string, most: number): Promise<{ listed: Listed[]; isCut: boolean }> {
  const listed: Listed[] = [];
  let lists = 0;
  let isCut = false;
  const add = async (path: string, above: readonly string[]): Promise<void> => {
    if (lists === MAX_LISTS || above.length === MAX_DEPTH) {
      isCut = true;
      return;
    }
    lists += 1;
    const { messages: folders, isCut: hasMore } = await listMessages(graph, pass, `${path}?${LIST_FIELDS}&$top=${PAGE_SIZE}`, {
      what: 'mail folders',
      isEnough: (soFar) => listed.length + soFar.length >= most,
    });
    for (const folder of folders) {
      if (listed.length >= most) return;
      listed.push({ folder, above });
      // Asked for as well where Microsoft does not say that there are none.
      if (folder.childFolderCount !== 0) await add(`${folderPath(folderIdOf(folder))}/childFolders`, [...above, nameOf(folder)]);
    }
    isCut ||= hasMore;
  };
  await add('/me/mailFolders', []);
  return { listed, isCut };
}

const numberOf = (value: unknown) => (Number.isSafeInteger(value) ? String(value) : 'not known');

const describe = ({ folder, above }: Listed, number: number) =>
  [
    `${number}. ${nameOf(folder)}`,
    ...(above.length > 0 ? [`Inside: ${inOneLine(above)}`] : []),
    `Emails: ${numberOf(folder.totalItemCount)}, unread: ${numberOf(folder.unreadItemCount)}`,
    `Folder ID: ${onOneLine(folderIdOf(folder))}`,
  ].join('\n');

/** cec_list_mail_folders. It exists only on a copy where the mailbox tools are switched on: see `createApp`. */
export function listMailFoldersTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_list_mail_folders',
    title: 'Email: list folders',
    description: `Lists the mail folders of one linked account, with those inside them. It gives the name of each, the folder it is in, how many emails it has and its folder ID for cec_file_mail, ${PER_PART} folders at a time. Folders that Outlook hides are left out. Changes nothing, and no tool here makes, renames or deletes a folder.`,
    input: { part: { type: 'integer', minimum: 1, description: `Which ${PER_PART} folders of a long list. The first if not given.` } },
    problemWith({ part, ...others }, account) {
      const problem = problemWithMailbox(account);
      if (problem !== undefined) return problem;
      return Object.keys(others).length > 0 ? takesOnly(['alias', 'part'], true) : problemWithPart(part);
    },

    async read(account, args, personId) {
      const { part = 1 } = args as { part?: number };
      const pass = await graph.passFor(personId, account, READ_PERMISSIONS, 'Nothing was read.');
      const before = (part - 1) * PER_PART;
      try {
        // One more than is given shows whether there are more.
        const { listed, isCut } = await listFolders(graph, pass, before + PER_PART + 1);
        const given = listed.slice(before, before + PER_PART);
        const hasNext = listed.length > before + PER_PART;
        if (given.length === 0 && part > 1 && !isCut) return { refused: 'There is no such part.' };
        return {
          itemIds: given.map(({ folder }) => folderIdOf(folder)),
          text: [
            `${given.length} folder${given.length === 1 ? '' : 's'} in the mailbox of "${account.alias}".`,
            ...(hasNext ? [`There are more than these: call again with part ${part + 1} for the next.`] : []),
            ...(isCut && !hasNext ? ['There are too many to look through, so some may be missing.'] : []),
          ].join(' '),
          ...(given.length > 0 ? { microsoftText: given.map((each, index) => describe(each, before + index + 1)).join('\n\n') } : {}),
        };
      } catch (error) {
        throw new ToolFailure('Microsoft did not give the mail folders. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
