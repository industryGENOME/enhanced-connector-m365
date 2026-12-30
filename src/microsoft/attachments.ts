import type { AccountStore, LinkedAccount } from '../accounts/store.js';
import { isOutside, quoted, senderOf, type WaysOnCard, type WrittenFile } from '../guardrails/shown.js';
import { ToolFailure, type Refusal } from '../tools.js';
import { drivePath, fileAt, filePermissions, filesInWorkArea, isNotForUs, isSameId, itemPath, linkPath, ownDrive, readItemId, SITE_PERMISSIONS, siteName, WORK_AREA, type DriveFile, type Place } from './drive.js';
import { bytesOf, FILE_TIMEOUT_MS, openAddress, pageAddress, type FileClient } from './file-client.js';
import { adviceFor, isAllInside, isWay, WAYS, waysOnCard, type For, type Way } from './file-ways.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { problemWithMessageId } from './input.js';
import { noWorkArea } from './list-work-area.js';
import { fileNameOf, messagePath, READ_PERMISSIONS, sizeOf, type Message, type Recipients } from './mail.js';
import { FROM_ALIAS, sourceAccount } from './other-account.js';
import { linkEnd, linkNote, type LargeFile } from './sharing-links.js';

const MAX_FILES = 10;
const MAX_FILE_TEXT = 100_000;
const MAX_LINK = 2000;
const MB = 1024 * 1024;
/** The most that goes with one email: its files, the signature's pictures and what goes along with an earlier message. */
const MAX_TOTAL = 25 * MB;
/** From this size on Microsoft wants a file in pieces. */
const FIRST_IN_PIECES = 3 * MB;

/** One entry of `attachments`, after `problemWith`. Each names one of the four places, or a file of another account. `as` is the way asked for. */
type Wanted = { from_alias: string; file: string } | { work_area: string; as?: Way } | { link: string; as?: Way } | { message_id: string; name: string } | { name: string; text: string };

/** A file as the person is shown it. */
export interface ListedFile {
  name: string;
  size: unknown;
  /** Where it is from, or how it is used, in the connector's own words. */
  note?: string;
}

interface Passes {
  mail: string;
  /** Only where a file from OneDrive or SharePoint is involved. */
  files?: string;
  /** Of the other account, only where a file comes from one. */
  other?: string;
}

/** A file that was looked at and can be fetched after the yes. */
export interface FoundFile extends ListedFile {
  size: number;
  contentType: unknown;
  /** Where it is kept or comes from, as the approval card says it. */
  source: string;
  /** Only for a file in OneDrive or SharePoint: its page there, where that is at an address the connector knows. */
  page?: string;
  /** Its ID and version: the yes is for these too. */
  exact: readonly unknown[];
  /** Set for a file of another account, which is only read. It never goes as a link, so it has no `drive`. */
  from?: LinkedAccount;
  /** Only for a file in OneDrive or SharePoint: its ID, its path if a sharing link can be made for it, and where it is kept. */
  drive?: { id: string; path: string | undefined; place: Place };
  /** For the card: that a copy of it leaves the firm. */
  warning?: string;
  /** Only for a text file that Claude wrote: what is in it, for the person to see before the yes. */
  text?: string;
  /** The way that Claude or the person asked for. */
  as?: Way;
  /** Set when it goes as a sharing link instead of in the email. */
  asLink?: LargeFile;
  /** Set when it goes as a plain link: the file's own address, to which nobody is given access. */
  ownLink?: string;
  /** For the card, where there is a choice between the ways. */
  ways?: WaysOnCard;
  bytes(passes: Passes): Promise<Uint8Array>;
}

/** What could not be added to a draft. */
export interface Missing {
  /** In the connector's own words, by the place in the list that the person was shown. */
  text: string;
  /** The same by name. */
  microsoftText: string;
  /** The files themselves. */
  files: readonly FoundFile[];
}

/** Without the characters that OneDrive refuses, and none that is invisible: what it ends in is what it is. */
const TEXT_FILE = /^(?! )[^/\\:*?"<>|\p{C}]{1,200}\.(txt|md|csv)$/iu;
const TEXT_TYPES: Record<string, string> = { txt: 'text/plain', md: 'text/markdown', csv: 'text/csv' };

/** What the card says of a file in OneDrive or SharePoint, however it was named to the connector. */
const KEPT: Record<Place['kind'], string> = { library: 'from SharePoint', oneDrive: 'from OneDrive', unknown: 'from Microsoft 365' };

const isText = (value: unknown): value is string => typeof value === 'string';

/** What is wrong with one entry, or undefined. Never repeats any of what it was given. */
function problemWithEntry(entry: unknown, readsMail: boolean, offersLinks: boolean, takesFromOther: boolean): string | undefined {
  const { work_area: workArea, link, message_id: id, name, text, as, file } = (entry ?? {}) as Record<string, unknown>;
  const keys = entry !== null && typeof entry === 'object' ? Object.keys(entry).sort() : [];
  const hasWay = offersLinks && keys.includes('as');
  const kind = keys.filter((key) => !(hasWay && key === 'as')).join();
  if (hasWay && !isWay(as)) return '"as" must be "copy" or "link"';
  if (hasWay && kind !== 'work_area' && kind !== 'link') {
    return '"as" is only for a file given by "work_area" or "link": any other always goes as a copy';
  }
  if (takesFromOther && kind === 'file,from_alias') {
    return readItemId(file) ? undefined : '"file" must be the ID of a file exactly as cec_find_files gives it';
  }
  switch (kind) {
    case 'work_area':
      return isText(workArea) && /^[^/\\\p{Cc}\u2028\u2029]{1,400}$/u.test(workArea)
        ? undefined
        : '"work_area" must be the whole name of one file, on one line and never a path';
    case 'link': {
      const url = isText(link) && link.length <= MAX_LINK && !/[\s\p{Cc}]/u.test(link) ? URL.parse(link) : null;
      return url?.protocol === 'https:' && !url.username && !url.password
        ? undefined
        : `"link" must be one https:// link to a file in OneDrive or SharePoint, at most ${MAX_LINK.toLocaleString('en-US')} characters`;
    }
    case 'message_id,name':
      if (!readsMail) return 'a file of an email can only be taken where reading mail is switched on, and reading mail is off';
      if (problemWithMessageId(id) !== undefined) return '"message_id" must be a message ID exactly as cec_search_mail or cec_read_mail gives it';
      return isText(name) && name ? undefined : '"name" must be the name of the file, exactly as cec_read_mail gives it';
    case 'name,text':
      if (!isText(name) || !TEXT_FILE.test(name)) return '"name" must be a plain file name that ends in .txt, .md or .csv';
      return isText(text) && [...text].length <= MAX_FILE_TEXT
        ? undefined
        : `"text" must be plain text of at most ${MAX_FILE_TEXT.toLocaleString('en-US')} characters`;
    default:
      return `it must hold work_area alone, link alone, message_id and name, or name and text${takesFromOther ? ', or from_alias and file' : ''}`;
  }
}

/** Those that go in the email itself. */
export const attachedOf = (files: readonly FoundFile[]) => files.filter(({ asLink, ownLink }) => !asLink && ownLink === undefined);
/** The account that any of them comes from besides the email's own, for the audit row. */
export const otherAliasOf = (files: readonly FoundFile[]) => files.find(({ from }) => from)?.from?.alias;
/** Those that go as a sharing link. */
export const linkedOf = (files: readonly FoundFile[]) => files.flatMap(({ asLink }) => asLink ?? []);
/** Those that Claude wrote, with their text. */
export const writtenOf = (files: readonly FoundFile[]): WrittenFile[] => files.flatMap(({ name, text }) => (text === undefined ? [] : { name, text }));
/** The same for the preview, one piece for each, to go below the text of the email. */
export const writtenLines = (files: readonly FoundFile[]) => writtenOf(files).map(({ name, text }) => `File ${quoted(name)}, written by Claude:\n${text}`);

/** What is wrong with the size of all files of one email together, or undefined. */
function problemWithTotal(sizes: readonly unknown[]): string | undefined {
  if (!sizes.every((size) => typeof size === 'number')) return 'Microsoft did not say how large each file is, so the limit of 25 MB cannot be checked.';
  const total = sizes.reduce((sum, size) => sum + size, 0);
  return total > MAX_TOTAL ? `The files are ${sizeOf(total)} together. At most 25 MB can go with one email, the pictures in the signature included.` : undefined;
}

/** The line about files in the box, on the full page and in the preview. */
export function filesFact(files: readonly ListedFile[]): readonly [label: string, value: string] {
  const list = files.map(({ name, size, note }) => `${quoted(name)} (${sizeOf(size)}${note ? `, ${note}` : ''})`);
  return files.length > 0 ? [`Files (${files.length})`, list.join(', ')] : ['Files', 'none'];
}

/** The files of an email, from the places agreed. */
export interface Attachments {
  /** For the description of a tool that sends email. */
  takes: string;
  /** JSON Schema of the arguments, by name. `share_large_files` is there only with sharing links switched on. */
  input: Record<string, object>;
  /** What differs in them for a client that can show the card: the choice of the way, and a file of another account. */
  inputOnCard: Record<string, object>;
  /** The same for a draft on request, which has the choice alone: nobody approves it, so it takes no file of another account. */
  inputInDraft: Record<string, object>;
  /** Of `attachments` and `share_large_files`. Without the switch the second is refused before, as unknown. */
  problemWith(value: unknown, share: unknown, account: LinkedAccount): string | undefined;
  /** Looks every file up, or says which entry cannot be used. Changes nothing and fetches no file. */
  find(account: LinkedAccount, personId: string, value: unknown, use: For): Promise<FoundFile[] | Refusal>;
  /**
   * Decides how each file goes, and checks that the copies fit in one email. `others` are the sizes of what goes along
   * besides `files`. For the card and a draft on request each goes as asked for with `as`, or else the recommended way,
   * and the card gets the choices. When the copies do not fit and `share` asks for it, as few files as possible
   * go as sharing links: not with anybody in Bcc, and in a draft they are left out.
   */
  route(account: LinkedAccount, others: readonly unknown[], files: readonly FoundFile[], people: Recipients, share: unknown, use: For): readonly FoundFile[] | Refusal;
  /**
   * The same files, where a copy of one would leave the firm with the warning of that: it is in a SharePoint library, or
   * Microsoft does not say where, and somebody outside gets it. On a copy that does not warn they stay as they are.
   */
  withWarnings(account: LinkedAccount, personId: string, files: readonly FoundFile[], people: Recipients): Promise<readonly FoundFile[]>;
  /** The passes for files that these need. To be asked for before a draft is made. */
  passesFor(account: LinkedAccount, personId: string, files: readonly FoundFile[]): Promise<Omit<Passes, 'mail'>>;
  /**
   * Adds the files to a draft one by one. One that fails is left out, and the rest still go in: the draft is not
   * sent then. `before` is how many files the person was shown before these. Those that go as links are not added,
   * and without `hasLinks`, which says that the links are made, they are missing too.
   */
  add(passes: Passes, draftId: string, files: readonly FoundFile[], hasLinks: boolean, before?: number): Promise<Missing | undefined>;
  /** Of one entry that names a file by a link or in an email, for a picture between the lines. */
  problemWithSource(entry: object): string | undefined;
  /** Looks such a file up, or says why not. It is fetched only with `bytes`. */
  source(account: LinkedAccount, personId: string, entry: object): Promise<{ exact: readonly unknown[]; size: number; bytes(): Promise<Uint8Array> } | string>;
  /** Adds one file to a draft. With a `contentId` it stands inside the text. */
  put(pass: string, draftId: string, file: { name: string; contentType: string; contentId?: string }, bytes: Uint8Array): Promise<void>;
}

/**
 * `readsMail` says whether the copy reads mail, without which no file is taken out of an email, and `sharesLinks`
 * whether a file that is too large may go as a sharing link. `offersLinks` says whether the card and a draft on
 * request choose between a copy and a plain link. `leaves` is the name of the firm on a copy that
 * warns of a file that leaves it. With `accounts` an email can take a file of the personal account, only where the
 * person approves it on the card, which names that account.
 */
export function createAttachments(
  graph: GraphClient,
  client: FileClient,
  { readsMail, sharesLinks, offersLinks, leaves, accounts }: { readsMail: boolean; sharesLinks: boolean; offersLinks: boolean; leaves?: string; accounts?: AccountStore },
): Attachments {
  /** A file in OneDrive or SharePoint, by the path it is looked at with. */
  function fromDrive(path: string, file: DriveFile, note: string, from?: LinkedAccount): FoundFile {
    const { id, name, size, version, contentType, webUrl, path: ownPath, place } = file;
    return {
      name,
      size,
      note,
      source: from ? `from the OneDrive of ${senderOf(from)}` : KEPT[place.kind],
      page: (from ? openAddress : pageAddress)(webUrl),
      contentType,
      exact: from ? [from.identity, id, version] : [id, version],
      ...(from ? { from } : { drive: { id, path: ownPath, place } }),
      async bytes(passes) {
        const files = from ? passes.other : passes.files;
        if (files === undefined) throw new GraphError('there is no pass for files');
        const bytes = await client.download(files, path, size);
        // Looked at again after the last byte, so that one written over meanwhile does not go.
        const now = await fileAt(graph, files, path);
        if (now?.id !== id || now.version !== version || now.size !== size) throw new GraphError('a file changed while it was fetched');
        return bytes;
      },
    };
  }

  function inWorkArea(alias: string, wanted: string, area: Awaited<ReturnType<typeof filesInWorkArea>>): FoundFile | string {
    if (!area) return noWorkArea(alias);
    const listed = area.files.find(({ name }) => name === wanted);
    if (!listed) {
      return area.isCut
        ? `the list of files in "${WORK_AREA}" is too long to search.`
        : `there is no file with exactly this name directly in "${WORK_AREA}" of "${alias}". cec_list_work_area gives the names.`;
    }
    return fromDrive(itemPath(listed.id), listed, 'from the work area');
  }

  async function atLink(pass: string, alias: string, link: string): Promise<FoundFile | string> {
    const path = linkPath(link);
    try {
      const file = await fileAt(graph, pass, path);
      return file ? fromDrive(path, file, 'from a link') : 'this link does not lead to a single file.';
    } catch (error) {
      // Microsoft's answers for a link that is wrong, ended, or not for this account.
      if (error instanceof GraphError && [400, 401, 403, 404, 410].includes(error.status ?? 0)) return `"${alias}" cannot open this link.`;
      throw error;
    }
  }

  /** Only what is in that account's own OneDrive: nothing is asked of another place. */
  async function fromOther(pass: string, from: LinkedAccount, fileId: string): Promise<FoundFile | string> {
    const none = `this is not a file in the own OneDrive of "${from.alias}".`;
    const wanted = readItemId(fileId);
    const { id: drive } = await ownDrive(graph, pass);
    if (!wanted || !isSameId(wanted.drive, drive)) return none;
    const path = drivePath(wanted);
    try {
      const file = await fileAt(graph, pass, path);
      // An ID can lead into another OneDrive, whichever one stands before it.
      return file && isSameId(file.path, drivePath({ drive, id: file.id })) ? fromDrive(path, file, `from the OneDrive of "${from.alias}"`, from) : none;
    } catch (error) {
      if (isNotForUs(error)) return none;
      throw error;
    }
  }

  async function inMessage(pass: string, alias: string, messageId: string, wanted: string): Promise<FoundFile | string> {
    let message: Message;
    try {
      const path = `${messagePath(messageId)}?$select=id&$expand=attachments($select=id,name,size,contentType,lastModifiedDateTime)`;
      message = (await (await graph.request(pass, 'GET', path)).json()) as Message;
    } catch (error) {
      if (error instanceof GraphError && error.status === 404) return `there is no message with this ID in "${alias}".`;
      throw error;
    }
    const { attachments, 'attachments@odata.nextLink': more } = message;
    if (!Array.isArray(attachments) || more !== undefined) return 'Microsoft did not give the whole list of files of this message.';
    // Compared as Claude was given the name, which is on one line.
    const named = (attachments as Record<string, unknown>[]).filter((file) => fileNameOf(file) === wanted);
    const [file] = named;
    if (!file) return 'this message has no file with exactly this name. cec_read_mail gives the names.';
    if (named.length > 1) return 'this message has several files with this name.';
    if (file['@odata.type'] !== '#microsoft.graph.fileAttachment') {
      return 'this is an attached email, a calendar item or a cloud link, not a file.';
    }
    const { id, size, contentType, lastModifiedDateTime } = file;
    if (typeof id !== 'string' || !id || typeof size !== 'number') throw new GraphError('Microsoft Graph gave a file without an ID or a size');
    return {
      name: fileNameOf(file),
      size,
      note: 'from an email in this mailbox',
      source: 'an earlier email',
      contentType,
      exact: [messageId, id, lastModifiedDateTime ?? null],
      // Exchange counts its own additions in the size, so the two are not compared.
      bytes: async ({ mail }) =>
        bytesOf(
          await graph.request(mail, 'GET', `${messagePath(messageId)}/attachments/${encodeURIComponent(id)}/$value`, undefined, undefined, FILE_TIMEOUT_MS),
          MAX_TOTAL,
        ),
    };
  }

  function written(name: string, text: string): FoundFile {
    const bytes = Buffer.from(text);
    const contentType = TEXT_TYPES[(name.split('.').at(-1) ?? '').toLowerCase()];
    const note = 'written by Claude';
    return { name, size: bytes.length, note, source: note, contentType, exact: [text], text, bytes: async () => bytes };
  }

  async function addOne(passes: Passes, draftId: string, file: FoundFile): Promise<void> {
    const { name, contentType: given } = file;
    const bytes = await file.bytes(passes);
    await put(passes.mail, draftId, { name, contentType: isText(given) && /^[\w.+-]+\/[\w.+-]+$/.test(given) ? given : 'application/octet-stream' }, bytes);
  }

  async function put(pass: string, draftId: string, { name, contentType, contentId }: Parameters<Attachments['put']>[2], bytes: Uint8Array): Promise<void> {
    const inside = contentId === undefined ? {} : { isInline: true, contentId };
    const path = `${messagePath(draftId)}/attachments`;
    if (bytes.length < FIRST_IN_PIECES) {
      const content = {
        '@odata.type': '#microsoft.graph.fileAttachment',
        name,
        contentType,
        contentBytes: Buffer.from(bytes.buffer, bytes.byteOffset, bytes.length).toString('base64'),
        ...inside,
      };
      await graph.request(pass, 'POST', path, content, undefined, FILE_TIMEOUT_MS);
      return;
    }
    const item = { attachmentType: 'file', name, size: bytes.length, contentType, ...inside };
    const session = await graph.request(pass,'POST', `${path}/createUploadSession`, { AttachmentItem: item });
    const { uploadUrl } = (await session.json()) as { uploadUrl?: unknown };
    await client.upload(uploadUrl, bytes);
  }

  /** What fits in one email goes in it, and for the rest `share` can ask for sharing links. A plain link takes no room. */
  function fit({ type }: LinkedAccount, others: readonly unknown[], files: readonly FoundFile[], share: unknown, bcc: readonly string[]): readonly FoundFile[] | Refusal {
    const linked = new Set<FoundFile>();
    const problemWithRest = () => problemWithTotal([...others, ...attachedOf(files).filter((file) => !linked.has(file)).map(({ size }) => size)]);
    const problem = problemWithRest();
    if (problem === undefined) return files;
    // A link does not help where a size is not known.
    if (!sharesLinks || type !== 'work' || !others.every((size) => typeof size === 'number')) return { refused: problem };
    for (const file of attachedOf(files).filter(({ drive }) => drive?.path !== undefined).toSorted((a, b) => b.size - a.size)) {
      linked.add(file);
      if (problemWithRest() === undefined) break;
    }
    if (problemWithRest() !== undefined) {
      return { refused: `${problem} Only a file from the work area or from a link can go as a sharing link instead, and that is not enough here.` };
    }
    if (bcc.length > 0) {
      return {
        refused: `${problem} An email with anybody in Bcc cannot send a file as a sharing link instead. Do not move anyone out of Bcc by yourself: ask the person.`,
      };
    }
    if (share !== true) return { refused: `${problem} With "share_large_files" what does not fit can go as a sharing link: ask the person first.` };
    const until = linkEnd();
    return files.map((file) => {
      const { name, size, note, drive } = file;
      if (!linked.has(file) || drive?.path === undefined) return file;
      return { ...file, note: `${note}, ${linkNote(until)}`, asLink: { name, size, id: drive.id, path: drive.path, until } };
    });
  }

  const filesInput = (more = '', properties: Record<string, object> = {}) => ({
    type: 'array',
    maxItems: MAX_FILES,
    description:
      `Files to go with the email, at most ${MAX_FILES}. Each entry names one file in one of these ways: ` +
      `{"work_area": the whole name of a file directly in the folder "${WORK_AREA}", as cec_list_work_area gives it}; ` +
      '{"link": a OneDrive or SharePoint link that this account can open already}; ' +
      `${readsMail ? '{"message_id", "name": a file of an email in the same mailbox, as cec_read_mail gives them}; ' : ''}` +
      `{"name", "text": a new text file, its name ending in .txt, .md or .csv, at most ${MAX_FILE_TEXT.toLocaleString('en-US')} characters}.${more}`,
    items: {
      type: 'object',
      properties: {
        ...Object.fromEntries(['work_area', 'link', ...(readsMail ? ['message_id'] : []), 'name', 'text'].map((name) => [name, { type: 'string' }])),
        ...properties,
      },
      additionalProperties: false,
    },
  });

  /** The input with what `offersLinks` and a file of another account add to it. */
  const inputWith = (takesFromOther: boolean): Record<string, object> => {
    if (!offersLinks && !takesFromOther) return {};
    const more = [
      ...(takesFromOther ? ['Or {"from_alias", "file": the ID of a file in the OneDrive of the personal account, as cec_find_files gives it}, which always goes as a copy.'] : []),
      ...(offersLinks
        ? ['With "work_area" and "link" an entry also takes "as". Leave it out unless the person said how the file is to go: the connector then takes the right way by itself.']
        : []),
    ];
    return {
      attachments: filesInput(` ${more.join(' ')}`, {
        ...(takesFromOther ? { from_alias: { type: 'string', description: FROM_ALIAS }, file: { type: 'string' } } : {}),
        ...(offersLinks
          ? {
              as: {
                type: 'string',
                enum: [...WAYS],
                description: '"copy" to attach the file, or "link" for its own Microsoft address, to which nobody is given access.',
              },
            }
          : {}),
      }),
    };
  };

  return {
    takes: `Up to ${MAX_FILES} files can go with it, 25 MB in all.${sharesLinks ? ' On a work account larger ones can go as sharing links.' : ''}`,

    input: {
      attachments: filesInput(),
      ...(sharesLinks
        ? {
            share_large_files: {
              type: 'boolean',
              description:
                'True to let files that do not fit in 25 MB go as sharing links, for viewing only, for the recipients alone, for 30 days. ' +
                'Only for files given by "work_area" or "link", not from a personal account, and not with anybody in Bcc. Files that fit are attached all the same.',
            },
          }
        : {}),
    },

    inputOnCard: inputWith(accounts !== undefined),
    inputInDraft: inputWith(false),

    problemWith(value, share, { alias, type }) {
      if (share !== undefined && typeof share !== 'boolean') return '"share_large_files" must be true or false.';
      if (share && type === 'personal') {
        return `"share_large_files" cannot be used for "${alias}": Microsoft does not support a link for named people on a personal account.`;
      }
      if (value === undefined) return undefined;
      if (!Array.isArray(value) || value.length > MAX_FILES) return `"attachments" must be a list of at most ${MAX_FILES} files.`;
      for (const [index, entry] of value.entries()) {
        const problem = problemWithEntry(entry, readsMail, offersLinks, accounts !== undefined);
        if (problem !== undefined) return `Entry ${index + 1} of "attachments" is not right: ${problem}.`;
      }
      return undefined;
    },

    async find(account, personId, value, use) {
      const wanted = (value ?? []) as Wanted[];
      const { alias } = account;
      // One by one, before anything is read of any account.
      const others: (LinkedAccount | undefined)[] = [];
      for (const [at, entry] of wanted.entries()) {
        if (!accounts || !('from_alias' in entry)) {
          others.push(undefined);
          continue;
        }
        // A file goes from `personal` to `work` only once the person approves it on a card that names both.
        if (use !== 'card') return { refused: `Entry ${at + 1} of "attachments": a file of another account can only go with an email that the person approves on the card, not with a draft.` };
        const from = sourceAccount(accounts, personId, account, entry.from_alias);
        if ('refused' in from) return { refused: `Entry ${at + 1} of "attachments": ${from.refused}` };
        others.push(from);
      }
      const other = others.find((from) => from);
      const otherPass = other && (await graph.passFor(personId, other, filePermissions(other), 'Nothing was done.'));
      const passWhen = (isNeeded: boolean, permissions: readonly string[]) =>
        isNeeded ? graph.passFor(personId, account, permissions, 'Nothing was done.') : '';
      const pass = await passWhen(wanted.some((entry) => 'work_area' in entry || 'link' in entry), filePermissions(account));
      const mail = await passWhen(wanted.some((entry) => 'message_id' in entry), READ_PERMISSIONS);
      const found: FoundFile[] = [];
      let index = 0;
      try {
        const area = wanted.some((entry) => 'work_area' in entry) ? await filesInWorkArea(graph, pass) : undefined;
        for (const entry of wanted) {
          index += 1;
          const file =
            'from_alias' in entry
              ? await fromOther(otherPass ?? '', others[index - 1] as LinkedAccount, entry.file)
              : 'work_area' in entry
                ? inWorkArea(alias, entry.work_area, area)
                : 'link' in entry
                  ? await atLink(pass, alias, entry.link)
                  : 'message_id' in entry
                    ? await inMessage(mail, alias, entry.message_id, entry.name)
                    : written(entry.name, entry.text);
          if (typeof file === 'string') return { refused: `Entry ${index} of "attachments": ${file}` };
          found.push('as' in entry ? { ...file, as: entry.as } : file);
        }
        return found;
      } catch (error) {
        throw new ToolFailure('Microsoft did not give the files to attach. Nothing was done.', reasonOf(error));
      }
    },

    route(account, others, files, people, share, use) {
      // A draft gets no sharing link, so nobody in Bcc is shown by one, and there is nothing to ask the person first.
      const [isAsked, bcc] = use === 'draft' ? [true, []] : [share, people.bcc];
      if (!offersLinks || use === 'box') {
        if (files.some(({ as }) => as)) return { refused: '"as" can only be used where the person approves on the card. Leave it out.' };
        return fit(account, others, files, isAsked, bcc);
      }
      const isInside = isAllInside(account, people);
      const planned = files.map((file) => {
        const advice = adviceFor(file, account, isInside);
        return { file, advice, way: file.as ?? advice.way };
      });
      const wrong = planned.findIndex(({ way, advice }) => way === 'link' && advice.noLink !== undefined);
      if (wrong >= 0) return { refused: `Entry ${wrong + 1} of "attachments" cannot go as a link: ${planned[wrong]?.advice.noLink}.` };
      /** With `other`, the file at that place goes the other way. */
      const goBy = (other?: number) => {
        const marked = planned.map(({ file, way }, index) =>
          (way === 'link') === (index !== other)
            ? { ...file, note: `${file.note}, goes as a link to the file, with nobody given access`, ownLink: file.page }
            : file,
        );
        return fit(account, others, marked, isAsked, bcc);
      };
      const going = goBy();
      if ('refused' in going || use === 'draft') return going;
      return going.map((file, index) => {
        const { advice, way } = planned[index] as (typeof planned)[number];
        const switched = way === 'link' || advice.noLink === undefined ? goBy(index) : [];
        // Nobody is to be given access to another file because of this one.
        const isOffered = !('refused' in switched) && switched.every(({ asLink }, at) => at === index || !asLink || going[at]?.asLink);
        return { ...file, ways: waysOnCard(index + 1, advice, way, file, isOffered ? switched[index] : undefined) };
      });
    },

    async withWarnings(account, personId, files, { to, cc, bcc }) {
      if (leaves === undefined || ![...to, ...cc, ...bcc].some((address) => isOutside(account, address))) return files;
      const leaving = attachedOf(files).filter(({ drive }) => drive && drive.place.kind !== 'oneDrive');
      const siteIds = new Set(leaving.flatMap(({ drive }) => drive?.place.siteId ?? []));
      const names = new Map<string, string | undefined>();
      try {
        const pass = siteIds.size > 0 ? await graph.passFor(personId, account, SITE_PERMISSIONS, 'Nothing was done.') : '';
        for (const id of siteIds) names.set(id, await siteName(graph, pass, id).catch(() => undefined));
      } catch (error) {
        // The warning comes without the name then, and the file can still go.
        console.error(`The name of a SharePoint site was not read: ${reasonOf(error)}`);
      }
      return files.map((file) => {
        if (!leaving.includes(file)) return file;
        const name = names.get(file.drive?.place.siteId ?? '');
        return { ...file, warning: `A copy is leaving ${leaves}${name === undefined ? '' : `, from the SharePoint site ${quoted(name)}`}` };
      });
    },

    problemWithSource: (entry) => problemWithEntry(entry, readsMail, false, false),

    async source(account, personId, entry) {
      const { link, message_id: messageId, name } = entry as { link?: string; message_id?: string; name?: string };
      const pass = await graph.passFor(personId, account, link === undefined ? READ_PERMISSIONS : filePermissions(account), 'Nothing was done.');
      const file = link === undefined ? await inMessage(pass, account.alias, messageId ?? '', name ?? '') : await atLink(pass, account.alias, link);
      return typeof file === 'string' ? file : { exact: file.exact, size: file.size, bytes: () => file.bytes({ mail: pass, files: pass }) };
    },

    put,

    async passesFor(account, personId, files) {
      const passOf = (from: LinkedAccount) => graph.passFor(personId, from, filePermissions(from), 'Nothing was sent.');
      const other = files.find(({ from }) => from)?.from;
      return {
        files: files.some(({ drive, ownLink }) => drive && ownLink === undefined) ? await passOf(account) : undefined,
        other: other && (await passOf(other)),
      };
    },

    async add(passes, draftId, files, hasLinks, before = 0) {
      const all = before + files.length;
      const told: Missing[] = [];
      const tell = (missing: readonly number[], why: string) => {
        if (missing.length === 0) return;
        const numbers = missing.map((index) => before + index + 1).join(', ');
        told.push({
          text: `${missing.length === 1 ? `File ${numbers} of ${all} is` : `Files ${numbers} of ${all} are`} missing from it: ${why}`,
          microsoftText: `Missing: ${missing.map((index) => quoted(files[index]?.name ?? '')).join(', ')}`,
          files: missing.flatMap((index) => files[index] ?? []),
        });
      };
      if (!hasLinks) {
        const links = [...files.entries()].flatMap(([index, { asLink }]) => (asLink ? [index] : []));
        tell(links, "too large for the email, and a sharing link is made only after the person's yes.");
      }
      const missing: number[] = [];
      for (const [index, file] of files.entries()) {
        if (file.asLink || file.ownLink !== undefined) continue;
        try {
          await addOne(passes, draftId, file);
        } catch (error) {
          console.error(`A file was not added to a draft: ${reasonOf(error)}`);
          missing.push(index);
        }
      }
      tell(missing, 'Microsoft did not give or take the whole file, or it changed meanwhile.');
      if (told.length === 0) return undefined;
      return {
        text: told.map(({ text }) => text).join(' '),
        microsoftText: told.map(({ microsoftText }) => microsoftText).join('\n'),
        files: told.flatMap((each) => each.files),
      };
    },
  };
}
