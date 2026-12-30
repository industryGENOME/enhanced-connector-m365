import { createHash } from 'node:crypto';
import type { LinkedAccount } from '../accounts/store.js';
import { quoted } from '../guardrails/shown.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { NotBegun, ToolFailure, type ReadTool, type Refusal, type WriteTool } from '../tools.js';
import { count, whyNot } from './copy-move.js';
import { drivePath, fewAtATime, listItems, readItemId, type Entry, type ItemId } from './drive.js';
import { decoded } from './find-files.js';
import { reasonOf, type GraphClient } from './graph.js';
import { takesOnly } from './input.js';
import { gistOf, looker, notAFile, onCard, type Looker, type Seen } from './look-at.js';
import { isOwnersLink, letsNobodyIn, permissionGist } from './who-can-open.js';

const NOTHING = 'Nothing was changed.';
const NOT_READ = `Microsoft did not give the list of who can open the file. ${NOTHING}`;
const FILE = { type: 'string', description: 'The file, by its ID exactly as cec_find_files gave it.' };
const badFile = '"file" must be the ID of a file exactly as cec_find_files gives it.';

const UNNAMED = 'a folder above the file, which Microsoft does not name';
const named = (folder: string) => `the folder ${quoted(folder)}`;

/** One entry of Microsoft's list, in words. Whatever Microsoft or somebody else chose is `quoted` in them. */
interface Permission {
  /** A link that lets somebody in. */
  isLink: boolean;
  /** One that lets nobody in who could not open the file already. */
  isHarmless: boolean;
  /** How Claude names it. */
  id: string;
  /** Microsoft's own ID. Never told: on some accounts it may be part of what opens the link. */
  permissionId: string;
  who: string;
  /** What it allows and until when. */
  terms: string;
  /** The folder that it comes from, as part of a sentence, or undefined when it is set on the file itself. */
  folder?: string;
  /** Another one whenever anything of it is another. */
  gist: string;
}

/** Of this file alone, and one way, so that it is not Microsoft's ID in another form. */
const idFor = ({ drive, id }: ItemId, permissionId: string) => createHash('sha256').update(JSON.stringify([drive, id, permissionId])).digest('hex').slice(0, 32);

const isText = (value: unknown): value is string => typeof value === 'string' && value !== '';
const isGiven = (value: unknown) => value !== undefined && value !== null;

/** What Microsoft calls whoever it names in one place: a person, a group or an app. */
function nameOf(identity: unknown): string {
  const all = Object.values((identity ?? {}) as Record<string, Entry | undefined>);
  const { displayName, email } = all.find((each) => isText(each?.displayName) || isText(each?.email)) ?? {};
  if (isText(displayName)) return quoted(isText(email) ? `${displayName} (${email})` : displayName);
  return isText(email) ? quoted(email) : 'somebody that Microsoft does not name';
}

function whoOf({ link, invitation, grantedToV2, grantedTo, grantedToIdentitiesV2, grantedToIdentities }: Entry): string {
  if (!isGiven(link)) {
    const { email } = (invitation ?? {}) as Entry;
    return isGiven(grantedToV2 ?? grantedTo) || !isText(email) ? nameOf(grantedToV2 ?? grantedTo) : `${quoted(email)}, who was invited`;
  }
  const { scope } = link as Entry;
  if (scope === 'anonymous') return 'Sharing link for anyone who has it';
  if (scope === 'organization') return 'Sharing link for everyone in the organization who has it';
  if (scope !== 'users') return 'Sharing link, and Microsoft does not say for whom';
  const people = grantedToIdentitiesV2 ?? grantedToIdentities;
  const names = Array.isArray(people) ? people.map(nameOf) : [];
  return `Sharing link for ${names.length > 0 ? `these people: ${names.join(', ')}` : 'named people, whom Microsoft does not name'}`;
}

function rightsOf({ roles }: Entry): string {
  const all: unknown[] = Array.isArray(roles) ? roles : [];
  if (all.includes('owner')) return 'may do everything, as its owner';
  const others = all.filter((role) => role !== 'read' && role !== 'write');
  if (others.length > 0) return `has the right ${others.map((role) => quoted(String(role))).join(', ')}`;
  return all.includes('write') ? 'may change it' : all.includes('read') ? 'may view it' : 'Microsoft does not say what is allowed';
}

function endOf({ expirationDateTime: until }: Entry): string {
  if (!isGiven(until) || until === '') return 'no end date';
  const at = isText(until) ? Date.parse(until) : NaN;
  if (Number.isNaN(at)) return 'its end date is not clear';
  // Microsoft writes the year 1 where there is none.
  return at <= 0 ? 'no end date' : `ends ${new Date(at).toISOString().slice(0, 16).replace('T', ' ')} UTC`;
}

/** The account's file, and who can open it as Microsoft lists it. The look is one for this call alone. */
async function lookAt(graph: GraphClient, look: Looker, account: LinkedAccount, wanted: ItemId): Promise<{ file: Seen; all: Permission[]; isCut: boolean } | Refusal> {
  const file = await look.file(wanted);
  if (!file) return notAFile(account, '"file"');
  const { items, isCut } = await listItems(graph, look.pass, `${drivePath(file)}/permissions`);

  /** The folder that an entry comes from. Any word of Microsoft's that it comes from somewhere counts. */
  async function folderOf({ inheritedFrom }: Entry): Promise<string | undefined> {
    if (!isGiven(inheritedFrom)) return undefined;
    const { path, id } = inheritedFrom as Entry;
    if (isText(path) && path.includes('root:')) return named(decoded(path.slice(path.indexOf('root:') + 5)) || '/');
    // A folder above the file is in the same OneDrive or library, so nothing is asked of another place.
    const above = isText(id) ? readItemId(`${file?.drive}/${id}`) : undefined;
    if (!above) return UNNAMED;
    try {
      const { name } = (await (await graph.request(look.pass, 'GET', `${drivePath(above)}?$select=id,name`)).json()) as Entry;
      return isText(name) ? named(name) : UNNAMED;
    } catch (error) {
      console.error(`The folder of a permission could not be read: ${reasonOf(error)}`);
      return UNNAMED;
    }
  }
  // SharePoint and a OneDrive for work show the link of a folder at each file in it, without a word of where it comes from.
  // Only the entry of a person tells that the file has the list of its folder (live test of 2026-12-27).
  const hasListOfFolder = account.type === 'work' && items.some(({ link, inheritedFrom }) => !isGiven(link) && isGiven(inheritedFrom));
  const all = await fewAtATime(items, async (entry): Promise<Permission> => {
    const permissionId = isText(entry.id) ? entry.id : '';
    const isHarmless = letsNobodyIn(entry);
    const isOwners = look.isOwn(file) && isOwnersLink(entry, look.own);
    const isLink = isGiven(entry.link) && !isHarmless && !isOwners;
    const folder = (await folderOf(entry)) ?? (isLink && hasListOfFolder ? UNNAMED : undefined);
    return {
      isLink,
      isHarmless,
      id: idFor(file, permissionId),
      permissionId,
      who: isHarmless ? 'Not a sharing link: it opens the file only for people who can open it already, and Microsoft lists it for files that are not shared too' : isOwners ? 'The owner of the OneDrive' : whoOf(entry),
      terms: [rightsOf(entry), ...(entry.hasPassword === true ? ['needs a password'] : []), endOf(entry)].join(' · '),
      folder,
      gist: JSON.stringify([permissionGist(entry), entry.hasPassword, folder]),
    };
  });
  return { file, all, isCut };
}

/** For Claude, on one line. All of it is shown wrapped. */
const describe = ({ isLink, isHarmless, id, who, terms, folder }: Permission, index: number) =>
  onOneLine(isHarmless ? `${index + 1}. ${who}` : `${index + 1}. ${who} · ${terms} · ${folder === undefined ? 'set on this file' : `comes from ${folder}`}${isLink ? ` · Link ID: ${id}` : ''}`);

/** cec_file_access. It exists only on a copy with the file tools switched on: see `createApp`. */
export function fileAccessTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    isFileTool: true,
    labels: { openWorldHint: false },
    name: 'cec_file_access',
    title: 'Files: see who can open',
    description: [
      'Lists who can open one file, and which sharing links it has.',
      "It takes a file in the account's own OneDrive or, for a work account, in a SharePoint library. For each person and link it tells what is allowed, until when, and whether it is set on the file itself or comes from a folder.",
      'It never gives the address of a link: anyone who has the address may be able to open the file. For a file that is not in the own OneDrive Microsoft may show only part of the list.',
      'Changes nothing.',
    ].join(' '),
    input: { file: FILE },
    required: ['file'],
    problemWith({ file, ...others }) {
      if (Object.keys(others).length > 0) return 'This tool takes alias and file only.';
      return readItemId(file) ? undefined : badFile;
    },

    async read(account, args, personId) {
      try {
        const look = await looker(graph, account, personId, 'Nothing was read.');
        const looked = await lookAt(graph, look, account, readItemId(args.file) as ItemId);
        if ('refused' in looked) return looked;
        const { file, all, isCut } = looked;
        const links = all.filter(({ isLink }) => isLink).length;
        const text = [
          all.length === 0
            ? 'Microsoft lists nobody besides the owner who can open this file.'
            : `Microsoft lists ${all.length} ${all.length === 1 ? 'entry' : 'entries'} of who can open this file, ${links} of them sharing links.`,
          ...(isCut ? ['Microsoft has more of them than the connector reads, so this list is not complete.'] : []),
          ...(look.isOwn(file) ? [] : [`The file is not in the own OneDrive of "${account.alias}", so Microsoft may show only part of who can open it.`]),
          ...(links > 0 ? ['The address of a link is never given.'] : []),
        ].join(' ');
        return { itemIds: [file.id], text, microsoftText: [onOneLine(`File: ${file.name} · ${file.place}`), ...all.map(describe)].join('\n') };
      } catch (error) {
        if (error instanceof ToolFailure) throw error;
        throw new ToolFailure(NOT_READ, reasonOf(error));
      }
    },
  };
}

/** cec_end_link. It exists only on a copy with the file tools switched on: see `createApp`. */
export function endLinkTool(graph: GraphClient): WriteTool {
  const description = [
    'Prepares a card on which the person approves ending one sharing link of a file.',
    'This call only prepares it: nothing is done before the person presses the button on the card, and there is no other way to approve it.',
    'cec_file_access gives the links of a file. Only a link that is set on the file itself can be ended here. One that comes from a folder is refused, because ending it would close everything in that folder.',
    'It ends that one link and nothing else: whoever can open the file in another way still can, and the file stays. An ended link cannot be brought back.',
  ].join(' ');
  return {
    kind: 'write',
    guarded: true,
    isCardOnly: true,
    isFileTool: true,
    labels: { openWorldHint: false },
    name: 'cec_end_link',
    title: 'Files: end a sharing link',
    description,
    onCard: description,
    input: { file: FILE, link: { type: 'string', description: 'The link to end, by its link ID exactly as cec_file_access gave it for this file.' } },
    required: ['file', 'link'],
    problemWith({ file, link, ...others }) {
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'file', 'link'], true);
      if (!readItemId(file)) return badFile;
      return isText(link) && /^[\da-f]{32}$/.test(link) ? undefined : '"link" must be a link ID exactly as cec_file_access gives it.';
    },

    async plan(account, args, personId) {
      let looked: Awaited<ReturnType<typeof lookAt>>;
      let look: Looker;
      try {
        look = await looker(graph, account, personId, NOTHING);
        looked = await lookAt(graph, look, account, readItemId(args.file) as ItemId);
      } catch (error) {
        if (error instanceof ToolFailure) throw error;
        throw new ToolFailure(NOT_READ, reasonOf(error));
      }
      if ('refused' in looked) return looked;
      const { file, all } = looked;
      const link = all.find(({ id, isLink }) => isLink && id === args.link);
      if (!link) return { refused: 'This file has no sharing link with this ID now. cec_file_access gives those that it has.' };
      if (link.folder !== undefined) {
        return {
          refused: 'This link comes from a folder above the file, and ending it there would end it for everything in it. The connector does not do that: the person can, at the folder itself in OneDrive or SharePoint.',
          microsoftText: onOneLine(`This link comes from ${link.folder}.`),
        };
      }
      const summary = `end a sharing link of ${count([file])} with "${account.alias}"`;
      const { pass } = look;
      return {
        itemIds: [file.id],
        summary,
        boundIds: [gistOf(file), link.id, link.gist],
        cardTitle: 'End this sharing link?',
        shown: {
          action: summary,
          facts: [
            ['Link', `${link.who} · ${link.terms}`],
            ['Then', 'Nobody can open the file with this link any more, and it cannot be brought back. Whoever can open the file in another way still can. The file stays as it is.'],
          ],
          fileChange: 'endLink',
          onCard: { files: [onCard(file)] },
        },
        async run() {
          try {
            await graph.endPermission(pass, `${drivePath(file)}/permissions/${encodeURIComponent(link.permissionId)}`);
          } catch (error) {
            if (error instanceof ToolFailure) throw error;
            if (whyNot(error).isCertain) throw new NotBegun(`Microsoft refused to end the link. ${NOTHING}`, reasonOf(error));
            throw new ToolFailure('Microsoft did not say whether the link was ended. Look with cec_file_access before you do anything more. Nothing is tried again by itself.', reasonOf(error));
          }
          return {
            itemIds: [file.id],
            text: `Ended the sharing link with "${account.alias}". Nobody can open the file with it any more.`,
            microsoftText: onOneLine(`The file: ${file.name}`),
          };
        },
      };
    },
  };
}
