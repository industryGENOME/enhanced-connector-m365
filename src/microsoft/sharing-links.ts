import { quoted } from '../guardrails/shown.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { DraftStays, LinkStopped, ToolFailure, type RunContext, type ToolResult } from '../tools.js';
import { sharePath } from './drive.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { sizeOf, type Recipients } from './mail.js';

const DAYS = 30;

/** When a link that is made now ends. The person is shown the day, in UTC. */
export const linkEnd = () => new Date(Date.now() + DAYS * 24 * 60 * 60 * 1000).toISOString();
const dayOf = (time: string) => time.slice(0, 10);

/** What the person is shown about a file that does not fit in the email. */
export const linkNote = (until: string) =>
  `goes as a link below the text: view only, for the recipients named above, ends on ${dayOf(until)}, later changes to the file show to them`;

/** The same on the approval card, where the file's name stands above it. */
export const linkOnCard = (until: string) =>
  `Sent as a link: view only, for everyone in To and Cc, until ${dayOf(until)}. Later changes to the file show to them. The link is made only after you press Send.`;

/** A file that goes as a link instead of in the email. */
export interface LargeFile {
  name: string;
  size: number;
  /** Microsoft's ID of the file, and the path of it in Microsoft Graph. */
  id: string;
  path: string;
  until: string;
}

/** A link that the recipients have been given access to, or may have been. */
export interface SharedFile extends LargeFile {
  url: string;
}

type Permission = Record<string, unknown>;

/** The addresses of someone a link lets in. Somebody, or a group, without one is nobody we know. */
const addressesIn = (entry: unknown): string[] =>
  Object.values((entry ?? {}) as Record<string, { email?: unknown } | null>).flatMap((identity) =>
    typeof identity?.email === 'string' ? [identity.email.toLowerCase()] : [],
  );

/** What is wrong with a link as Microsoft has it, or undefined when it is as approved. */
function problemWithLink({ roles, link, expirationDateTime, grantedToIdentitiesV2: people }: Permission, until: string, recipients: readonly string[]): string | undefined {
  const { type, scope } = (link ?? {}) as Permission;
  if (type !== 'view' || !Array.isArray(roles) || roles.length === 0 || roles.some((role) => role !== 'read')) return 'it is not for viewing only';
  if (scope !== 'users') return 'it is not for named people only';
  const ends = typeof expirationDateTime === 'string' ? Date.parse(expirationDateTime) : NaN;
  // Microsoft can write "none" as a date long ago.
  if (!(ends > Date.now())) return 'it has no end date';
  if (dayOf(new Date(ends).toISOString()) > dayOf(until)) return 'it ends later';
  if (!Array.isArray(people)) return 'Microsoft does not say whom it lets in';
  const approved = new Set(recipients.map((address) => address.toLowerCase()));
  const isApproved = (addresses: string[]) => addresses.length > 0 && addresses.every((address) => approved.has(address));
  return people.every((entry) => isApproved(addressesIn(entry))) ? undefined : 'it lets in somebody else already';
}

const isRefusal = (error: unknown) => error instanceof GraphError && (error.status === 400 || error.status === 403);
/** Microsoft said no, so it is the firm or the site that does not allow it. */
class Refused extends ToolFailure {}

/** Makes the link and asks Microsoft for it again. Gives nobody access. Throws what to tell Claude. */
async function makeLink(graph: GraphClient, pass: string, alias: string, file: LargeFile, recipients: readonly string[]): Promise<SharedFile> {
  let link: Permission;
  try {
    const wanted = { type: 'view', scope: 'users', expirationDateTime: file.until };
    const { id } = (await (await graph.request(pass, 'POST', `${file.path}/createLink`, wanted)).json()) as Permission;
    if (typeof id !== 'string' || !id) throw new GraphError('Microsoft Graph gave a sharing link without an ID');
    link = (await (await graph.request(pass, 'GET', `${file.path}/permissions/${encodeURIComponent(id)}`)).json()) as Permission;
  } catch (error) {
    throw isRefusal(error)
      ? new Refused(`"${alias}" does not allow this: Microsoft refused to make a sharing link for named people.`, reasonOf(error))
      : new ToolFailure('Microsoft did not make the sharing link, or did not say what it made.', reasonOf(error));
  }
  const problem = problemWithLink(link, file.until, recipients);
  if (problem !== undefined) {
    throw new ToolFailure(`The sharing link that Microsoft gave is not what the person approved: ${problem}.`, `a sharing link reads back differently: ${problem}`);
  }
  const { webUrl } = link.link as Permission;
  const url = typeof webUrl === 'string' ? URL.parse(webUrl) : null;
  if (url?.protocol !== 'https:') throw new ToolFailure('Microsoft gave no address for the sharing link.', 'Microsoft Graph gave a sharing link without an address');
  return { ...file, url: url.href, until: new Date(String(link.expirationDateTime)).toISOString() };
}

/** Gives the recipients access. Throws what to tell Claude, and says whether somebody may have it all the same. */
async function giveAccess(graph: GraphClient, pass: string, alias: string, url: string, recipients: readonly string[]): Promise<{ failure: ToolFailure; isCertain: boolean } | undefined> {
  const refused = `"${alias}" does not allow this: Microsoft refused to give`;
  try {
    const content = { recipients: recipients.map((email) => ({ email })), roles: ['read'] };
    const response = await graph.request(pass, 'POST', `${sharePath(url)}/permission/grant`, content);
    const { value } = (await response.json()) as { value?: unknown };
    // Microsoft can refuse some of the people in an answer that is good otherwise.
    if (response.status === 207 || (Array.isArray(value) && value.some((each: Permission | null) => each?.error))) {
      return { failure: new Refused(`${refused} some of these people access to the file.`, 'Microsoft Graph refused some of the people of a sharing link'), isCertain: false };
    }
    if (!Array.isArray(value) || value.length === 0) throw new GraphError('Microsoft Graph did not say who has access');
    return undefined;
  } catch (error) {
    return isRefusal(error)
      ? { failure: new Refused(`${refused} these people access to the file.`, reasonOf(error)), isCertain: true }
      : { failure: new ToolFailure('Microsoft did not say whether it gave these people access to the file.', reasonOf(error)), isCertain: false };
  }
}

/** No tool deletes anything. */
const END_IT = 'The person can end it in OneDrive, under Manage access.';

/** A failure of an email whose links are there already: Claude is told of those too. */
function withLinks(failure: ToolFailure, shared: readonly SharedFile[], recipients: readonly string[]): ToolFailure {
  const { text, reason, microsoftText } = failure;
  // What the card makes of it stays the same.
  const Kind = failure instanceof DraftStays ? DraftStays : ToolFailure;
  const which = shared.length === 1 ? 'The sharing link to 1 file exists' : `The sharing links to ${shared.length} files exist`;
  const links = shared.map(({ name, until }) => `${quoted(name)}, view only, until ${dayOf(until)}, for ${recipients.join(', ')}`);
  return new Kind(
    `${text} ${which} now, and the recipients may be able to open what it leads to. ${END_IT}`,
    reason,
    [...(microsoftText === undefined ? [] : [microsoftText]), `Sharing links: ${links.join('; ')}`].join('\n'),
  );
}

/** The same for the person, on the approval card: which file, and which links are there now. */
function linksOnCard(failure: ToolFailure, file: LargeFile, { unused, shared, isUnsure }: { unused: readonly LargeFile[]; shared: readonly LargeFile[]; isUnsure: boolean }): string {
  const names = (files: readonly LargeFile[]) => files.map(({ name }) => quoted(name)).join(', ');
  const links = [
    ...(unused.length > 0 ? [`A link to ${names(unused)} exists, and nobody was given access to it.`] : []),
    ...(shared.length > 0 ? [`A link to ${names(shared)} exists, and people in To and Cc may be able to open the file with it.`] : []),
    ...(isUnsure ? [`A link to ${names([file])} may be there. The connector gave nobody access to it.`] : []),
  ];
  const why =
    failure instanceof Refused
      ? `The firm or the site does not allow sharing this file outside: ${names([file])}.`
      : `${failure.text} The file: ${names([file])}.`;
  return [why, 'No email was sent.', ...links, 'You can end a link in OneDrive, under Manage access.'].join(' ');
}

/**
 * Makes the links after the yes. Nobody is given access before every link has been read back and is as approved, and
 * nothing is tried again.
 */
async function shareFiles(graph: GraphClient, pass: string, alias: string, files: readonly LargeFile[], recipients: readonly string[]): Promise<SharedFile[]> {
  const made: SharedFile[] = [];
  const shared: SharedFile[] = [];
  /** `file` stopped it. With `isUnsure` a link to it may or may not be there. */
  const stop = (wrong: ToolFailure, file: LargeFile, isUnsure: boolean) => {
    const { text, reason } = wrong;
    const unsure = isUnsure ? file : undefined;
    // Every link that was made is named, those that nobody was given access to as well.
    const unused = made.filter((file) => !shared.includes(file));
    const isOne = unused.length === 1;
    const own = [
      text,
      `Nothing was sent${shared.length > 0 ? '.' : ', and the connector gave nobody access.'}`,
      ...(unused.length > 0
        ? [`${isOne ? 'A sharing link' : `Sharing links to ${unused.length} files`} that nobody was given access to ${isOne ? 'exists' : 'exist'} now. ${END_IT}`]
        : []),
      ...(unsure ? [`A sharing link to the file that stopped it may still be there. ${END_IT}`] : []),
    ].join(' ');
    const named = [
      ...(unused.length > 0 ? [`Links given to nobody: ${unused.map(({ name, until }) => `${quoted(name)}, until ${dayOf(until)}`).join('; ')}`] : []),
      ...(unsure ? [`The file that stopped it: ${quoted(unsure.name)}`] : []),
    ].join('\n');
    const failure = new ToolFailure(own, reason, named || undefined);
    const told = shared.length > 0 ? withLinks(failure, shared, recipients) : failure;
    return new LinkStopped(told.text, told.reason, told.microsoftText, linksOnCard(wrong, file, { unused, shared, isUnsure }));
  };
  for (const file of files) {
    try {
      made.push(await makeLink(graph, pass, alias, file, recipients));
    } catch (error) {
      throw error instanceof ToolFailure ? stop(error, file, true) : error;
    }
  }
  for (const file of made) {
    const wrong = await giveAccess(graph, pass, alias, file.url, recipients);
    if (!wrong?.isCertain) shared.push(file);
    if (wrong) throw stop(wrong.failure, file, false);
  }
  return shared;
}

/** The text of an email with its links below. Without the addresses, for the page, it says where they will be. */
export function textWithLinks(text: string, files: readonly { name: string; size: number; url?: string }[]): string {
  if (files.length === 0) return text;
  const lines = files.map(({ name, size, url }) => `${onOneLine(name)} (${sizeOf(size)}): ${url ?? '(the link, made after the yes)'}`);
  return `${text}\n\n${files.length === 1 ? 'A file' : 'Files'} to view online, for the people this email was sent to:\n${lines.join('\n')}`;
}

/** For the answer after a send. */
function saysLinks(shared: readonly SharedFile[]): string {
  const went = shared.length === 1 ? '1 file went as a sharing link' : `${shared.length} files went as sharing links`;
  return `${went}, view only, until ${[...new Set(shared.map(({ until }) => dayOf(until)))].join(' and ')}.`;
}

/** What `sendWithLinks` needs to know of an email. */
interface Email {
  alias: string;
  people: Recipients;
  large: readonly LargeFile[];
  /** What the audit row holds of the email before its draft is made. */
  itemIds: readonly string[];
}

/**
 * Makes the links of an email, if it has any, and then sends it with `send`. The audit row holds the files' IDs
 * before anything is changed about them, and Claude is told of links that are there when the email fails.
 */
export async function sendWithLinks(
  graph: GraphClient,
  filesPass: string | undefined,
  { alias, people, large, itemIds }: Email,
  context: RunContext,
  send: (shared: readonly SharedFile[], context: RunContext) => Promise<ToolResult>,
): Promise<ToolResult> {
  if (large.length === 0) return send([], context);
  if (filesPass === undefined) throw new GraphError('there is no pass for files');
  // An email with anybody in Bcc was refused before the person was asked.
  const recipients = [...people.to, ...people.cc];
  const ids = large.map(({ id }) => id);
  await context.saveItemIds([...ids, ...itemIds]);
  const shared = await shareFiles(graph, filesPass, alias, large, recipients);
  try {
    const sent = await send(shared, { ...context, saveItemIds: (more) => context.saveItemIds([...ids, ...more]) });
    return { ...sent, itemIds: [...ids, ...sent.itemIds], text: `${sent.text ?? ''} ${saysLinks(shared)}` };
  } catch (error) {
    throw error instanceof ToolFailure ? withLinks(error, shared, recipients) : error;
  }
}
