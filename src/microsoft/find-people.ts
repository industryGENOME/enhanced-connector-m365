import { onOneLine } from '../guardrails/untrusted.js';
import { ToolFailure, type ReadTool, type Refusal, type ToolResult } from '../tools.js';
import { problemWithAccount } from './calendar.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { takesOnly } from './input.js';
import { listMessages } from './mail.js';
import { PEOPLE_PERMISSIONS, PERSON_FIELDS, toPerson } from './people.js';

/** GP-17, besides the one for people: without that Microsoft gives the members of a group without their names. */
const GROUP_PERMISSIONS = [...PEOPLE_PERMISSIONS, 'GroupMember.Read.All'];

const MAX_FOUND = 25;
const MAX_MEMBERS = 200;
const MAX_CHOICES = 50;
const MAX_NAME = 100;
const PAGE_SIZE = 100;

const ID = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
const NO_GROUP = "There is no group with this name or ID in the firm's directory.";

type Entry = Record<string, unknown>;

const onLine = (value: unknown) => (typeof value === 'string' ? onOneLine(value).trim() : '');
/** Text for a filter. A quote mark is written twice, so that it cannot end the text. */
const inQuotes = (text: string) => `'${text.replaceAll("'", "''")}'`;

function problemWithSearch(name: string, value: unknown, least: number): string | undefined {
  const isFine = typeof value === 'string' && value.trim().length >= least && value.length <= MAX_NAME && !/[\p{Cc}\u2028\u2029]/u.test(value);
  return isFine ? undefined : `"${name}" must be ${least} to ${MAX_NAME} characters on one line.`;
}

/** Whose name begins with this. Of two words or more, the first or the last may be the family name, in either order. */
function nameFilter(name: string): string {
  const words = name.split(/\s+/);
  const splits = words.length < 2 ? [] : [...new Set([1, words.length - 1])].map((at) => [words.slice(0, at).join(' '), words.slice(at).join(' ')] as const);
  const starts = (field: string, text: string) => `startswith(${field},${inQuotes(text)})`;
  return [
    starts('displayName', words.join(' ')),
    ...(words.length < 2 ? [starts('givenName', name), starts('surname', name)] : []),
    ...splits.flatMap(([a, b]) => [[a, b], [b, a]] as const).map(([given, family]) => `(${starts('givenName', given)} and ${starts('surname', family)})`),
  ].join(' or ');
}

async function findByName(graph: GraphClient, pass: string, name: string): Promise<ToolResult> {
  const path = `/users?$filter=${encodeURIComponent(nameFilter(name))}&${PERSON_FIELDS}&$top=${PAGE_SIZE}`;
  const inFirm = (entries: readonly Entry[]) => entries.map(toPerson).filter(({ isGuest }) => !isGuest);
  const { messages: entries, isCut } = await listMessages(graph, pass, path, { what: 'people', isEnough: (soFar) => inFirm(soFar).length > MAX_FOUND });
  const people = inFirm(entries);
  const guests = entries.length - people.length;
  const given = people.slice(0, MAX_FOUND).map(({ shown }) => shown);
  const count = given.length === 0 ? 'No colleague' : given.length === 1 ? '1 colleague' : `${given.length} colleagues`;
  return {
    itemIds: [],
    text: [
      `${count} found by this name in the firm's directory.`,
      ...(isCut || people.length > MAX_FOUND ? ['There are more than these: give more of the name.'] : []),
      ...(guests > 0 ? [`Guests of the firm are left out: ${guests}.`] : []),
    ].join(' '),
    ...(given.length > 0 ? { microsoftText: given.toSorted((a, b) => a.localeCompare(b)).join('\n') } : {}),
  };
}

const groupLine = ({ id, displayName }: Entry) => `${onLine(displayName) || '(no name)'} (group ID: ${onLine(id)})`;

/** The one group with this ID or this whole name. Never the closest match, as for teams and channels. */
async function findGroup(graph: GraphClient, pass: string, wanted: string): Promise<Entry | Refusal> {
  const FIELDS = '$select=id,displayName';
  if (ID.test(wanted)) {
    try {
      return (await (await graph.request(pass, 'GET', `/groups/${wanted}?${FIELDS}`)).json()) as Entry;
    } catch (error) {
      if (error instanceof GraphError && error.status === 404) return { refused: NO_GROUP };
      throw error;
    }
  }
  const search = async (filter: string) => {
    const path = `/groups?$filter=${encodeURIComponent(filter)}&${FIELDS}&$top=${MAX_CHOICES}`;
    return listMessages(graph, pass, path, { what: 'groups', isEnough: () => true });
  };
  const named = await search(`displayName eq ${inQuotes(wanted)}`);
  if (named.messages.length === 1 && !named.isCut) return named.messages[0] as Entry;
  const isNamed = named.messages.length > 0;
  const { messages: choices, isCut } = isNamed ? named : await search(`startswith(displayName,${inQuotes(wanted)})`);
  if (choices.length === 0) return { refused: NO_GROUP };
  const why = isNamed ? 'More than one group has this name: give the group ID of one.' : 'No group has exactly this name. Groups whose names begin with it are listed.';
  const more = isNamed ? ' There are more than these.' : ' There are more than these: give more of the name.';
  return {
    refused: isCut ? why + more : why,
    microsoftText: choices.map(groupLine).join('\n'),
  };
}

/** One member on one line, and whether Microsoft gave all of it. Undefined where it gave neither name nor address. */
function memberOf(entry: Entry): { line?: string; isWhole: boolean; isGroup: boolean } {
  // Without a type it counts as a person, the usual member.
  const type = onLine(entry['@odata.type']).replace('#microsoft.graph.', '') || 'user';
  const [name, address] = [onLine(entry.displayName), onLine(entry.mail) || onLine(entry.userPrincipalName)];
  const isGroup = type === 'group';
  const hasAddress = type === 'user' || type === 'orgContact';
  if (!name && !(hasAddress && address)) return { isWhole: false, isGroup };
  if (isGroup) return { line: `${name} (a group, group ID: ${onLine(entry.id)})`, isWhole: true, isGroup };
  if (!hasAddress) return { line: `${name} (not a person)`, isWhole: true, isGroup };
  const isGuest = /#EXT#/i.test(onLine(entry.userPrincipalName));
  const note = type === 'orgContact' ? ' (contact, may be outside the firm)' : isGuest ? ' (guest, not in the firm)' : '';
  return { line: `${name || '(no name)'} <${address || 'address not given'}>${note}`, isWhole: name !== '' && address !== '', isGroup };
}

async function membersOf(graph: GraphClient, pass: string, wanted: string): Promise<ToolResult | Refusal> {
  const group = await findGroup(graph, pass, wanted);
  if ('refused' in group) return group as unknown as Refusal;
  if (typeof group.id !== 'string' || !ID.test(group.id)) throw new GraphError('Microsoft Graph gave a group without a usable ID');
  const path = `/groups/${group.id}/members?${PERSON_FIELDS}&$top=${PAGE_SIZE}`;
  const { messages: entries, isCut } = await listMessages(graph, pass, path, { what: 'members', isEnough: (soFar) => soFar.length > MAX_MEMBERS });
  const members = entries.slice(0, MAX_MEMBERS).map(memberOf);
  const missing = members.filter(({ isWhole }) => !isWhole).length;
  const groups = members.filter(({ isGroup }) => isGroup).length;
  const own =
    members.length === 0
      ? ['Microsoft gives no members for this group. It may be empty, or its members may be hidden.']
      : [
          `${members.length} member${members.length === 1 ? '' : 's'} of 1 group.`,
          // That the names come with the permissions there are is not proven (SRC-60), so it is never taken for granted.
          ...(missing > 0 ? [`This list is not complete: Microsoft left out the name or address of ${missing} member${missing === 1 ? '' : 's'}.`] : []),
          ...(isCut || entries.length > MAX_MEMBERS ? [`This list is not complete: the group has more than ${members.length} members.`] : []),
          ...(groups > 0 ? [`Groups inside it: ${groups}, whose own members are not listed. Call again with the group ID of one for those.`] : []),
        ];
  const lines = members.flatMap(({ line }) => (line === undefined ? [] : [line]));
  return { itemIds: [], text: own.join(' '), microsoftText: [`Group: ${groupLine(group)}`, ...lines].join('\n') };
}

/** cec_find_people. It exists only on a copy where the calendar is switched on: see `createApp`. */
export function findPeopleTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_find_people',
    title: 'Calendar: find people',
    description: `Finds colleagues by name in the firm's directory, or lists who is in a group. It gives each by name and email address, at most ${MAX_FOUND} colleagues or ${MAX_MEMBERS} members, and says when a list is not complete. Give "name" or "group", not both. Nobody outside the firm is found by name. Changes nothing.`,
    input: {
      name: { type: 'string', minLength: 2, maxLength: MAX_NAME, description: 'The name of a colleague, or how it begins.' },
      group: { type: 'string', maxLength: MAX_NAME, description: 'The whole name of a group, or its group ID, to list its members.' },
    },
    problemWith({ name, group, ...others }, account) {
      const problem = problemWithAccount(account);
      if (problem !== undefined) return problem;
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'name', 'group'], true);
      if ((name === undefined) === (group === undefined)) return 'Give "name" or "group", and not both.';
      return group === undefined ? problemWithSearch('name', name, 2) : problemWithSearch('group', group, 1);
    },

    async read(account, args, personId) {
      const { name, group } = args as { name?: string; group?: string };
      const pass = await graph.passFor(personId, account, group === undefined ? PEOPLE_PERMISSIONS : GROUP_PERMISSIONS, 'Nothing was read.');
      try {
        return group === undefined ? await findByName(graph, pass, String(name).trim()) : await membersOf(graph, pass, group.trim());
      } catch (error) {
        throw new ToolFailure(`Microsoft did not give the ${group === undefined ? 'names' : 'group'}. Nothing was changed.`, reasonOf(error));
      }
    },
  };
}
