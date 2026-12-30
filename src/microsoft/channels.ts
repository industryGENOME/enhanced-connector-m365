import { onOneLine } from '../guardrails/untrusted.js';
import type { Refusal } from '../tools.js';
import { GraphError, pathOf, reasonOf, type GraphClient } from './graph.js';

/** All that finding a team and a channel asks for: GP-18 and GP-19. */
export const CHANNEL_PERMISSIONS = ['Team.ReadBasic.All', 'Channel.ReadBasic.All'];

/** For each list, and for the choices a refusal gives. */
const MAX_PAGES = 10;
const MAX_CHOICES = 50;

type Entry = Record<string, unknown>;

/** A team or a channel. */
export interface Place {
  id: string;
  /** Its full name as Microsoft has it, on one line. From Microsoft, so only ever shown wrapped or `quoted`. */
  shown: string;
  entry: Entry;
}
/** With its name just as Microsoft has it, to compare. */
export interface NamedPlace extends Place {
  name: string;
}

/** The two kinds of list, in the connector's own words. */
export const TEAMS = { argument: 'team', plural: 'teams', one: 'a team this account is in', many: 'teams this account is in' };
export const CHANNELS = {
  argument: 'channel',
  plural: 'channels',
  one: 'a channel this account can see in that team',
  many: 'channels this account can see in that team',
};

const TEAMS_PATH = '/me/joinedTeams';
export const channelsPath = (team: Place) => `/teams/${encodeURIComponent(team.id)}/channels`;
/** Without it Microsoft gives a shared channel as one of a kind that it does not name. */
export const WITH_SHARED = 'include-unknown-enum-members';

/** Every entry of a list, or a refusal: a list that cannot be read whole is not searched in part. */
export async function wholeList(graph: GraphClient, pass: string, path: string, plural: string, prefer?: string): Promise<Entry[] | Refusal> {
  const entries: Entry[] = [];
  let next = path;
  for (let page = 1; page <= MAX_PAGES; page += 1) {
    const answer = (await (await graph.request(pass, 'GET', next, undefined, prefer)).json()) as Entry;
    if (!Array.isArray(answer.value)) throw new GraphError(`Microsoft Graph gave no list of ${plural}`);
    entries.push(...(answer.value as Entry[]));
    const more = answer['@odata.nextLink'];
    if (more === undefined) return entries;
    const following = pathOf(more);
    if (following === undefined) {
      return { refused: `Microsoft's list of ${plural} goes on outside Microsoft Graph, where the connector does not follow it.` };
    }
    next = following;
  }
  return { refused: `Microsoft's list of ${plural} has more than ${MAX_PAGES} pages, too long to search.` };
}

export function placesOf(entries: readonly Entry[], plural: string): NamedPlace[] {
  return entries.map((entry) => {
    const { id, displayName } = entry;
    if (typeof id !== 'string' || !id) throw new GraphError(`Microsoft Graph gave one of the ${plural} no ID`);
    const name = typeof displayName === 'string' ? displayName : '';
    return { id, name, shown: onOneLine(name || '(no name)'), entry };
  });
}

export const isMeant = ({ id, name }: NamedPlace, wanted: string) => id === wanted || name.toLowerCase() === wanted.toLowerCase();

/** The one of these with this ID or this whole name, capitals aside. Never the closest match. */
export function pickOne(places: readonly NamedPlace[], wanted: string, { argument, one, many }: typeof TEAMS): Place | Refusal {
  const matches = places.filter((place) => isMeant(place, wanted));
  const [match, another] = matches;
  if (match && !another) return match;

  // Those with the same name can only be told apart by their IDs.
  const choices = match ? matches.map(({ id, shown }) => `${shown} (${id})`) : places.map(({ shown }) => shown);
  const why = match
    ? `"${argument}" matches ${matches.length} ${many}: give the ID of one.`
    : `"${argument}" is not the whole name or the ID of ${one}.`;
  const cut = choices.length > MAX_CHOICES ? ` The first ${MAX_CHOICES} of ${choices.length} are listed.` : '';
  return {
    refused: `${why}${cut}`,
    ...(choices.length > 0 ? { microsoftText: choices.slice(0, MAX_CHOICES).join('\n') } : {}),
  };
}

async function findOne(graph: GraphClient, pass: string, path: string, wanted: string, kind: typeof TEAMS): Promise<Place | Refusal> {
  const entries = await wholeList(graph, pass, path, kind.plural);
  return 'refused' in entries ? entries : pickOne(placesOf(entries, kind.plural), wanted, kind);
}

/**
 * The one team and the one channel in it that a post is for, each by ID or by whole name, or why it cannot go
 * there. Changes nothing. Throws when a lookup does not finish.
 */
export async function findChannel(
  graph: GraphClient,
  pass: string,
  wanted: { team: string; channel: string },
): Promise<{ team: Place; channel: Place } | Refusal> {
  const team = await findOne(graph, pass, TEAMS_PATH, wanted.team, TEAMS);
  if ('refused' in team) return team;
  const { isArchived } = team.entry;
  if (isArchived === true) return { refused: 'That team is archived.' };
  // When Microsoft does not say, the app does not guess.
  if (isArchived !== false) throw new GraphError('Microsoft Graph did not say whether the team is archived');

  const channel = await findOne(graph, pass, channelsPath(team), wanted.channel, CHANNELS);
  if ('refused' in channel) return channel;
  const { membershipType } = channel.entry;
  if (membershipType !== 'standard' && membershipType !== 'private') {
    return { refused: 'That channel is not a standard or private one. A shared channel can hold people outside the firm.' };
  }
  return { team, channel };
}

// A channel that another team shares is in none of these lists, so nothing can be posted there. For reading them there
// is shared-channels.ts.

/** All teams of the account, archived ones too. For reading alone. */
export async function allTeams(graph: GraphClient, pass: string): Promise<NamedPlace[] | Refusal> {
  const entries = await wholeList(graph, pass, TEAMS_PATH, TEAMS.plural);
  return 'refused' in entries ? entries : placesOf(entries, TEAMS.plural);
}

/** A channel that a message is in. Its team is there only where Microsoft gave it. */
export interface Sought {
  channelId: string;
  teamId?: string;
}

/**
 * These channels by their IDs, each with its team, from the teams of the account, as far as they are found there. No list is
 * read that none of them needs. It never throws: what is not given is not found. For reading alone.
 */
export async function placesOfChannels(graph: GraphClient, pass: string, sought: readonly Sought[]): Promise<Map<string, { team: Place; channel: Place }>> {
  const found = new Map<string, { team: Place; channel: Place }>();
  if (sought.length === 0) return found;
  const noteWhy = (what: string, why: string) => console.error(`The ${what} for messages that were found were not given: ${why}`);
  try {
    const teams = await allTeams(graph, pass);
    if ('refused' in teams) throw new GraphError('the list was too long, or went on outside Microsoft Graph');
    const isNamed = ({ id }: Place) => sought.some(({ teamId }) => teamId === id);
    for (const team of [...teams.filter(isNamed), ...teams.filter((each) => !isNamed(each))]) {
      const left = sought.filter(({ channelId }) => !found.has(channelId));
      if (left.length === 0) break;
      if (!left.some(({ teamId = team.id }) => teamId === team.id)) continue;
      try {
        const entries = await wholeList(graph, pass, channelsPath(team), CHANNELS.plural, WITH_SHARED);
        if ('refused' in entries) throw new GraphError('a list was too long, or went on outside Microsoft Graph');
        for (const channel of placesOf(entries, CHANNELS.plural)) found.set(channel.id, { team, channel });
      } catch (error) {
        noteWhy('channels', reasonOf(error));
        // One team may be closed to the account. Anything else would most likely fail for the next one too.
        if (!(error instanceof GraphError && (error.status === 403 || error.status === 404))) break;
      }
    }
  } catch (error) {
    noteWhy('teams', reasonOf(error));
  }
  return found;
}
