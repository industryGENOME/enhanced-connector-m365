import type { Refusal } from '../tools.js';
import { allTeams, CHANNELS, channelsPath, isMeant, pickOne, placesOf, TEAMS, wholeList, WITH_SHARED, type NamedPlace, type Place } from './channels.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';

// Channels that other teams share with the account or with one of its teams. All of this is for reading
// alone. A post never goes by any of it: see `findChannel`.

/** Where one of these lists is missing. It never hides the account's own teams and channels. */
export const NOT_LISTED = 'Channels shared by others could not be listed.';

const TEAM_ID = '[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}';
const IS_TEAM_ID = new RegExp(`^${TEAM_ID}$`);
const IS_CHANNEL_ID = /^19:[\w.=+-]{1,300}@thread\.(?:tacv2|skype)$/;
/** The one known form of the address that Microsoft gives with a shared channel. The firm in it is never sent, as Microsoft refuses it. */
const ADDRESS = new RegExp(`^https://graph\\.microsoft\\.com/v1\\.0/tenants/${TEAM_ID}/teams/(${TEAM_ID})/channels/([^/?#]+)$`);
const NO_NAME = '(name not given)';

/** A channel that another team shares with one of the account's. */
export interface IncomingChannel extends NamedPlace {
  /** The ID of the team that it belongs to. Undefined where Microsoft does not say so in the known form. */
  homeId: string | undefined;
}

/** What Microsoft may refuse or not give, or give in a form that is not known. Undefined then, and the log says why. */
async function orNothing<T>(look: () => Promise<T | Refusal>): Promise<T | undefined> {
  try {
    const found = await look();
    if (!(typeof found === 'object' && found !== null && 'refused' in found)) return found as T;
    console.error('Channels shared by others were not given: the list was too long, or went on outside Microsoft Graph');
  } catch (error) {
    console.error(`Channels shared by others were not given: ${reasonOf(error)}`);
  }
  return undefined;
}

async function placesAt(graph: GraphClient, pass: string, path: string, plural: string): Promise<NamedPlace[] | Refusal> {
  const entries = await wholeList(graph, pass, path, plural, WITH_SHARED);
  return 'refused' in entries ? entries : placesOf(entries, plural);
}

const without = <T extends Place>(places: readonly T[], others: readonly Place[]) => places.filter(({ id }) => !others.some((other) => other.id.toLowerCase() === id.toLowerCase()));

/** The teams in which the account is only in a shared channel: Microsoft lists them among its own ones. */
export const teamsWithSharedOnly = (graph: GraphClient, pass: string, own: readonly Place[]): Promise<NamedPlace[] | undefined> =>
  orNothing(async () => {
    const teams = await placesAt(graph, pass, '/me/teamwork/associatedTeams', TEAMS.plural);
    if ('refused' in teams) return teams;
    const others = without(teams, own);
    if (!others.every(({ id }) => IS_TEAM_ID.test(id))) throw new GraphError('Microsoft Graph gave a team an ID in a form that is not known');
    return others;
  });

/** The team in the address of a channel. The address itself is never followed. */
function homeOf({ id, entry }: Place): string | undefined {
  const [, teamId, channel = ''] = ADDRESS.exec(String(entry['@odata.id'])) ?? [];
  try {
    return IS_CHANNEL_ID.test(id) && decodeURIComponent(channel) === id ? teamId : undefined;
  } catch {
    return undefined;
  }
}

const incomingOf = (graph: GraphClient, pass: string, team: Place, own: readonly Place[]): Promise<IncomingChannel[] | undefined> =>
  orNothing(async () => {
    const channels = await placesAt(graph, pass, `/teams/${encodeURIComponent(team.id)}/incomingChannels`, CHANNELS.plural);
    return 'refused' in channels ? channels : without(channels, own).map((channel) => ({ ...channel, homeId: homeOf(channel) }));
  });

/** The one team with this ID or whole name: one that the account is in, and only if there is none, one with a shared channel of it. */
async function findTeam(graph: GraphClient, pass: string, wanted: string): Promise<{ team: Place; isOwn: boolean } | Refusal> {
  const own = await allTeams(graph, pass);
  if ('refused' in own) return own;
  const isOwn = own.some((team) => isMeant(team, wanted));
  const others = isOwn ? [] : await teamsWithSharedOnly(graph, pass, own);
  const team = pickOne([...own, ...(others ?? [])], wanted, TEAMS);
  if ('refused' in team) return others ? team : { ...team, refused: `${team.refused} ${NOT_LISTED}` };
  return { team, isOwn };
}

/** One team and its channels of any kind. A list that is undefined was not given. */
export interface TeamWithChannels {
  team: Place;
  isOwn: boolean;
  channels: Place[] | undefined;
  incoming: IncomingChannel[] | undefined;
}

/** One team, archived or not, with all of its channels and those that others share with it. */
export async function allChannels(graph: GraphClient, pass: string, wanted: string): Promise<TeamWithChannels | Refusal> {
  const found = await findTeam(graph, pass, wanted);
  if ('refused' in found) return found;
  const look = () => placesAt(graph, pass, channelsPath(found.team), CHANNELS.plural);
  // Whether Microsoft lists them to somebody who is only in a shared one is not known. What others share with that team is not the account's.
  if (!found.isOwn) return { ...found, channels: await orNothing(look), incoming: [] };
  const channels = await look();
  return 'refused' in channels ? channels : { ...found, channels, incoming: await incomingOf(graph, pass, found.team, channels) };
}

/** A channel to read. Where another team shares it, `homeId` is that team, by whose ID alone it can be read. */
export interface ToRead {
  team: Place;
  channel: Place;
  homeId?: string;
}

/** One channel of any kind for reading alone, also a shared or an archived one. */
export async function findToRead(graph: GraphClient, pass: string, wanted: { team: string; channel: string }): Promise<ToRead | Refusal> {
  const unnamed = (id: string): Place => ({ id, shown: NO_NAME, entry: {} });
  const isChannelId = IS_CHANNEL_ID.test(wanted.channel);
  const found = await findTeam(graph, pass, wanted.team);
  if ('refused' in found) {
    // The team of a shared channel may be in no list at all. By both IDs Microsoft itself decides whether the account may read it.
    return isChannelId && IS_TEAM_ID.test(wanted.team) ? { team: unnamed(wanted.team), channel: unnamed(wanted.channel) } : found;
  }
  const { team, isOwn } = found;
  if (!isOwn) {
    const channels = await orNothing(() => placesAt(graph, pass, channelsPath(team), CHANNELS.plural));
    const channel = channels && pickOne(channels, wanted.channel, CHANNELS);
    if (channel && !('refused' in channel)) return { team, channel };
    if (isChannelId) return { team, channel: unnamed(wanted.channel) };
    return channel ?? { refused: 'Microsoft does not list the channels of that team to this account, which is only in shared ones there: give the ID of the channel.' };
  }

  const own = await placesAt(graph, pass, channelsPath(team), CHANNELS.plural);
  if ('refused' in own) return own;
  const incoming = own.some((channel) => isMeant(channel, wanted.channel)) ? [] : await incomingOf(graph, pass, team, own);
  const channel = pickOne([...own, ...(incoming ?? [])], wanted.channel, CHANNELS);
  if ('refused' in channel) return incoming ? channel : { ...channel, refused: `${channel.refused} ${NOT_LISTED}` };
  const shared = incoming?.find(({ id }) => id === channel.id);
  if (!shared) return { team, channel };
  if (shared.homeId === undefined) return { refused: 'Another team shares that channel, and Microsoft does not say in a known form which one, so it cannot be read here.' };
  return { team, channel, homeId: shared.homeId };
}
