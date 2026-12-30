import type { LinkedAccount } from '../accounts/store.js';
import { ToolFailure, type ReadTool } from '../tools.js';
import { allTeams, CHANNEL_PERMISSIONS, type Place } from './channels.js';
import { reasonOf, type GraphClient } from './graph.js';
import { problemWithName, problemWithTeamsAccount, takesOnly } from './input.js';
import { allChannels, NOT_LISTED, teamsWithSharedOnly, type IncomingChannel } from './shared-channels.js';
import { MOST_TEXT } from './teams.js';

const KINDS = ['standard', 'private', 'shared'];

/** What Microsoft does not say is never taken for a no. */
const archived = ({ entry: { isArchived } }: Place) => `Archived: ${typeof isArchived === 'boolean' ? (isArchived ? 'yes' : 'no') : 'not known'}`;
const kindOf = ({ entry: { membershipType } }: Place) => KINDS.find((kind) => kind === membershipType) ?? 'not known';

/** What there is to say of a team in which the account is only in a shared channel. */
function sharedOnly({ entry: { tenantId } }: Place, { identity }: LinkedAccount): string[] {
  // The record's identity is `<tenant ID>.<object ID>`.
  const ownFirm = identity.slice(0, identity.indexOf('.')).toLowerCase();
  const isKnown = typeof tenantId === 'string' && tenantId !== '';
  return ['Only shared channels', ...(!isKnown ? ['Firm: not known'] : tenantId.toLowerCase() === ownFirm ? [] : ['In another firm'])];
}

const linesOfTeam = (team: Place, about: readonly string[] = []) => [team.shown, ...about, archived(team), `Team ID: ${team.id}`];
const linesOfChannel = (channel: Place, about: readonly string[] = []) => [channel.shown, `Kind: ${kindOf(channel)}`, ...about, archived(channel), `Channel ID: ${channel.id}`];
const sharedBy = ({ homeId }: IncomingChannel) => `Shared by another team, whose ID ${homeId === undefined ? 'Microsoft does not give in a known form' : `is ${homeId}`}`;
const numbered = (lines: readonly string[], index: number) => `${index + 1}. ${lines.join('\n')}`;

/** As many of them, from the first on, as one answer holds. */
function thatFit(blocks: readonly string[]): string[] {
  let room = MOST_TEXT;
  const end = blocks.findIndex((block) => (room -= block.length) < 0);
  return end < 0 ? [...blocks] : blocks.slice(0, end);
}

/** cec_list_channels. It exists only on a copy where reading Teams is switched on: see `createApp`. */
export function listChannelsTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_list_channels',
    title: 'Teams: list teams and channels',
    description:
      'Lists the teams that one linked work account is in, or the channels of one team. It gives the name and the ID of each, whether it is archived, and of a channel whether it is standard, private or shared. Channels that other teams share are listed too, where Microsoft gives them. Changes nothing.',
    input: {
      team: { type: 'string', minLength: 1, description: 'The whole name or the ID of a team, to list its channels. Leave it out to list the teams.' },
    },
    problemWith({ team, ...others }, account) {
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'team'], true);
      return problemWithTeamsAccount(account) ?? (team === undefined ? undefined : problemWithName('team', team));
    },

    async read(account, args, personId) {
      const { team: wanted } = args as { team?: string };
      const pass = await graph.passFor(personId, account, CHANNEL_PERMISSIONS, 'Nothing was read.');
      try {
        let head: string[] = [];
        /** Undefined where Microsoft does not list them, which it may do for a team that the account is not in. */
        let lines: string[][] | undefined;
        /** What others share, undefined where it is not given. */
        let shared: string[][] | undefined;
        if (wanted === undefined) {
          const teams = await allTeams(graph, pass);
          if ('refused' in teams) return teams;
          lines = teams.map((team) => linesOfTeam(team));
          shared = (await teamsWithSharedOnly(graph, pass, teams))?.map((team) => linesOfTeam(team, sharedOnly(team, account)));
        } else {
          const found = await allChannels(graph, pass, wanted);
          if ('refused' in found) return found;
          const { team, isOwn, channels, incoming } = found;
          head = [`Team: ${linesOfTeam(team, isOwn ? [] : sharedOnly(team, account)).join('\n')}`];
          lines = channels?.map((channel) => linesOfChannel(channel));
          shared = incoming?.map((channel) => linesOfChannel(channel, [sharedBy(channel)]));
        }
        const blocks = [...(lines ?? []), ...(shared ?? [])].map(numbered);
        const given = thatFit(blocks);
        const [what, where, more] =
          wanted === undefined
            ? ['team', `that "${account.alias}" is in`, `in which "${account.alias}" is only in shared channels`]
            : ['channel', `that "${account.alias}" can see in this team`, 'that other teams share with this one'];
        const howMany = ({ length }: readonly unknown[]) => `${length} ${what}${length === 1 ? '' : 's'}`;
        const own = [
          ...(lines ? [lines.length === 0 ? `No ${what} found ${where}.` : `${howMany(lines)} ${where}.`] : []),
          ...(shared && shared.length > 0 ? [`${howMany(shared)} ${more}.`] : []),
          ...(lines && shared ? [] : [NOT_LISTED]),
          ...(given.length < blocks.length ? [`Only the first ${given.length} fit into one answer. The others can be used by their whole names.`] : []),
        ];
        const shown = [...head, ...given];
        return {
          // None: what was looked at is a place and not an item, and its ID is of no use in the audit row.
          itemIds: [],
          text: own.join(' '),
          ...(shown.length > 0 ? { microsoftText: shown.join('\n\n') } : {}),
        };
      } catch (error) {
        throw new ToolFailure('Microsoft did not give the teams or channels. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
