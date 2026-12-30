import { GRAPH, TENANT, type HarnessOptions, type OutboundCall } from './helpers.js';
import { connectedTeams, TEXT } from './sample-chat.js';
import { callTool, codeIn } from './sample-tools.js';

/** A team as Microsoft's list of the person's teams gives it. */
export interface Team {
  id: string;
  displayName: string;
  isArchived?: boolean | null;
}

/** A channel as Microsoft's list of a team's channels gives it. */
export interface Channel {
  id: string;
  displayName: string;
  membershipType?: string;
  isArchived?: boolean | null;
}

export const team = (id: number, displayName: string): Team => ({
  id: `77777777-7777-4777-8777-${String(id).padStart(12, '0')}`,
  displayName,
  isArchived: false,
});
export const channel = (id: number, displayName: string, membershipType = 'standard'): Channel => ({
  id: `19:sample-channel-${id}@thread.tacv2`,
  displayName,
  membershipType,
});

export const TEAM = team(1, 'Sample Alpha Team');
export const OTHER_TEAM = team(2, 'Sample Beta Team');
export const CHANNEL = channel(1, 'Sample Notices');
export const PRIVATE_CHANNEL = channel(2, 'Sample Private Room', 'private');
/** In the other team, under the same name. */
export const OTHER_CHANNEL = channel(3, 'Sample Notices');
export const POST_ID = '1700000000002';

export const POST = { alias: 'work', team: 'Sample Alpha Team', channel: 'Sample Notices', text: TEXT };

export interface TeamsAtMicrosoft {
  /** The person's teams, page by page. */
  teams: Team[][];
  /** Each team's channels, page by page, by the team's ID. */
  channels: Record<string, Channel[][]>;
  /** The teams in which the person is only in a shared channel, page by page. Those in `channels` too list their channels to the person. */
  associated?: object[][];
  /** The channels that others share with each team, page by page, by the ID of that team. */
  incoming?: Record<string, object[][]>;
}

/** A channel of the team with this ID, as Microsoft gives it to a team that it is shared with. */
export const incoming = (id: number, displayName: string, homeId: string, fields: Record<string, unknown> = {}) => {
  const shared = channel(id, displayName, 'shared');
  return { ...shared, '@odata.id': `${GRAPH}/tenants/${TENANT}/teams/${homeId}/channels/${shared.id}`, ...fields };
};

/** Microsoft's lists, which come in pages, and its answer to a post. */
export function channelsStub(microsoft: TeamsAtMicrosoft) {
  const pageOf = (pages: unknown[][], { origin, pathname, searchParams }: URL) => {
    const page = Number(searchParams.get('$skiptoken') ?? 0);
    const more = page + 1 < pages.length ? { '@odata.nextLink': `${origin}${pathname}?$skiptoken=${page + 1}` } : {};
    return Response.json({ value: pages[page], ...more });
  };
  return ({ url, body }: OutboundCall): Response | undefined => {
    if (!url.startsWith(GRAPH)) return undefined;
    const address = new URL(url);
    if (address.pathname === '/v1.0/me/joinedTeams') return pageOf(microsoft.teams, address);
    if (address.pathname === '/v1.0/me/teamwork/associatedTeams') {
      // Microsoft names those that the person is in as well.
      const own = microsoft.teams.map((page) => page.map(({ id, displayName }) => ({ id, displayName, tenantId: TENANT })));
      return pageOf([...own, ...(microsoft.associated ?? [])], address);
    }
    const [, sharedWith = ''] = /^\/v1\.0\/teams\/([^/]+)\/incomingChannels$/.exec(address.pathname) ?? [];
    if (sharedWith) return microsoft.channels[sharedWith] ? pageOf(microsoft.incoming?.[sharedWith] ?? [[]], address) : new Response(null, { status: 403 });
    const [, teamId = '', rest] = /^\/v1\.0\/teams\/([^/]+)\/channels(\/.+)?$/.exec(address.pathname) ?? [];
    const pages = microsoft.channels[teamId];
    if (!pages) return teamId && rest === undefined ? new Response(null, { status: 403 }) : undefined;
    if (rest === undefined) return pageOf(pages, address);
    const isPost = body !== '' && pages.flat().some(({ id }) => rest === `/${encodeURIComponent(id)}/messages`);
    return isPost ? Response.json({ id: POST_ID }, { status: 201 }) : undefined;
  };
}

/** As `connectedTeams`, with two teams and their channels at Microsoft. `microsoft` may be changed. */
export async function connectedChannels({ graph, ...options }: HarnessOptions = {}) {
  const microsoft: TeamsAtMicrosoft = {
    teams: [[TEAM, OTHER_TEAM]],
    channels: { [TEAM.id]: [[CHANNEL, PRIVATE_CHANNEL]], [OTHER_TEAM.id]: [[OTHER_CHANNEL]] },
  };
  const stub = channelsStub(microsoft);
  const { h, browser, token, setReadOnly, graphCalls, changes, scopes, send } = await connectedTeams({
    graph: (call) => graph?.(call) ?? stub(call),
    ...options,
  });
  const post = (args: Record<string, unknown> = {}) => callTool(h, token, 'cec_post_channel_message', { ...POST, ...args });
  /** The preview, then the same call again with its code. */
  const confirm = async (args: Record<string, unknown> = {}) =>
    post({ ...args, confirm_code: codeIn((await post(args)).text) });
  return { h, browser, token, setReadOnly, graphCalls, changes, scopes, microsoft, post, confirm, send };
}
