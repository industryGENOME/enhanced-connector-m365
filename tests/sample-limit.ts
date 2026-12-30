import type { OutboundCall } from './helpers.js';

/** Taken here, before any test can put another one in its place. */
const soon = setImmediate;
const AT = 'https://graph.microsoft.com/v1.0';
const FILES = /^\/(?:me\/drive|drives|sites|shares|search)(?:[/:?]|$)/;
const TEAMS = /^\/(?:me\/)?(?:chats|joinedTeams|teams|teamwork)(?:[/?(]|$)/;
const PLANNER = /^\/(?:me\/|groups\/[^/]+\/)?planner(?:[/?]|$)/;

/** One chat, one channel, or the list of chats of the one who asks, as Microsoft counts them. */
function placeOf(path: string, person: string): string | undefined {
  const [, chat, channel] = /^\/(?:me\/)?(?:chats(?:\/|\(')([^/?')]+)|teams\/[^/]+\/channels\/([^/?]+))/.exec(decodeURIComponent(path)) ?? [];
  return chat ?? channel ?? (/^\/me\/chats(?:\?|$)/.test(path) ? `chats of ${person}` : undefined);
}

/**
 * Microsoft's limits for one app: of a fifth request at once for one mailbox it takes none, and answers 429. Files
 * have another limit. For Teams and Planner it is as strict as the connector has to be: one request at once for
 * each person, and in Teams one a second for the same chat, channel or list of chats. Each request is under way for a
 * moment, so that those which are sent together are there together.
 */
export class MicrosoftLimit {
  /** The most at once so far for a mailbox, by the pass that they came with. */
  readonly most = new Map<string, number>();
  /** The same for Teams and for Planner. */
  readonly mostOfTeams = new Map<string, number>();
  readonly mostOfPlanner = new Map<string, number>();
  /** How many were answered with 429 because of a limit. */
  refused = 0;
  readonly #underWay = new Map<string, number>();
  readonly #last = new Map<string, number>();

  async take(call: OutboundCall, answer: () => Response): Promise<Response> {
    const path = call.url.slice(AT.length);
    const person = (call.headers.get('authorization') ?? '').replace('Bearer ', '');
    const isTeams = TEAMS.test(path) || (path.startsWith('/search/query') && call.body.includes('chatMessage'));
    if (!isTeams && FILES.test(path)) return answer();
    const isPlanner = PLANNER.test(path);
    const most = isTeams ? this.mostOfTeams : isPlanner ? this.mostOfPlanner : this.most;
    const allowed = isTeams || isPlanner ? 1 : 4;
    const place = isTeams ? placeOf(path, person) : undefined;
    const isTooSoon = place !== undefined && Date.now() - (this.#last.get(place) ?? -Infinity) < 1000;
    if (place !== undefined) this.#last.set(place, Date.now());
    const lane = `${isTeams ? 'teams' : isPlanner ? 'planner' : 'mailbox'} ${person}`;
    const now = (this.#underWay.get(lane) ?? 0) + 1;
    this.#underWay.set(lane, now);
    most.set(person, Math.max(now, most.get(person) ?? 0));
    try {
      await new Promise<void>((resolve) => soon(() => resolve()));
      if (now <= allowed && !isTooSoon) return answer();
      this.refused += 1;
      return Response.json({ error: { code: 'ApplicationThrottled' } }, { status: 429, headers: { 'retry-after': '1' } });
    } finally {
      this.#underWay.set(lane, (this.#underWay.get(lane) ?? 1) - 1);
    }
  }
}
