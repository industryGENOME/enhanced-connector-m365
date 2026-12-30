import { createHash } from 'node:crypto';
import { AccountChangedError, type AccountStore, type LinkedAccount } from '../accounts/store.js';
import { waitInCall } from '../busy.js';
import type { Account } from '../config.js';
import { NotBegun } from '../tools.js';
import { SignInError, SignInRefusedError, type MicrosoftClient } from './sign-in.js';

export const GRAPH = 'https://graph.microsoft.com/v1.0';
/** For each request. Our own choice of number. */
const TIMEOUT_MS = 15_000;
/** One sharing permission of one item, made of plain IDs alone, so that no part of it can lead to anything else. */
const PERMISSION_PATH = /^\/drives\/[\w!-]{1,300}\/items\/[\w!-]{1,300}\/permissions\/(?:[\w!-]|%3D|%2B){1,500}$/;

/**
 * Requests under way at once for one person. Of a mailbox Microsoft takes 4 from one app, and contacts and To Do
 * count as the mailbox. Teams and Planner have turns of their own, one at a time.
 */
const AT_ONCE = { mailbox: 3, teams: 1, planner: 1 };
type Lane = keyof typeof AT_ONCE;
/** Between two requests for the same chat, channel or list of chats. */
const PAUSE_MS = 1000;
const TEAMS = /^\/(?:me\/|users\/[^/?]+\/)?(?:chats|teams|joinedTeams|teamwork)(?:[/?(]|$)/;
const PLANNER = /^\/(?:me\/|users\/[^/?]+\/|groups\/[^/?]+\/)?planner(?:[/?]|$)/;
/** Files in OneDrive and SharePoint, which have another limit and take no turn. Whatever is not named here takes one. */
const FILES = /^\/(?:me\/drive|drives|sites|shares|search\/query)(?:[/:?]|$)/;
/** Where Microsoft does not say how long to wait, or not in a way that can be read. */
const USUAL_WAIT_MS = 2000;
/** For a pass whose time Microsoft does not say. */
const USUAL_PASS_S = 3600;

/** The search of Teams messages and of nothing else. It is a POST that only reads. */
function isTeamsSearch(path: string, content: object | undefined): boolean {
  const { requests } = (content ?? {}) as { requests?: { entityTypes?: unknown }[] };
  return path === '/search/query' && Array.isArray(requests) && requests.length > 0 && requests.every(({ entityTypes }) => String(entityTypes) === 'chatMessage');
}

/** Whose turns a request takes, or undefined for one that takes none. */
function laneOf(path: string, content: object | undefined): Lane | undefined {
  if (TEAMS.test(path) || isTeamsSearch(path, content)) return 'teams';
  if (PLANNER.test(path)) return 'planner';
  return FILES.test(path) ? undefined : 'mailbox';
}

/** The one chat, channel or list of chats that a request is for. Microsoft's own next pages can write an ID in another way. */
function placeOf(path: string, person: string): string | undefined {
  if (/^\/(?:me|users\/[^/?]+)\/chats(?:\?|$)/.test(path)) return `chats of ${person}`;
  const [, chat, channel] = /^\/(?:(?:me|users\/[^/?]+)\/)?(?:chats(?:\/|\(')([^/?')]+)|teams[^?]*?\/channels(?:\/|\(')([^/?')]+))/.exec(path) ?? [];
  const id = chat ?? channel;
  try {
    return id && decodeURIComponent(id);
  } catch {
    return id;
  }
}

/** All that may be sent a second time: a GET, the move of one email and the search of Teams messages. Never make this a list of what may not. */
const mayRepeat = (method: string, path: string, content: object | undefined) =>
  method === 'GET' || (method === 'POST' && (/^\/me\/messages\/[^/?]+\/move$/.test(path) || isTeamsSearch(path, content)));

/** Graph did not do what was asked. Safe to log: the message is ours and holds none of Microsoft's text. */
export class GraphError extends Error {
  /** `status` is Graph's own answer, when it was the answer that was wrong. */
  constructor(
    message: string,
    readonly status?: number,
  ) {
    super(message);
  }
}

/** Why a step failed, for the app's log. Of any other error only the name, as its message could carry content. */
export function reasonOf(error: unknown): string {
  const isOurs = [SignInError, GraphError, AccountChangedError].some((ours) => error instanceof ours);
  if (!(error instanceof Error)) return 'unknown';
  return isOurs ? error.message : error.name;
}

/** The ID of what Graph says it made. */
export async function idOf(made: Response): Promise<string> {
  const { id } = (await made.json()) as { id?: unknown };
  if (typeof id !== 'string' || !id) throw new GraphError('Microsoft Graph gave no ID for what it made');
  return id;
}

/**
 * The path, for `request`, of a next page that Graph names by its whole address. Undefined when that is not an
 * address within Microsoft Graph v1.0: the pass must go nowhere else.
 */
export function pathOf(link: unknown): string | undefined {
  // Parsed first, so that dots, a user name or a port cannot make another address look like Graph's.
  const address = typeof link === 'string' ? URL.parse(link)?.href : undefined;
  return address?.startsWith(`${GRAPH}/`) ? address.slice(GRAPH.length) : undefined;
}

/** What to tell Claude when the account's stored sign-in gave no pass. */
function signInProblem(alias: string, error: unknown): string {
  if (error instanceof SignInRefusedError) {
    return `Microsoft no longer accepts the stored sign-in of "${alias}". Link the account again on the Linked accounts page.`;
  }
  if (error instanceof AccountChangedError) return `"${alias}" was changed on the Linked accounts page in the meantime.`;
  return `The stored sign-in of "${alias}" could not be used.`;
}

/** The turns of one person, given in the order they were asked for. */
class Turns {
  #left: number;
  readonly #waiting: (() => void)[] = [];

  constructor(atOnce: number) {
    this.#left = atOnce;
  }

  async take(): Promise<void> {
    if (this.#left > 0) this.#left -= 1;
    else await new Promise<void>((resolve) => this.#waiting.push(resolve));
  }

  give(): void {
    const next = this.#waiting.shift();
    if (next) next();
    else this.#left += 1;
  }
}

/** One person at Microsoft, with the turns of each kind. */
class Person {
  readonly turns: Record<Lane, Turns> = {
    mailbox: new Turns(AT_ONCE.mailbox),
    teams: new Turns(AT_ONCE.teams),
    planner: new Turns(AT_ONCE.planner),
  };

  constructor(readonly name: string) {}
}

/**
 * One request at a time for the same chat, channel or list of chats, and a second from the end of one to the next, whoever
 * makes them. An ID is forgotten a second after its last request.
 */
class Places {
  readonly #places = new Map<string, { turn: Turns; wanted: number; until: number }>();

  async take(name: string): Promise<void> {
    const place = this.#places.get(name) ?? { turn: new Turns(1), wanted: 0, until: 0 };
    this.#places.set(name, place);
    place.wanted += 1;
    await place.turn.take();
    for (;;) {
      const left = place.until - Date.now();
      // More than the whole pause can only be a clock that was set back.
      if (left <= 0 || left > PAUSE_MS) return;
      await new Promise<void>((resolve) => setTimeout(() => resolve(), left));
    }
  }

  /** Only after `take`, once for each. */
  give(name: string): void {
    const place = this.#places.get(name);
    if (!place) return;
    const until = Date.now() + PAUSE_MS;
    place.until = until;
    place.wanted -= 1;
    place.turn.give();
    setTimeout(() => place.wanted === 0 && place.until === until && this.#places.delete(name), PAUSE_MS).unref();
  }
}

/** An answer whose request still holds its turn. */
export interface Sent {
  answer: Response;
  /** Call it once nothing more of the answer is read, whatever came of it. A second time does nothing. */
  giveBack(): void;
}

/** How long Microsoft asks to wait: a number of seconds, or a date. */
function waitOf({ headers }: Response): number {
  const asked = headers.get('retry-after')?.trim() ?? '';
  if (/^\d+$/.test(asked)) return Number(asked) * 1000;
  const at = /^[A-Z][a-z]{2}, .* GMT$/.test(asked) ? Date.parse(asked) : NaN;
  return Number.isNaN(at) ? USUAL_WAIT_MS : Math.max(0, at - Date.now());
}

const hashOf = (pass: string) => createHash('sha256').update(pass).digest('hex');

/**
 * The one way of every request to Microsoft Graph that has a limit: at most 3 at once for each mailbox, one at a time in
 * Teams and in Planner, and one more try after a 429 for the few that may have one.
 */
export class Outbox {
  /** By a hash of the pass, so that no pass is kept. Each is forgotten when its pass ends. */
  readonly #people = new Map<string, { person: Person }>();
  /** For a pass that has ended: Microsoft refuses it, and until then the limit holds all the same. */
  readonly #others = new Person('');
  readonly #places = new Places();

  /** That this pass is for this mailbox, for as long as it can be used. */
  know(pass: string, mailbox: string, seconds = USUAL_PASS_S): void {
    const known = [...this.#people.values()].find(({ person }) => person.name === mailbox);
    const entry = { person: known?.person ?? new Person(mailbox) };
    const key = hashOf(pass);
    this.#people.set(key, entry);
    // The same pass can come again, and then lasts by its newer entry.
    setTimeout(() => this.#people.get(key) === entry && this.#people.delete(key), seconds * 1000).unref();
  }

  /**
   * `ask` makes the request, with a time limit that starts there: waiting for a turn is not part of it. `content`
   * tells a search of Teams messages from one of files, which have the same address.
   */
  async send(pass: string, method: string, path: string, ask: () => Promise<Response>, content?: object): Promise<Sent> {
    const person = this.#people.get(hashOf(pass))?.person ?? this.#others;
    const lane = laneOf(path, content);
    const turns = lane && person.turns[lane];
    const place = lane === 'teams' ? placeOf(path, person.name) : undefined;
    const once = async (): Promise<Sent> => {
      await turns?.take();
      let isBack = false;
      const giveBack = () => {
        if (isBack) return;
        isBack = true;
        if (place !== undefined) this.#places.give(place);
        turns?.give();
      };
      try {
        if (place !== undefined) await this.#places.take(place);
        return { answer: await ask(), giveBack };
      } catch (error) {
        giveBack();
        throw error;
      }
    };
    const first = await once();
    if (first.answer.status !== 429 || !mayRepeat(method, path, content)) return first;
    // Whoever waits holds no turn.
    first.giveBack();
    void first.answer.body?.cancel().catch(() => undefined);
    return (await waitInCall(waitOf(first.answer))) ? once() : first;
  }
}

/** All of an answer, so that its request is over when the turn is given back. One that breaks off does so where it is read. */
async function whole(answer: Response): Promise<Response> {
  if (!answer.body) return answer;
  const { status, headers } = answer;
  try {
    return new Response(await answer.arrayBuffer(), { status, headers });
  } catch (error) {
    return new Response(new ReadableStream({ start: (controller) => controller.error(error) }), { status, headers });
  }
}

export interface GraphDeps {
  /** The copy's own accounts, with the registration each one signs in through. */
  configured: readonly Account[];
  accounts: AccountStore;
  microsoft: MicrosoftClient;
  fetch: typeof fetch;
  outbox: Outbox;
}

/** How every tool acts on an account at Microsoft. */
export interface GraphClient {
  /**
   * A pass to the account for this one call, for these permissions and `offline_access` only. It stays
   * in memory. When there is none it throws what to tell Claude, ending in `nothingHappened`.
   */
  passFor(personId: string, linked: LinkedAccount, permissions: readonly string[], nothingHappened: string): Promise<string>;
  /**
   * One request, which waits for its turn at the mailbox, in Teams or in Planner. After a 429 a GET, the move of one email and
   * the search of Teams messages are sent once more, and nothing else ever is, whatever Microsoft answers.
   * Throws unless Graph accepts it.
   * `prefer` is one more wish about the form of the answer, and `timeoutMs` the time a request with a file gets.
   * With `version` the request is for the item at that version alone, where Microsoft looks at it.
   */
  request(
    pass: string,
    method: 'GET' | 'POST' | 'PATCH',
    path: string,
    content?: object,
    prefer?: string,
    timeoutMs?: number,
    version?: string,
  ): Promise<Response>;
  /**
   * Ends the one sharing permission at this path, `/drives/{id}/items/{id}/permissions/{id}`. The only DELETE there is:
   * for any other path it throws before a request is made. `request` must never learn the method.
   */
  endPermission(pass: string, path: string): Promise<void>;
}

export function createGraphClient({ configured, accounts, microsoft, fetch, outbox }: GraphDeps): GraphClient {
  return {
    async passFor(personId, linked, permissions, nothingHappened) {
      const scopes = [...permissions.map((name) => `https://graph.microsoft.com/${name}`), 'offline_access'];
      try {
        let lasts: number | undefined;
        const pass = await accounts.renewSignIn(personId, linked, async (refreshToken) => {
          const account = configured.find(({ alias }) => alias === linked.alias);
          if (!account) throw new SignInError('this copy has no such account');
          const renewed = await microsoft.renew(account, refreshToken, scopes);
          lasts = renewed.expiresIn;
          return renewed;
        });
        outbox.know(pass, linked.identity, lasts);
        return pass;
      } catch (error) {
        throw new NotBegun(`${signInProblem(linked.alias, error)} ${nothingHappened}`, reasonOf(error));
      }
    },

    async request(pass, method, path, content, prefer, timeoutMs = TIMEOUT_MS, version) {
      const { answer, giveBack } = await outbox.send(pass, method, path, () =>
        fetch(`${GRAPH}${path}`, {
          method,
          headers: {
            authorization: `Bearer ${pass}`,
            // An item keeps this kind of ID when it moves, as a message does from Drafts to Sent Items.
            prefer: ['IdType="ImmutableId"', ...(prefer ? [prefer] : [])].join(', '),
            ...(content ? { 'content-type': 'application/json' } : {}),
            ...(version === undefined ? {} : { 'if-match': version }),
          },
          ...(content ? { body: JSON.stringify(content) } : {}),
          // The pass goes to Microsoft Graph and nowhere else.
          redirect: 'error',
          signal: AbortSignal.timeout(timeoutMs),
        }),
        content,
      );
      try {
        if (!answer.ok) throw new GraphError(`Microsoft Graph answered ${answer.status}`, answer.status);
        return await whole(answer);
      } finally {
        giveBack();
      }
    },

    async endPermission(pass, path) {
      if (!PERMISSION_PATH.test(path)) throw new NotBegun('This is not a sharing link that the connector can end. Nothing was changed.', 'a DELETE to another path was refused');
      const response = await fetch(`${GRAPH}${path}`, {
        method: 'DELETE',
        headers: { authorization: `Bearer ${pass}` },
        // The pass goes to Microsoft Graph and nowhere else.
        redirect: 'error',
        signal: AbortSignal.timeout(TIMEOUT_MS),
      });
      if (!response.ok) throw new GraphError(`Microsoft Graph answered ${response.status}`, response.status);
    },
  };
}
