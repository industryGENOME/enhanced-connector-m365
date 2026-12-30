import { randomBytes } from 'node:crypto';
import { fileButtons, type FileChange } from './file-card.js';
import { saysMadeBefore, saysSentBefore, type EarlierSend, type SentBefore } from './sent-before.js';
import type { CardContent, Fact, ShownPictures, wholeText } from './shown.js';

const MINUTE = 60_000;
/** How long a request can be answered. */
export const REQUEST_MINUTES = 10;
const LASTS = REQUEST_MINUTES * MINUTE;
/** How long its end is known, from its start. */
const REMEMBERED = 60 * MINUTE;

/** `unsure`: it may or may not be done. */
export type RequestState = 'waiting' | 'sending' | 'sent' | 'unsure' | 'not-sent' | 'withdrawn' | 'expired';

/** What a request is for, as far as its page says so. */
export type RequestKind = 'email' | 'invite' | 'message';

/** What a request is for where nothing is sent as a message: the page then has the words of that tool's card. */
export interface ChangeAsked {
  /** The question at the top of the card. */
  readonly title: string;
  readonly fileChange: FileChange;
  /** How many items it is about, where its end says so. */
  readonly count?: number;
}

/** What the page shows: of a change the very content of its card, and of anything else its facts and its text. */
export type RequestContent = CardContent | ({ facts: readonly Fact[]; pictures?: ShownPictures } & ReturnType<typeof wholeText>);

/** What came of it. */
export interface RequestResult {
  /** The whole answer for Claude, with whatever came from Microsoft wrapped in it. */
  text: string;
  /** What the page says besides its own words, or in their place where it was not sent. For the person alone. */
  onPage?: string;
}

/** What the runner asks the person. */
export interface Question {
  readonly personId: string;
  /** Hash of the tool, account and arguments: how the same call is known when Claude makes it again. */
  readonly call: string;
  /** Hash of the exact action the person is shown. */
  readonly action: string;
  readonly tool: string;
  readonly alias: string;
  /** The Microsoft account behind the alias, which can be linked anew to another. */
  readonly identity: string;
  /** The address and alias the person is shown. */
  readonly sender: string;
  /** Empty once it has ended. */
  args: Record<string, unknown>;
  readonly kind?: RequestKind;
  readonly change?: ChangeAsked;
  /** The IANA name of the time zone its times are told in. */
  readonly zone: string;
  /** Whether it takes the place of a card, because the person's app has an earlier version of that. */
  readonly isForCard?: boolean;
}

/** One exact action that waits for the person's press on the page. All of it is in memory alone, never in a log. */
export interface PageRequest extends Question {
  /** What the address of its page ends with. Never the same as `id`, and in no log. */
  readonly link: string;
  /** What Claude calls it by. It opens no page. */
  readonly id: string;
  readonly askedAt: number;
  readonly until: number;
  readonly earlier?: EarlierSend;
  state: RequestState;
  /** What the page shows. Gone once it has ended. */
  content?: RequestContent;
  result?: RequestResult;
}

interface Kept {
  request: PageRequest;
  timer: NodeJS.Timeout;
}

export interface RequestEnd {
  state: RequestState;
  result: RequestResult;
}

const randomValue = (bytes: number) => randomBytes(bytes).toString('base64url');

/** Whether this has the form of what a page's address ends with. It says nothing of whether there is one. */
export const isRequestLink = (value: unknown): value is string => typeof value === 'string' && /^[\w-]{43}$/.test(value) && value.length === 43;

/**
 * What waits for the person's press on the approval page, on a copy with the card. In memory alone, so a restart
 * ends all of it, and like the cards it rests on the one-replica cap. Each way out of "waiting" is one synchronous
 * step, so whatever comes second finds it ended.
 */
export class Requests {
  readonly #sent: SentBefore;
  /** By the link of its page. */
  readonly #all = new Map<string, Kept>();

  constructor(sent: SentBefore) {
    this.#sent = sent;
  }

  /** When its time is up and nobody has answered, it is let go, and nothing is done anywhere. */
  ask(question: Question, contentAt: (link: string) => PageRequest['content']): PageRequest {
    this.#tidy();
    const askedAt = Date.now();
    const link = randomValue(32);
    const request: PageRequest = {
      ...question,
      link,
      id: randomValue(18),
      askedAt,
      until: askedAt + LASTS,
      earlier: this.#sent.of(question.personId, question.call),
      state: 'waiting',
      content: contentAt(link),
    };
    const kept: Kept = { request, timer: setTimeout(() => this.#timeIsUp(kept), LASTS) };
    // It must not keep the app from stopping.
    kept.timer.unref();
    this.#all.set(request.link, kept);
    // So that it is gone after that, also when nobody calls. A second more, so that its time is surely over.
    setTimeout(() => this.#tidy(), REMEMBERED + 1000).unref();
    return request;
  }

  /** This person's request with that page, or undefined. */
  byLink(personId: string, link: string): PageRequest | undefined {
    this.#tidy();
    const request = this.#all.get(link)?.request;
    return request?.personId === personId ? request : undefined;
  }

  /** This person's request with that ID on this very account, or undefined. */
  byId(personId: string, { alias, identity }: { alias: string; identity: string }, id: unknown): PageRequest | undefined {
    return this.#find((each) => each.id === id && each.personId === personId && each.alias === alias && each.identity === identity);
  }

  /** The request that stands for this call already, so that there is never a second one. */
  byCall(personId: string, call: string): PageRequest | undefined {
    return this.#find((each) => each.personId === personId && each.call === call && (each.state === 'waiting' || each.state === 'sending'));
  }

  /** The account a sign-in from this page is for, while the request waits. Whose it is shows only after the sign-in. */
  aliasOfWaiting(link: string): string | undefined {
    this.#tidy();
    const request = this.#all.get(link)?.request;
    return request?.state === 'waiting' ? request.alias : undefined;
  }

  /** The one way out of "waiting" before its time. False where it does not wait any more: then nothing may follow. */
  leave(request: PageRequest, state: 'sending' | 'not-sent' | 'withdrawn', result?: RequestResult): boolean {
    this.#tidy();
    if (request.state !== 'waiting') return false;
    request.state = state;
    clearTimeout(this.#all.get(request.link)?.timer);
    if (result) this.end(request, { state, result });
    return true;
  }

  end(request: PageRequest, { state, result }: RequestEnd): void {
    request.state = state;
    request.result = result;
    // What it showed and what it was to do are not needed any more.
    request.content = undefined;
    request.args = {};
  }

  #find(isIt: (request: PageRequest) => boolean): PageRequest | undefined {
    this.#tidy();
    for (const { request } of this.#all.values()) if (isIt(request)) return request;
    return undefined;
  }

  #timeIsUp({ request, timer }: Kept): void {
    if (request.state !== 'waiting') return;
    clearTimeout(timer);
    this.end(request, { state: 'expired', result: { text: request.change ? LEFT_ALONE_CHANGE : LEFT_ALONE } });
  }

  /** Ends whatever is over by the clock, also where its timer has not come yet, and forgets what is old. */
  #tidy(): void {
    const now = Date.now();
    for (const [link, kept] of this.#all) {
      const { request } = kept;
      if (request.until <= now) this.#timeIsUp(kept);
      // One that is being sent must be heard of, whatever the time.
      if (request.askedAt + REMEMBERED <= now && request.state !== 'sending') this.#all.delete(link);
    }
  }
}

/** A time on this day, or with its day, in a time zone that is named after it. */
export const timeIn = (at: number, zone: string, withDay = false) =>
  `${new Date(at).toLocaleString('en-US', { timeZone: zone, hour: 'numeric', minute: '2-digit', ...(withDay ? { month: 'short', day: 'numeric' } : {}) })}, ${zone}`;

/** That the same message was sent before, or the same change made, with the time, or undefined. */
export const warningOf = ({ earlier, zone, change }: PageRequest) =>
  earlier && `${(change ? saysMadeBefore : saysSentBefore)(earlier)} ${timeIn(earlier.at, zone, true)}.`;

/** What happens when nobody answers. */
export const unanswered = ({ change }: PageRequest) => `If nobody answers in that time, ${change ? 'nothing is done' : 'nothing is sent and nothing is saved'}.`;
/** The button that does it. */
export const doingButton = ({ change }: PageRequest) => (change ? fileButtons(change.fileChange).send : 'Send');
const nothingYet = ({ change }: PageRequest) => (change ? 'Nothing was done yet.' : 'Nothing was sent.');

/** Never more than there is, and all of it for one that was just made. */
function timeLeft({ until }: PageRequest): string {
  // A second more, so that the answer to the first call says what the page says.
  const minutes = Math.floor((until - Date.now() + 1000) / MINUTE);
  return minutes < 1 ? 'less than 1 minute' : `${minutes} ${minutes === 1 ? 'minute' : 'minutes'}`;
}

/** What Claude is told of one that waits. `origin` is the address of this copy. */
export const saysAsked = (request: PageRequest, origin: string) =>
  [
    `Waiting for the person's approval on the connector's page. ${nothingYet(request)} Give the person this link as it is: ${origin}/approvals/${request.link}. It is good for ${timeLeft(request)}. Only the person may press ${request.change ? 'a button' : 'Send'} there: never open the page or press for them, and do not ${request.change ? 'do' : 'send'} this another way. Request: ${request.id}.`,
    warningOf(request),
    unanswered(request),
  ]
    .filter(Boolean)
    .join(' ');

const LEFT_ALONE =
  'The time was up, and the person did not press Send. Nothing was sent and nothing was saved. Do not ask again unless the person says so.';
// The words of the page for a change are our own.
const LEFT_ALONE_CHANGE = 'The time was up, and the person did not press the button. Nothing was done. Do not ask again unless the person says so.';
export const saysWithdrawn = ({ change }: PageRequest) => `This request was withdrawn. ${change ? 'Nothing was done.' : 'Nothing was sent and nothing was saved.'}`;

/** What Claude is told of its state. It never holds the link. */
export function saysState(request: PageRequest): string {
  switch (request.state) {
    case 'waiting':
      return `Still waiting for the person's approval on the connector's page. ${nothingYet(request)} It is good for ${timeLeft(request)}. ${unanswered(request)}`;
    case 'sending':
      return 'The person has answered on the page, and it is being done now. Ask again in a moment to hear the result.';
    default:
      return request.result?.text ?? '';
  }
}
