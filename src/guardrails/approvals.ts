import { randomBytes } from 'node:crypto';
import type { Outcome } from './audit.js';
import type { Fact, wholeText } from './shown.js';

const MINUTE = 60_000;
/** How long a yes in the box is good for. */
const BOX_LASTS = 5 * MINUTE;
/** How long the full page can be used. */
const PAGE_LASTS = 10 * MINUTE;
/** How long it is still known what a call that comes back was about. Nothing is approved by it any more. */
const REMEMBERED = 60 * MINUTE;

export type Answer = 'accept' | 'decline' | 'cancel';

/** What a call brings besides its arguments. It comes from the person's client, never from what Claude writes. */
export interface Client {
  canShowForm: boolean;
  canShowLink: boolean;
  /** Whether it can draw the approval card in the chat. */
  canShowCard: boolean;
  /** Whether it says so itself, and the copy does not merely take it for granted. For the app's log alone. */
  declaresCard: boolean;
  /** Set when this is a call made again after the connector asked for something, whether or not it did. */
  again?: { state?: string; answer?: Answer };
}

/** A client that said nothing, as one of an older version. */
export const SHOWS_NOTHING: Client = { canShowForm: false, canShowLink: false, canShowCard: false, declaresCard: false };

interface Box {
  personId: string;
  /** Hash of the exact action the person was shown. */
  action: string;
  askedAt: number;
}

/** A tool call that waits for the person on the full page, or what came of it. */
export interface Page {
  readonly id: string;
  readonly state: string;
  readonly personId: string;
  /** Hash of the tool, account and arguments: how the same call is known when Claude makes it again. */
  readonly call: string;
  /** Hash of the exact action the person is shown. */
  readonly action: string;
  readonly tool: string;
  readonly alias: string;
  /** The address and alias the person is shown. In memory only, as all of this. */
  readonly sender: string;
  readonly askedAt: number;
  /** Gone once the page has been answered. */
  asks?: { args: Record<string, unknown>; facts: readonly Fact[] } & ReturnType<typeof wholeText>;
  opened: boolean;
  status: 'waiting' | 'sending' | 'ended';
  /** `named` is what the text speaks of by number, such as a file. For the person alone: Claude gets it wrapped. */
  result?: { outcome: Outcome; text: string; named?: string };
  /** Whether Claude has been told the result. */
  told: boolean;
}

/** At least 256 bits, so it cannot be guessed. It holds nothing itself. */
const randomValue = () => randomBytes(32).toString('base64url');

/** Whether the page's ten minutes still run. */
export const isRunning = (page: Page) => Date.now() < page.askedAt + PAGE_LASTS;
export const isUsable = (page: Page) => page.status === 'waiting' && isRunning(page);

/**
 * What waits for the person's own yes. In memory only, never on disk or in a log, so a restart cancels
 * all of it. Like the confirm codes this rests on the one-replica cap. Everything here is synchronous, so
 * no approval can be used twice at once.
 */
export class Approvals {
  readonly #boxes = new Map<string, Box>();
  readonly #pages = new Map<string, Page>();

  /** Gives the `requestState` that points to the approval. */
  askInBox(personId: string, action: string): string {
    this.#forgetOld();
    const state = randomValue();
    this.#boxes.set(state, { personId, action, askedAt: Date.now() });
    return state;
  }

  /** The approval this answer is for. It is used up here, whatever the answer is; another person's is left alone. */
  takeBox(personId: string, state: string | undefined): { action: string; inTime: boolean } | undefined {
    this.#forgetOld();
    const box = this.#boxes.get(state ?? '');
    if (state === undefined || box?.personId !== personId) return undefined;
    this.#boxes.delete(state);
    return { action: box.action, inTime: Date.now() < box.askedAt + BOX_LASTS };
  }

  askOnPage(page: Pick<Page, 'personId' | 'call' | 'action' | 'tool' | 'alias' | 'sender' | 'asks'>): Page {
    this.#forgetOld();
    const asked: Page = {
      ...page,
      id: randomValue(),
      state: randomValue(),
      askedAt: Date.now(),
      opened: false,
      status: 'waiting',
      told: false,
    };
    this.#pages.set(asked.id, asked);
    return asked;
  }

  pageById(personId: string, id: string): Page | undefined {
    this.#forgetOld();
    const page = this.#pages.get(id);
    return page?.personId === personId ? page : undefined;
  }

  pageByState(personId: string, state: string | undefined): Page | undefined {
    this.#forgetOld();
    return [...this.#pages.values()].find((page) => page.personId === personId && page.state === state);
  }

  /** The page that already stands for this call, if a new one must not be given. */
  pageByCall(personId: string, call: string): Page | undefined {
    this.#forgetOld();
    return [...this.#pages.values()].find(
      (page) =>
        page.personId === personId &&
        page.call === call &&
        (isRunning(page) || page.status === 'sending' || (page.status === 'ended' && !page.told)),
    );
  }

  remove(page: Page): void {
    this.#pages.delete(page.id);
  }

  #forgetOld(): void {
    const before = Date.now() - REMEMBERED;
    for (const waiting of [this.#boxes, this.#pages]) {
      for (const [key, { askedAt }] of waiting) if (askedAt < before) waiting.delete(key);
    }
  }
}
