import { randomBytes } from 'node:crypto';
import { mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { WHERE_TO_LOOK } from '../card-view.js';
import { fileFor, read, removeExpired, write } from '../files.js';
import { fileButtons, fileCardEnd, isMessage, OUTDATED, OUTDATED_TITLE, runningTitle, type FileChange } from './file-card.js';
import { saysMadeBefore, saysSentBefore, SentBefore, type EarlierSend } from './sent-before.js';
import type { CardContent, ShownPicture } from './shown.js';

const MINUTE = 60_000;
const DAY = 24 * 60 * MINUTE;
/** How long a card can be used. */
const CARD_LASTS = 30 * MINUTE;
/** How long it is known what became of a card. */
const RECORD_LASTS = 30 * DAY;
/** How long a person approves on the page after their app drew an earlier version of the card. */
const PAGE_LASTS = 60 * MINUTE;

export const BUTTONS = ['send', 'draft', 'discard'] as const;
export type Button = (typeof BUTTONS)[number];
export const isButton = (value: unknown): value is Button => BUTTONS.some((button) => button === value);

/** One exact action that waits for the person's press. All of it is in memory only. */
export interface Card {
  readonly personId: string;
  /** Hash of the tool, account and arguments: how the same call is known when Claude makes it again. */
  readonly call: string;
  /** Hash of the exact action the card shows. */
  readonly action: string;
  readonly tool: string;
  readonly alias: string;
  readonly args: Record<string, unknown>;
  readonly title: string;
  readonly content: CardContent;
  /** The pictures between the lines. Whoever draws the card puts them in. */
  readonly pictures?: readonly ShownPicture[];
  readonly buttons: readonly Button[];
  /** Set for a change to files or in the calendar, which has no draft and words of its own. */
  readonly fileChange?: FileChange;
  /** How many items it is about, where its end says so. */
  readonly count?: number;
  /** Why it is there, for a card that takes the place of one whose link was refused. */
  readonly detail?: string;
}

interface Waiting extends Card {
  readonly until: number;
  readonly earlier?: EarlierSend;
  /**
   * The records of the values this card had before it was drawn anew, oldest first. The chat still has the first one, so
   * all of them tell what became of the card.
   */
  readonly before: readonly string[];
}

/**
 * What came of a press. `stopped`: nothing was done. `kept`: not sent, but a draft stays. `refused`: a sharing link
 * stopped it before the email was made. `unknown`: it is not certain.
 */
export type CardEnd = 'sent' | 'saved' | 'stopped' | 'kept' | 'refused' | 'unknown';

/** `sending` and `saving` stay when the outcome was never heard, after a crash included. */
type State = 'waiting' | 'sending' | 'saving' | 'discarded' | 'replaced' | 'outdated' | Exclude<CardEnd, 'unknown'>;

/** A card that was used up by a press. */
interface Taken extends Card {
  settle(end: CardEnd): void;
  /**
   * After `refused`: the one-time value of a new card that can save this as a draft or drop it, and never send it.
   * Undefined when that card cannot be noted on disk.
   */
  offerDraft(detail: string): string | undefined;
}

/** The email as its draft will be: a draft never gets a sharing link. */
const asDraft = ({ draftText, ...content }: CardContent): CardContent => ({
  ...content,
  text: draftText ?? content.text,
  files: content.files?.map((file) =>
    file.asLink === undefined ? file : { ...file, ways: undefined, asLink: 'Not in the draft, because a draft gets no sharing link. Add it another way.' },
  ),
});

/** All that is on disk of a card, in a file named by a hash of its one-time value. */
interface CardRecord {
  personId: string;
  /** Only for a card for files, so that what became of it is told in the right words. */
  fileChange?: FileChange;
  count?: number;
  state: State;
  at: number;
  expiresAt: number;
}

/** What the card's page draws. Times are given as numbers, because only the page knows the viewer's own time. */
export interface CardView {
  title: string;
  at?: number;
  detail?: string;
  notice?: { text: string; at: number };
  buttons: readonly Button[];
  /** What the buttons say, where that is not what they say for an email. */
  labels?: Partial<Record<Button, string>>;
  content?: CardContent;
}

const NEW_CARD = 'Ask Claude for a new card if you still want it.';
const ENDED: Record<Exclude<State, 'waiting'> | 'expired', { title: string; detail?: string }> = {
  sending: {
    title: 'Not finished',
    detail: `Send had started, and it is not certain that it finished. ${WHERE_TO_LOOK}`,
  },
  saving: { title: 'Not finished', detail: 'Saving the draft had started. Nothing was sent. Look in Drafts before you try again.' },
  sent: { title: 'Sent', detail: 'Microsoft accepted it. That does not mean it was delivered.' },
  saved: { title: 'Saved as draft', detail: 'Nothing was sent. The draft is in Drafts of the account it is from.' },
  discarded: { title: 'Discarded', detail: 'Nothing was sent and nothing was saved.' },
  replaced: { title: 'Replaced', detail: 'Claude made a newer card for this. Nothing was sent from this one.' },
  stopped: { title: 'Not sent', detail: `Nothing was sent and nothing was saved. ${NEW_CARD}` },
  kept: { title: 'Not sent', detail: 'Nothing was sent. A draft stays in Drafts of the account it is from. Check it there before you send it.' },
  refused: { title: 'Not sent', detail: `Nothing was sent, because the sharing link of a file could not be made or given. ${NEW_CARD}` },
  expired: { title: 'Expired', detail: `Nothing was sent and nothing was saved. ${NEW_CARD}` },
  outdated: { title: OUTDATED_TITLE, detail: `Nothing was sent and nothing was saved. ${OUTDATED}` },
};
/** All that an earlier version of the card gets: no content, no time and no button. */
const outdatedView = (change: FileChange | undefined): CardView => ({ ...(change ? fileCardEnd(change, 'outdated') : ENDED.outdated), buttons: [] });
/** For a value that ended because the card has a newer one, which still waits. */
const DRAWN_ANEW = { title: 'Drawn anew', detail: 'This card was drawn anew since. Nothing was sent from here. Open this chat again for the card as it is now.', buttons: [] };

/**
 * The cards that wait for the person's press. What a card shows is in memory only, so a restart ends all of
 * them. Like the approval box this rests on the one-replica cap. Everything here is synchronous, so no card can
 * be used twice at once.
 */
export class Cards {
  readonly #folder: string;
  readonly #startedAt = Date.now();
  /** By the name of the card's record. The one-time value itself is kept nowhere. */
  readonly #waiting = new Map<string, Waiting>();
  /** Those made since the start. Not known by their time alone, because a computer's clock can be set back. */
  readonly #own = new Set<string>();
  readonly #running = new Set<string>();
  readonly #sent: SentBefore;
  /** By person: until when they approve on the page, because their app drew an earlier version of the card. */
  readonly #onPageUntil = new Map<string, number>();
  #cleanedOn: number | undefined;

  constructor(stateDir: string, sent = new SentBefore()) {
    this.#sent = sent;
    this.#folder = join(stateDir, 'cards');
    mkdirSync(this.#folder, { recursive: true, mode: 0o700 });
  }

  /** Gives the one-time value of a new card, at least 256 random bits. An older card for the same call ends. */
  ask(card: Card, before: readonly string[] = []): string {
    this.#forgetOld();
    this.replace(card.personId, card.call);
    return this.#add(card, before, Date.now() + CARD_LASTS);
  }

  /** Ends the card that waits for this call, because the person is asked anew: on another card, or on the page. */
  replace(personId: string, call: string): void {
    for (const [file, other] of this.#waiting) {
      if (other.personId !== personId || other.call !== call) continue;
      this.#note(file, other, 'replaced');
      this.#noteAll(other.before, other, 'replaced');
      this.#waiting.delete(file);
    }
  }

  #add(card: Card, before: readonly string[], until: number): string {
    const key = randomBytes(32).toString('base64url');
    const file = fileFor(this.#folder, key);
    this.#note(file, card, 'waiting', until - CARD_LASTS);
    this.#own.add(file);
    this.#waiting.set(file, { ...card, before, until, earlier: this.#sent.of(card.personId, card.call) });
    // So that what it shows is gone after 30 minutes, also when nobody calls.
    setTimeout(() => this.#waiting.delete(file), until - Date.now()).unref();
    return key;
  }

  /** The same card with a new one-time value and no more time than it had. The old value ends. */
  #drawAnew(file: string, old: Waiting, card: Card): string {
    const key = this.#add(card, [...old.before, file], old.until);
    this.#waiting.delete(file);
    return key;
  }

  /**
   * For another choice on a card that can still send. `redraw` puts the email as it is with that choice in place of the
   * old one and gives the new value, or undefined when the card was used or ended meanwhile.
   */
  change(personId: string, key: unknown): { card: Card; redraw(card: Card): string | undefined } | undefined {
    this.#forgetOld();
    if (typeof key !== 'string') return undefined;
    const file = fileFor(this.#folder, key);
    const old = this.#waiting.get(file);
    if (old?.personId !== personId || !old.buttons.includes('send')) return undefined;
    return {
      card: old,
      redraw: (card) => {
        this.#forgetOld();
        // It stays the card of the call Claude made, so that the same call ends it.
        return this.#waiting.get(file) === old ? this.#drawAnew(file, old, { ...card, call: old.call }) : undefined;
      },
    };
  }

  /**
   * For a card that is opened again from the chat with a value it no longer has: the new value of the card as it is now.
   * Undefined when it does not wait any more, or this is the value it has.
   */
  reopen(personId: string, key: unknown): string | undefined {
    this.#forgetOld();
    const found = typeof key === 'string' && this.#after(personId, fileFor(this.#folder, key));
    return found ? this.#drawAnew(...found, found[1]) : undefined;
  }

  /** The card of this person that waits with this value, or had it before it was drawn anew. */
  #waitingWith(personId: string, key: unknown): [file: string, card: Waiting] | undefined {
    this.#forgetOld();
    if (typeof key !== 'string') return undefined;
    const file = fileFor(this.#folder, key);
    const card = this.#waiting.get(file);
    return card?.personId === personId ? [file, card] : this.#after(personId, file);
  }

  isWaiting(personId: string, key: unknown): boolean {
    return this.#waitingWith(personId, key) !== undefined;
  }

  /**
   * Ends the card that an earlier version of its page asks for, with every value it had: that page may not show all of it,
   * so nobody may approve there. From then on this person approves on the approval page. Undefined when none of theirs
   * waits.
   */
  endOutdated(personId: string, key: unknown): { alias: string; view: CardView } | undefined {
    const found = this.#waitingWith(personId, key);
    if (!found) return undefined;
    const [file, card] = found;
    // It ends whatever comes of the note: a record that still says "waiting" is told of as one that expired.
    this.#waiting.delete(file);
    this.#noteAll([...card.before, file], card, 'outdated');
    this.#onPageUntil.set(personId, Date.now() + PAGE_LASTS);
    return { alias: card.alias, view: outdatedView(card.fileChange) };
  }

  /** Whether an app of this person drew an earlier version of the card in the last 60 minutes, and none the current one since. */
  isOnPage(personId: string): boolean {
    const until = this.#onPageUntil.get(personId);
    if (until === undefined) return false;
    if (Date.now() < until) return true;
    this.#onPageUntil.delete(personId);
    return false;
  }

  /** An app of this person has the current page of the card. */
  hasCurrent(personId: string): void {
    this.#onPageUntil.delete(personId);
  }

  /** The waiting card that had the value of this record before. */
  #after(personId: string, file: string): [file: string, card: Waiting] | undefined {
    return [...this.#waiting].find(([, { personId: owner, before }]) => owner === personId && before.includes(file));
  }

  /** What this person's card shows now, or undefined where the value is not one of theirs. */
  look(personId: string, key: unknown): { alias?: string; view: CardView; pictures?: readonly ShownPicture[] } | undefined {
    this.#forgetOld();
    if (typeof key !== 'string') return undefined;
    const file = fileFor(this.#folder, key);
    const record = read<CardRecord>(file);
    if (record?.personId !== personId || record.expiresAt <= Date.now()) return undefined;
    const { state, at, fileChange, count } = record;
    const ended = (how: Exclude<State, 'waiting'> | 'expired') => (fileChange ? fileCardEnd(fileChange, how, count) : ENDED[how]);
    if (this.#running.has(file)) {
      const title = fileChange ? runningTitle(fileChange) : state === 'saving' ? 'Being saved now' : 'Being sent now';
      return { view: { title, at, detail: 'Open this chat again in a moment to see how it went.', buttons: [] } };
    }
    if (state === 'outdated') return { view: outdatedView(fileChange) };
    if (state !== 'waiting') return { view: { ...ended(state), at, buttons: [] } };
    const card = this.#waiting.get(file);
    if (!card) {
      if (this.#after(personId, file)) return { view: DRAWN_ANEW };
      const until = at + CARD_LASTS;
      // A restart since then ended it earlier.
      const isFromBefore = !this.#own.has(file) && this.#startedAt > at;
      return { view: { ...ended('expired'), at: isFromBefore ? Math.min(until, this.#startedAt) : until, buttons: [] } };
    }
    const { alias, title, content, pictures, buttons, earlier, detail } = card;
    const notice = earlier && {
      text: fileChange && !isMessage(fileChange) ? saysMadeBefore(earlier) : saysSentBefore(earlier),
      at: earlier.at,
    };
    // One with a detail says what has happened already, so it says when too.
    return { alias, pictures, view: { title, content, buttons, labels: fileChange && fileButtons(fileChange), notice, ...(detail === undefined ? {} : { detail, at }) } };
  }

  /**
   * Uses the card up for this button and notes that on disk, before anything is done. Undefined when it does not wait
   * for this person or has no such button. After `send` and `draft` the caller must `settle` it.
   */
  take(personId: string, key: unknown, button: Button): Taken | undefined {
    this.#forgetOld();
    if (typeof key !== 'string') return undefined;
    const file = fileFor(this.#folder, key);
    const card = this.#waiting.get(file);
    if (card?.personId !== personId || !card.buttons.includes(button)) return undefined;
    const state = button === 'send' ? 'sending' : button === 'draft' ? 'saving' : 'discarded';
    this.#note(file, card, state);
    this.#waiting.delete(file);
    this.#noteAll(card.before, card, state);
    const offerDraft = (detail: string) => {
      try {
        return this.ask({ ...card, content: asDraft(card.content), title: 'Not sent', detail, buttons: ['draft', 'discard'] }, [...card.before, file]);
      } catch (error) {
        console.error(`Card record failed: ${error instanceof Error ? error.name : 'unknown'}`);
        return undefined;
      }
    };
    if (button === 'discard') return { ...card, offerDraft, settle: () => undefined };

    const all = [...card.before, file];
    for (const each of all) this.#running.add(each);
    const sendEnds = button === 'send' ? this.#sent.begin(personId, card.call) : undefined;
    return {
      ...card,
      offerDraft,
      settle: (end) => {
        for (const each of all) this.#running.delete(each);
        if (end === 'unknown') return;
        sendEnds?.(end === 'sent');
        this.#noteAll(all, card, end);
      },
    };
  }

  /** What was done stays done. A record that cannot be written still says that it had started: the careful answer. */
  #noteAll(files: readonly string[], card: Pick<Card, 'personId' | 'fileChange' | 'count'>, state: State): void {
    for (const file of files) {
      try {
        this.#note(file, card, state);
      } catch (error) {
        console.error(`Card record failed: ${error instanceof Error ? error.name : 'unknown'}`);
      }
    }
  }

  #note(file: string, { personId, fileChange, count }: Pick<Card, 'personId' | 'fileChange' | 'count'>, state: State, at = Date.now()): void {
    write(file, { personId, fileChange, count, state, at, expiresAt: at + RECORD_LASTS } satisfies CardRecord);
  }

  #forgetOld(): void {
    const now = Date.now();
    for (const [file, { until }] of this.#waiting) if (until <= now) this.#waiting.delete(file);
    // Once a day, because each record is a file of its own on a network share.
    const today = Math.floor(now / DAY);
    if (this.#cleanedOn === today) return;
    removeExpired(this.#folder);
    this.#own.clear();
    this.#cleanedOn = today;
  }
}
