/** How long a new card or page for the same message says that it was sent before. */
const SAME_WITHIN = 60 * 60_000;

/** An earlier send of the same message, and whether it is certain that it went. */
export interface EarlierSend {
  at: number;
  isCertain: boolean;
}

/** What is said of it, with the time after it. */
export const saysSentBefore = ({ isCertain }: EarlierSend) =>
  isCertain
    ? 'This same message was already sent,'
    : 'A send of this same message had started, and it is not certain that it finished. Check first whether it went. It was started';

/** The same of a change, which is no message. */
export const saysMadeBefore = ({ isCertain }: EarlierSend) =>
  isCertain
    ? 'This same change was already made,'
    : 'This same change had started, and it is not certain that it finished. Look first whether it was made. It was started';

/**
 * What a person sent in the last hour, by card or by page, so that each tells of the other's. By the hash
 * of the call and in memory alone: no record on disk may say what was sent.
 */
export class SentBefore {
  readonly #sent = new Map<string, EarlierSend>();

  of(personId: string, call: string): EarlierSend | undefined {
    const now = Date.now();
    for (const [message, { at }] of this.#sent) if (at + SAME_WITHIN <= now) this.#sent.delete(message);
    return this.#sent.get(`${personId} ${call}`);
  }

  /** A send begins. The function it gives takes whether it went, or undefined where nobody knows. */
  begin(personId: string, call: string): (went: boolean | undefined) => void {
    const message = `${personId} ${call}`;
    const before = this.of(personId, call);
    this.#sent.set(message, { at: Date.now(), isCertain: false });
    return (went) => {
      if (went === undefined) return;
      if (went) this.#sent.set(message, { at: Date.now(), isCertain: true });
      else if (before) this.#sent.set(message, before);
      else this.#sent.delete(message);
    };
  }
}
