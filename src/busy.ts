import { AsyncLocalStorage } from 'node:async_hooks';

/** What Claude is told where a tool ended because Microsoft was busy, and it is certain that nothing was done. */
export const BUSY = 'Microsoft was busy and did not answer in time. Nothing was done. Try again in a minute.';
/** The reason of just that, in the app's log. */
export const BUSY_REASON = 'Microsoft Graph answered 429';

/** All the waiting of one tool call together. */
const MOST_MS = 20_000;

/** How long a call has waited in all, and until when. Requests that wait at the same time count once. */
interface Waited {
  ms: number;
  until: number;
}
const calls = new AsyncLocalStorage<Waited>();

/** Does the work of one tool call, whose waiting is counted together. */
export const inOneCall = <T>(work: () => Promise<T>): Promise<T> => calls.run({ ms: 0, until: 0 }, work);

/** Waits this long, or gives false at once where the call has not that much left. Outside a call a request has all of it. */
export async function waitInCall(ms: number): Promise<boolean> {
  const waited = calls.getStore() ?? { ms: 0, until: 0 };
  const now = Date.now();
  const until = Math.max(waited.until, now + ms);
  const more = until - Math.max(waited.until, now);
  if (waited.ms + more > MOST_MS) return false;
  waited.ms += more;
  waited.until = until;
  await new Promise<void>((resolve) => setTimeout(() => resolve(), ms));
  return true;
}
