import type { Context } from 'hono';
import { deleteCookie, getCookie, setCookie } from 'hono/cookie';
import type { Signer } from '../oauth/signer.js';

const COOKIE = '__Host-cec-accounts';
/** Short, because this opens the page that holds the read-only switches. */
const SESSION_SECONDS = 3600;

/**
 * Who this browser belongs to, known only after a Microsoft sign-in in it. It is signed for this one
 * purpose, so nothing Claude holds can stand in for it.
 */
export interface BrowserSession {
  open(c: Context, personId: string): Promise<void>;
  personOf(c: Context): Promise<string | undefined>;
  /** This browser forgets who it belongs to. Nothing else changes: no account, no stored sign-in. */
  close(c: Context): void;
}

export const browserSession = (signer: Signer): BrowserSession => ({
  async open(c, personId) {
    setCookie(c, COOKIE, await signer.sign('accounts', { sub: personId }, SESSION_SECONDS), {
      path: '/',
      httpOnly: true,
      secure: true,
      // Lax, not Strict: the person arrives from Claude's link and from Microsoft's sign-in page.
      sameSite: 'Lax',
      maxAge: SESSION_SECONDS,
    });
  },
  async personOf(c) {
    return (await signer.verify('accounts', getCookie(c, COOKIE) ?? ''))?.sub;
  },
  close(c) {
    // With the same path and mark as it was set, or the browser would keep it.
    deleteCookie(c, COOKIE, { path: '/', secure: true });
  },
});
