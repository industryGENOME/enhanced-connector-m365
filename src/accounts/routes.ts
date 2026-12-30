import { Hono, type Context } from 'hono';
import { savesFiles, type Config } from '../config.js';
import { linkedAccountsPage, signedOutPage, stillLinkedPage, unlinkPage } from '../pages.js';
import type { BrowserSession } from './session.js';
import { SignInKeptError, type AccountStore } from './store.js';

/**
 * The Linked accounts page: the only place a read-only switch changes or an account is unlinked.
 * `/accounts/link`, which starts a sign-in, is with the other sign-in routes.
 */
export function accountRoutes(config: Config, accounts: AccountStore, session: BrowserSession): Hono {
  const app = new Hono();
  const signInFirst = (c: Context) => c.redirect('/accounts/link', 303);

  app.get('/accounts', async (c) => {
    const person = await session.personOf(c);
    return person ? c.html(linkedAccountsPage(config, accounts.list(person))) : signInFirst(c);
  });

  app.post('/accounts/read-only', async (c) => {
    const person = await session.personOf(c);
    if (!person) return signInFirst(c);
    const { alias, readOnly } = await c.req.parseBody();
    // Anything but a clear "off" leaves the account protected.
    if (typeof alias === 'string') await accounts.setReadOnly(person, alias, readOnly !== 'off');
    return c.redirect('/accounts', 303);
  });

  app.get('/accounts/unlink', async (c) => {
    const person = await session.personOf(c);
    if (!person) return signInFirst(c);
    const linked = accounts.list(person);
    const account = linked.find((candidate) => candidate.alias === c.req.query('alias'));
    return account ? c.html(unlinkPage(config, linked, account)) : c.redirect('/accounts', 303);
  });

  app.post('/accounts/unlink', async (c) => {
    const person = await session.personOf(c);
    if (!person) return signInFirst(c);
    const { alias } = await c.req.parseBody();
    if (typeof alias === 'string') {
      try {
        await accounts.unlink(person, alias);
      } catch (error) {
        // Only here is it certain that the account is still linked. Anything else is the general error.
        if (!(error instanceof SignInKeptError)) throw error;
        // The name only: a message could carry part of a request.
        console.error(`An account was not unlinked: its sign-in was not deleted (${error.cause instanceof Error ? error.cause.name : 'unknown'})`);
        return c.html(stillLinkedPage(config.copyLabel, alias), 500);
      }
    }
    return c.redirect('/accounts', 303);
  });

  // With the tools for saving files alone, so that without them a copy is as it was.
  if (savesFiles(config)) {
    app.post('/accounts/sign-out', (c) => {
      session.close(c);
      return c.redirect('/accounts/signed-out', 303);
    });

    app.get('/accounts/signed-out', async (c) =>
      (await session.personOf(c)) ? c.redirect('/accounts', 303) : c.html(signedOutPage(config.copyLabel)),
    );
  }

  return app;
}
