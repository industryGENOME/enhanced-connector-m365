import { Hono } from 'hono';
import type { BrowserSession } from '../accounts/session.js';
import type { Config } from '../config.js';
import { requestGonePage, requestPage, requestSignInPage } from '../request-page.js';
import type { ToolRunner } from '../tools.js';
import { isRequestLink } from './requests.js';

/**
 * The approval page on a copy with the card, for an app that cannot show it. It opens only for the person the
 * request belongs to. Without a sign-in nobody is told whether there is one, and anyone else gets the page of none.
 */
export function requestRoutes({ copyLabel }: Config, tools: ToolRunner, session: BrowserSession): Hono {
  const app = new Hono();

  app.on(['GET', 'POST'], '/approvals/:link', async (c) => {
    const link = c.req.param('link');
    const person = await session.personOf(c);
    if (!person) return c.html(requestSignInPage(copyLabel, isRequestLink(link) ? link : undefined), 401);
    const { answer } = c.req.method === 'POST' ? await c.req.parseBody() : {};
    const isAnswer = answer === 'send' || answer === 'dont-send';
    const request = isAnswer ? await tools.answerRequest(person, link, answer === 'send') : tools.requestAt(person, link);
    return request ? c.html(requestPage(copyLabel, request)) : c.html(requestGonePage(copyLabel), 404);
  });

  // One picture of the email. Whoever may not see it gets the answer of a page that is not there, also without a sign-in.
  app.get('/approvals/:link/pictures/:number', async (c) => {
    const person = await session.personOf(c);
    const picture = person === undefined ? undefined : tools.pictureAt(person, c.req.param('link'), c.req.param('number'));
    const bytes = await picture?.bytes();
    return picture && bytes ? c.body(bytes, 200, { 'Content-Type': picture.type }) : c.html(requestGonePage(copyLabel), 404);
  });

  return app;
}
