import { Hono } from 'hono';
import type { BrowserSession } from '../accounts/session.js';
import type { Config } from '../config.js';
import { approvalPage, approvalSignInPage, noApprovalPage } from '../pages.js';
import type { ToolRunner } from '../tools.js';

/**
 * The full page, for what the box cannot show. It opens only for the person the approval belongs
 * to, signed in as on the Linked accounts page. Anyone else gets the same page whether there is one or not.
 */
export function approvalRoutes({ copyLabel }: Config, tools: ToolRunner, session: BrowserSession): Hono {
  const app = new Hono();

  app.on(['GET', 'POST'], '/approvals/:id', async (c) => {
    const person = await session.personOf(c);
    if (!person) return c.html(approvalSignInPage(copyLabel), 401);
    const id = c.req.param('id');
    const { answer } = c.req.method === 'POST' ? await c.req.parseBody() : {};
    const isAnswer = answer === 'send' || answer === 'dont-send';
    const page = isAnswer ? await tools.answerPage(person, id, answer === 'send') : tools.openPage(person, id);
    return page ? c.html(approvalPage(copyLabel, page)) : c.html(noApprovalPage(copyLabel), 404);
  });

  return app;
}
