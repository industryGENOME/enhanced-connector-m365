import type { HarnessOptions } from './helpers.js';
import { BODY, connectedMail, SUBJECT, TO } from './sample-mail.js';
import { callTool, codeIn } from './sample-tools.js';

/** Far enough ahead that it is never in the past. */
export const EVENT = {
  alias: 'work',
  subject: SUBJECT,
  start: '2037-03-11T15:00',
  end: '2037-03-11T15:45',
  time_zone: 'America/New_York',
  attendees: TO,
  body: BODY,
};

/** As `connectedMail`, but with invites switched on for the copy in place of sending. */
export async function connectedCalendar(options: HarnessOptions = {}) {
  const { h, browser, token, setReadOnly, graphCalls } = await connectedMail({
    sendEnabled: false,
    invitesEnabled: true,
    ...options,
  });
  const create = (args: Record<string, unknown> = {}) => callTool(h, token, 'cec_create_event', { ...EVENT, ...args });
  /** The preview, then the same call again with its code. */
  const confirm = async (args: Record<string, unknown> = {}) =>
    create({ ...args, confirm_code: codeIn((await create(args)).text) });
  return { h, browser, token, setReadOnly, graphCalls, create, confirm };
}
