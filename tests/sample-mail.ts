import { connectClaude, linkAccount, openBrowser } from './browser.js';
import { harness, type HarnessOptions } from './helpers.js';
import { callTool, codeIn } from './sample-tools.js';

/** Made-up addresses, in the domain reserved for tests. */
export const TO = ['first.person@sample.test', 'second.person@sample.test'];
export const SUBJECT = 'sample subject words';
export const BODY = 'sample body words\nand a second line';
export const EMAIL = { alias: 'work', to: TO, subject: SUBJECT, body: BODY };

export const addresses = (count: number) => Array.from({ length: count }, (_, i) => `person${i + 1}@sample.test`);

/**
 * Claude connected with `work` and `personal` linked and sending switched on for the copy. Changes are allowed
 * on `work`; `personal` stays read-only. The records of calls start empty.
 */
export async function connectedMail(options: HarnessOptions = {}) {
  const h = await harness({ sendEnabled: true, ...options });
  const browser = openBrowser(h);
  const token = await connectClaude(h, browser, 'work');
  await linkAccount(h, browser, 'personal');
  const setReadOnly = (alias: string, readOnly: 'on' | 'off') => browser.post('/accounts/read-only', { alias, readOnly });
  await setReadOnly('work', 'off');
  h.calls.length = 0;
  h.vaultCalls.length = 0;
  const send = (args: Record<string, unknown> = {}) => callTool(h, token, 'cec_send_mail', { ...EMAIL, ...args });
  /** The preview, then the same call again with its code. */
  const confirm = async (args: Record<string, unknown> = {}) =>
    send({ ...args, confirm_code: codeIn((await send(args)).text) });
  /** The addresses of the calls made to Microsoft Graph. */
  const graphCalls = () => h.calls.map(({ url }) => url).filter((url) => url.startsWith('https://graph.microsoft.com/'));
  return { h, browser, token, setReadOnly, send, confirm, graphCalls };
}
