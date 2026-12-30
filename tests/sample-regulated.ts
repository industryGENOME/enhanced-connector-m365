import type { Config } from '../src/config.js';
import { readConfig } from '../src/settings.js';
import { connectClaude, openBrowser } from './browser.js';
import { config, harness, mcp, TENANT, WORK_CLIENT, type Harness, type HarnessOptions } from './helpers.js';
import { newer } from './sample-box.js';
import { COPY } from './sample-store.js';

/** What the regulated copy cannot start without. */
export const REGULATED = {
  CEC_ORIGIN: 'https://cec.sample.test/',
  CEC_COPY: 'regulated',
  CEC_REGULATED_TENANT_ID: TENANT,
  CEC_REGULATED_CLIENT_ID: WORK_CLIENT,
};

/** Settings with each of these switched on. */
export const on = (...names: readonly string[]): Record<string, string> => Object.fromEntries(names.map((name) => [name, 'true']));

/** The switches this copy could turn on from the start. */
export const OLD_SWITCHES = ['CEC_SEND_ENABLED', 'CEC_INVITES_ENABLED', 'CEC_TEAMS_ENABLED', 'CEC_MAIL_READ_ENABLED'];

/** With the card on it cannot start without the locked copy of the audit log. */
export const regulatedConfig = (...switches: readonly string[]): Config =>
  readConfig({ ...REGULATED, ...on(...switches), ...(switches.includes('CEC_APPROVAL_CARD_ENABLED') ? COPY : {}) });

/** What the regulated copy is with these switches, on the sample accounts, which the other samples link. */
export function onSampleAccounts(...switches: readonly string[]): HarnessOptions {
  const own = { ...regulatedConfig(...switches), accounts: config.accounts };
  return { ...own, config: own };
}

/** Claude connected with `regulated` linked, the one account of this copy. Changes are allowed. */
export async function connectedRegulated(switches: readonly string[], options: HarnessOptions = {}) {
  const own = regulatedConfig(...switches);
  const h = await harness({ ...own, config: own, ...options });
  const browser = openBrowser(h);
  const token = await connectClaude(h, browser, 'regulated');
  await browser.post('/accounts/read-only', { alias: 'regulated', readOnly: 'off' });
  h.calls.length = 0;
  h.vaultCalls.length = 0;
  return { h, browser, token };
}

export interface ListedTool {
  name: string;
  description: string;
  inputSchema: { properties: Record<string, unknown> };
}

/** The whole list, as an older client is told of it, or one of the newer version that can show this. */
export async function toolsFor(h: Harness, token: string, capabilities?: object): Promise<ListedTool[]> {
  const answer = capabilities ? await newer(h, 'tools/list', {}, token, capabilities) : await mcp(h, 'tools/list', {}, token);
  return ((await answer.json()) as { result: { tools: ListedTool[] } }).result.tools;
}
