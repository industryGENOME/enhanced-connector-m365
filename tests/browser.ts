import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import {
  authorizePath,
  get,
  locationOf,
  mcp,
  ORIGIN,
  pkce,
  postForm,
  redeem,
  registeredClientId,
  type Harness,
  type TokenBody,
} from './helpers.js';

/** One person's browser: it keeps the cookies it is given. */
export function openBrowser(h: Harness) {
  const jar = new Map<string, string>();
  const keep = (response: Response) => {
    for (const line of response.headers.getSetCookie()) {
      const [, name, value] = /^([^=]+)=([^;]*)/.exec(line) ?? [];
      if (name) jar.set(name, value ?? '');
    }
    return response;
  };
  const cookie = () => ({ cookie: [...jar].map(([name, value]) => `${name}=${value}`).join('; ') });
  return {
    jar,
    get: async (path: string) => keep(await get(h, path, cookie())),
    post: async (path: string, form: Record<string, string>, headers: Record<string, string> = {}) =>
      keep(await postForm(h, path, form, { ...cookie(), ...headers })),
    /** A form with a file in it, as a browser sends it from our own page. */
    submit: async (path: string, form: FormData, headers: Record<string, string> = {}) =>
      keep(
        await h.app.request(`${ORIGIN}${path}`, {
          method: 'POST',
          headers: { 'sec-fetch-site': 'same-origin', ...cookie(), ...headers },
          body: form,
        }),
      ),
  };
}
export type Browser = ReturnType<typeof openBrowser>;

/** Picks an account on the page that is open and signs in at Microsoft; gives the answer to the callback. */
export async function chooseAccount(h: Harness, browser: Browser, alias: string) {
  const microsoftUrl = locationOf(await browser.post('/connect/sign-in', { alias }));
  h.idToken.nonce = microsoftUrl.searchParams.get('nonce');
  const state = microsoftUrl.searchParams.get('state') ?? '';
  return browser.get(`/microsoft/callback?${new URLSearchParams({ code: 'sample-code', state })}`);
}

/** Links an account from the Linked accounts page. */
export async function linkAccount(h: Harness, browser: Browser, alias: string) {
  await browser.get('/accounts/link');
  return chooseAccount(h, browser, alias);
}

/** Connects Claude from this browser and gives Claude's access token. */
export async function connectClaude(h: Harness, browser: Browser, alias: string): Promise<string> {
  const clientId = await registeredClientId(h);
  const { verifier, challenge } = pkce();
  await browser.get(authorizePath({ client_id: clientId, code_challenge: challenge }));
  const code = locationOf(await chooseAccount(h, browser, alias)).searchParams.get('code') ?? '';
  const tokens = (await (await redeem(h, clientId, code, verifier)).json()) as TokenBody;
  return tokens.access_token;
}

/** The text cec_list_accounts gives Claude, or '' when the call fails. */
export async function listAccounts(h: Harness, token: string, args: Record<string, unknown> = {}): Promise<string> {
  const response = await mcp(h, 'tools/call', { name: 'cec_list_accounts', arguments: args }, token);
  const body = (await response.json()) as { result?: { content?: { text: string }[] } };
  return body.result?.content?.map((part) => part.text).join('\n') ?? '';
}

/** Everything the app has written to its state folder. */
export const writtenState = (h: Harness) =>
  readdirSync(h.stateDir, { recursive: true, withFileTypes: true })
    .filter((entry) => entry.isFile())
    .map((entry) => readFileSync(join(entry.parentPath, entry.name), 'utf8'))
    .join('\n');
