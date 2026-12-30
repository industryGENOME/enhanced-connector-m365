import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import type { SecretStore } from '../src/accounts/key-vault.js';
import { AccountStore, type LinkedAccount } from '../src/accounts/store.js';
import type { Harness } from './helpers.js';
import { inPage, jpg, png } from './sample-signature.js';

export const LOGO = png(400, 300, 100);
export const BANNER = png(1200, 400, 200);
export const ICON = jpg(24, 24);

/** What a formatted signature can hold: a logo beside a banner, small icons, colors, a table and small print. */
export const FORMATTED = `
<table cellpadding="0" cellspacing="0" border="0" style="font-family: Roboto, Arial, sans-serif; font-size: 14px; color: rgb(31, 41, 55)">
  <tr>
    <td width="200" valign="top" style="padding: 0 16px 0 0"><a href="https://site.sample.test/?a=1&amp;b=2"><img src="${inPage(LOGO)}" width="200" alt="Sample Firm logo"></a></td>
    <td><b>Sample Owner</b><br><i style="color:#0a7d55">Sample role</i><br>
      <a href="mailto:owner@sample.test" style="color:#1d4ed8;text-decoration:none">owner@sample.test</a>
      <a href="tel:+15550100"><img src="${inPage(ICON)}" width="24" height="24" alt="Phone" style="vertical-align:middle"></a></td>
    <td><a href="https://event.sample.test/"><img src="${inPage(BANNER)}" width="1200" height="200" alt="Sample event banner"></a></td>
  </tr>
</table>
<p style="font-size:12px;line-height:16px;color:#6b7280;margin:12px 0 0">Sample small print about confidentiality.</p>`;

/** The store of the app under test, opened a second time. */
export function signaturesOf(h: Harness, alias = 'work') {
  const secrets: SecretStore = { get: async () => '', set: async () => undefined, delete: async () => undefined };
  const store = new AccountStore(h.stateDir, secrets);
  const folder = join(h.stateDir, 'accounts');
  const people = readdirSync(folder).map((name) => JSON.parse(readFileSync(join(folder, name), 'utf8')) as { id: string; accounts: LinkedAccount[] });
  const person = people.find(({ accounts }) => accounts.some((account) => account.alias === alias));
  const account = person?.accounts.find((each) => each.alias === alias);
  if (!person || !account) throw new Error('no such account');
  return {
    store,
    account,
    list: () => store.signaturesOf(account),
    save: (html: string, name = 'Formatted', replaces?: string, days?: { first: string; last: string; zone: string }) =>
      store.saveSignature(person.id, account, { name, replaces, html, days }),
    setDefault: (name: string) => store.setDefaultSignature(person.id, account, name),
    remove: (name: string) => store.removeSignature(person.id, account, name),
  };
}

/** Saves this under the name "Formatted" and makes it the default. */
export async function saveFormatted(h: Harness, html = FORMATTED) {
  const signatures = signaturesOf(h);
  const saved = await signatures.save(html);
  if ('problem' in saved) throw new Error(saved.problem);
  const problem = await signatures.setDefault('Formatted');
  if (problem !== undefined) throw new Error(problem);
  return signatures;
}
