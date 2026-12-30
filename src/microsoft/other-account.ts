import type { AccountStore, LinkedAccount } from '../accounts/store.js';
import type { Refusal } from '../tools.js';

/** What `from_alias` is, for the description of a tool. */
export const FROM_ALIAS = 'The personal account that the file comes from, as named by cec_list_accounts. It is only read.';

/**
 * The account that files come from, for a change to `into`. Files go from a personal account to a work account and never
 * the other way, or between two others. Asked before anything is read.
 */
export function sourceAccount(accounts: AccountStore, personId: string, into: LinkedAccount, alias: unknown): LinkedAccount | Refusal {
  if (into.type !== 'work') return { refused: `No file goes from another account to "${into.alias}": only from a personal account to a work account.` };
  const from = accounts.list(personId).find((each) => each.alias === alias && each.type === 'personal');
  return from ?? { refused: '"from_alias" must be the alias of a linked personal account. Leave it out for a file of the account itself.' };
}
