import { quoted } from '../guardrails/shown.js';
import { asSignature, type Signature } from './signature.js';
import { isAlike, isOnItsDays, NONE, trimmed, type Days } from './signatures.js';
import type { AccountStore, LinkedAccount } from './store.js';

/** The signature one email gets. */
export interface PickedSignature {
  /** Undefined for an email without one. */
  name?: string;
  signature?: Signature;
  /** Whether Claude or the person named it, "none" included. */
  isNamed: boolean;
  /** Its days, where it was named and today is not one of them. */
  outside?: Days;
  /** All that the account has. */
  names: string[];
}

/** Which signature an email gets. */
export interface SignatureChoice {
  /** JSON Schema of the argument that names one, or empty where none can be named. */
  input: Record<string, object>;
  /** What is wrong with that argument, or undefined. It gives the names there are, and never repeats the one it was given. */
  problemWith(account: LinkedAccount, wanted: unknown): string | undefined;
  /**
   * The one that is named, or else a promotional one on its days, or else the default. With `startsWithout` none but
   * one that is named: so a reply and a forward start where the person or Claude can choose.
   */
  pick(account: LinkedAccount, wanted: unknown, startsWithout?: boolean): PickedSignature;
  /** For the answer about a saved draft: which one it has. Empty where none can be named. */
  says(picked: PickedSignature): string;
}

const outsideDays = ({ name = '', outside }: PickedSignature) =>
  outside && `The signature ${quoted(name)} is outside its days, ${outside.first} to ${outside.last}.`;

/** For the box, the full page and the preview. */
export function signatureFact(picked: PickedSignature): readonly [label: string, value: string] {
  if (!picked.signature) return ['Signature', 'none'];
  const warning = outsideDays(picked);
  return ['Signature', picked.isNamed ? `added, ${quoted(picked.name ?? '')}${warning ? `. ${warning.slice(0, -1)}` : ''}` : 'added'];
}

/** The yes is for this very signature, and for whether the person was warned of it. */
export const exactSignature = ({ signature, outside }: PickedSignature) => JSON.stringify([signature ?? null, ...(outside ? [outside] : [])]);

/** The choices on the approval card. */
export const choicesOnCard = (picked: PickedSignature) => ({ names: picked.names, used: picked.name, warning: outsideDays(picked) });

/** `canBeNamed` says whether Claude may name one and the person may choose on the card: only where the card is switched on. */
export function signatureChoice(accounts: AccountStore, canBeNamed: boolean): SignatureChoice {
  const isNone = (wanted: unknown) => typeof wanted === 'string' && isAlike(trimmed(wanted), NONE);
  const named = (account: LinkedAccount, wanted: string) => accounts.signaturesOf(account).find(({ name }) => isAlike(name, trimmed(wanted)));
  return {
    input: canBeNamed
      ? {
          signature: {
            type: 'string',
            description:
              'The name of one of the account\'s signatures, or "none" for an email without one. Leave it out unless the person says which: a new email then gets the right one by itself, and a reply or a forward none. A name that is not there is refused with the list of names.',
          },
        }
      : {},

    problemWith(account, wanted) {
      if (wanted === undefined || isNone(wanted)) return undefined;
      if (typeof wanted !== 'string' || !wanted.trim()) return '"signature" must be the name of a signature of this account, or "none".';
      if (named(account, wanted)) return undefined;
      const names = accounts.signaturesOf(account).map(({ name }) => quoted(name));
      return names.length > 0
        ? `"${account.alias}" has no signature with this name. It has ${names.join(', ')}. "none" is for an email without one.`
        : `"${account.alias}" has no signatures. Leave "signature" out.`;
    },

    pick(account, wanted, startsWithout = false) {
      const list = accounts.signaturesOf(account);
      const names = list.map(({ name }) => name);
      if (isNone(wanted)) return { isNamed: true, names };
      if (startsWithout && wanted === undefined) return { isNamed: false, names };
      const isNamed = typeof wanted === 'string';
      const found = isNamed ? named(account, wanted) : (list.find(({ days }) => days && isOnItsDays(days)) ?? list.find(({ isDefault }) => isDefault));
      if (!found) {
        // `problemWith` was asked before.
        if (isNamed) throw new Error('there is no such signature');
        return { isNamed, names };
      }
      const { name, days, content } = found;
      return { name, signature: asSignature(content), isNamed, outside: days && !isOnItsDays(days) ? days : undefined, names };
    },

    says(picked) {
      if (!canBeNamed) return '';
      if (picked.name === undefined) return ' It has no signature.';
      const warning = outsideDays(picked);
      return ` It has the signature ${quoted(picked.name)}.${warning ? ` ${warning}` : ''}`;
    },
  };
}
