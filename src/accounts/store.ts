import { randomUUID } from 'node:crypto';
import { mkdirSync, readdirSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import type { AccountType } from '../config.js';
import { fileFor, read, write } from '../files.js';
import { cleaned, problemWithCleaned } from './clean-signature.js';
import type { SecretStore } from './key-vault.js';
import type { TextSignature } from './signature.js';
import { DEFAULT_NAME, trimmed, withDefault, withoutSignature, withSignature, type Days, type SavedSignature } from './signatures.js';

export interface LinkedAccount {
  /** From the copy's fixed list; set at linking and never changed. */
  alias: string;
  type: AccountType;
  /** The Microsoft account: `<tenant ID>.<object ID>`. */
  identity: string;
  /** The address the person signs in with. Claude and the person see it; a log never does. */
  signInName: string;
  readOnly: boolean;
  /** The Key Vault secret that holds the refresh token. The token itself is never here. */
  secretName: string;
}

/** A finished Microsoft sign-in, ready to be linked. */
export interface SignedInAccount {
  alias: string;
  type: AccountType;
  identity: string;
  signInName: string;
  refreshToken: string;
}

/** What Microsoft gives for a stored refresh token. */
export interface RenewedSignIn {
  /** Good for a short time, for the caller alone. Never stored. */
  accessToken: string;
  /** Replaces the stored one. */
  refreshToken: string;
  /** For how many seconds the first can be used, where Microsoft says so. */
  expiresIn?: number;
}

/** The person changed the account while a tool was about to use it. */
export class AccountChangedError extends Error {}

/** The vault did not delete the sign-in of an account that was to be unlinked, so the account is still linked. */
export class SignInKeptError extends Error {}

/** One person and their accounts. Everything Claude or a browser may see is looked up by this ID. */
interface Person {
  id: string;
  accounts: LinkedAccount[];
}

/**
 * Who has linked which account, one small file per person in the state folder (the refresh
 * records there; using it for accounts too is an open question). Like those records,
 * this needs the mounted volume and the one-replica cap: changes wait for each other only within one
 * process.
 */
export class AccountStore {
  readonly #folder: string;
  readonly #signatures: string;
  readonly #secrets: SecretStore;
  #last: Promise<unknown> = Promise.resolve();

  constructor(stateDir: string, secrets: SecretStore) {
    this.#folder = join(stateDir, 'accounts');
    this.#signatures = join(stateDir, 'signatures');
    this.#secrets = secrets;
    mkdirSync(this.#folder, { recursive: true, mode: 0o700 });
  }

  list(personId: string): LinkedAccount[] {
    return this.#person(personId).accounts;
  }

  /**
   * The Microsoft account ID that ties this person to somebody in the firm's directory: that of the work
   * account, whichever account a call is about, or of the first one where there is no work account. Undefined when
   * nothing is linked.
   */
  microsoftAccountOf(personId: string): string | undefined {
    const accounts = this.list(personId);
    return (accounts.find(({ type }) => type === 'work') ?? accounts[0])?.identity;
  }

  /**
   * Stores the sign-in and returns the ID of the person it belongs to. `current` is the person whose
   * browser this is, if known. Their accounts gain this one, unless they already have a different
   * Microsoft account under that alias: an alias never quietly changes mailbox. The sign-in is then for
   * whoever holds the account already, or for a new person if `mayAddPerson`. That is only for a request
   * from Claude: a person added from the page would be one no Claude connection reaches. Otherwise
   * nothing is stored and the answer is undefined.
   */
  link(current: string | undefined, signIn: SignedInAccount, mayAddPerson: boolean): Promise<string | undefined> {
    const { refreshToken, ...account } = signIn;
    const isSame = (other: LinkedAccount) => other.alias === account.alias && other.identity === account.identity;

    return this.#inTurn(async () => {
      const holder = this.#everyone().find((person) => person.accounts.some(isSame));
      const here = current === undefined ? undefined : this.#person(current);
      const isFree = here?.accounts.every((other) => other.alias !== account.alias || isSame(other));
      const added = mayAddPerson ? { id: randomUUID(), accounts: [] } : undefined;
      const person: Person | undefined = (isFree ? here : undefined) ?? holder ?? added;
      if (!person) return undefined;

      const previous = holder?.accounts.find(isSame);
      const secretName = previous?.secretName ?? `microsoft-refresh-${randomUUID()}`;
      await this.#secrets.set(secretName, refreshToken);
      // Read-only until the person switches it off: the spec sets no starting state, so the safe one.
      const linked: LinkedAccount = { ...account, readOnly: previous?.readOnly ?? true, secretName };
      try {
        const known = person.accounts.some(isSame);
        this.#save({
          id: person.id,
          accounts: known ? person.accounts.map((other) => (isSame(other) ? linked : other)) : [...person.accounts, linked],
        });
        // The person has just proved the account is theirs, so it moves here from an earlier connection.
        if (holder && holder.id !== person.id) {
          this.#save({ id: holder.id, accounts: holder.accounts.filter((other) => !isSame(other)) });
        }
      } catch (error) {
        // No record would name the new secret, so nothing could ever delete it.
        if (!previous) await this.#secrets.delete(secretName).catch(() => undefined);
        throw error;
      }
      return person.id;
    });
  }

  setReadOnly(personId: string, alias: string, readOnly: boolean): Promise<void> {
    return this.#inTurn(async () => {
      const accounts = this.list(personId).map((account) => (account.alias === alias ? { ...account, readOnly } : account));
      this.#save({ id: personId, accounts });
    });
  }

  /**
   * Trades the account's stored sign-in at Microsoft, stores the replacement and only then gives the access
   * token. It takes its turn with linking and unlinking, so an unlinked sign-in is never written back. The
   * account's record must still be as the caller was given it: not unlinked, even if linked anew since, and not
   * made read-only. A person who only signed in again changes nothing here: the newest sign-in is read below.
   */
  renewSignIn(
    personId: string,
    account: LinkedAccount,
    renew: (refreshToken: string) => Promise<RenewedSignIn>,
  ): Promise<string> {
    return this.#inTurn(async () => {
      if (!this.list(personId).some((current) => isDeepStrictEqual(current, account))) {
        throw new AccountChangedError('the account was changed in the meantime');
      }
      const { accessToken, refreshToken } = await renew(await this.#secrets.get(account.secretName));
      await this.#secrets.set(account.secretName, refreshToken);
      return accessToken;
    });
  }

  /** The signatures the person has set for this account. The one from the mail build is called "Default". */
  signaturesOf(account: LinkedAccount): SavedSignature[] {
    const stored = read<{ signatures: SavedSignature[] } | TextSignature>(this.#signatureFile(account));
    if (!stored) return [];
    return 'signatures' in stored ? stored.signatures : [{ name: DEFAULT_NAME, isDefault: true, content: stored }];
  }

  /**
   * Adds a signature, or changes the one called `replaces`. `html` is cleaned here, whatever was done with it before.
   * Without `days`, or with both of them empty, it has none from now on. Gives the name it has now and what
   * was removed from it, or why nothing was saved.
   */
  async saveSignature(
    personId: string,
    account: LinkedAccount,
    { name, replaces, html, days }: { name: string; replaces?: string; html: string; days?: Days },
  ): Promise<{ name: string; removed: string[] } | { problem: string }> {
    const clean = cleaned(html);
    const wrong = problemWithCleaned(clean);
    if (wrong !== undefined) return { problem: wrong };
    const content = clean.signature;
    const problem = await this.#changeSignatures(personId, account, (list) => withSignature(list, { name, replaces, content, days }));
    return problem === undefined ? { name: trimmed(name), removed: clean.removed } : { problem };
  }

  /** Gives why nothing was changed, or undefined. */
  setDefaultSignature(personId: string, account: LinkedAccount, name: string): Promise<string | undefined> {
    return this.#changeSignatures(personId, account, (list) => withDefault(list, name));
  }

  /** Gives why nothing was removed, or undefined. */
  removeSignature(personId: string, account: LinkedAccount, name: string): Promise<string | undefined> {
    return this.#changeSignatures(personId, account, (list) => withoutSignature(list, name));
  }

  /** In turn, so that none is left behind for an account that is being unlinked. */
  #changeSignatures(
    personId: string,
    { secretName }: LinkedAccount,
    change: (list: SavedSignature[]) => SavedSignature[] | string,
  ): Promise<string | undefined> {
    return this.#inTurn(async () => {
      const account = this.list(personId).find((other) => other.secretName === secretName);
      if (!account) return 'This account is no longer linked.';
      const signatures = change(this.signaturesOf(account));
      if (typeof signatures === 'string') return signatures;
      const file = this.#signatureFile(account);
      if (signatures.length === 0) {
        rmSync(file, { force: true });
        return undefined;
      }
      mkdirSync(this.#signatures, { recursive: true, mode: 0o700 });
      write(file, { signatures });
      return undefined;
    });
  }

  /** The secret goes first: if that fails the account stays listed, so the person can try again. */
  unlink(personId: string, alias: string): Promise<void> {
    return this.#inTurn(async () => {
      const accounts = this.list(personId);
      const account = accounts.find((candidate) => candidate.alias === alias);
      if (!account) return;
      try {
        await this.#secrets.delete(account.secretName);
      } catch (error) {
        throw new SignInKeptError('the stored sign-in was not deleted', { cause: error });
      }
      rmSync(this.#signatureFile(account), { force: true });
      this.#save({ id: personId, accounts: accounts.filter((other) => other !== account) });
    });
  }

  /** By the secret's name, which is new for every linking: an account linked anew starts without any. */
  #signatureFile({ secretName }: LinkedAccount): string {
    return fileFor(this.#signatures, secretName);
  }

  #person(id: string): Person {
    return read<Person>(fileFor(this.#folder, id)) ?? { id, accounts: [] };
  }

  #everyone(): Person[] {
    return readdirSync(this.#folder)
      .filter((name) => name.endsWith('.json'))
      .flatMap((name) => read<Person>(join(this.#folder, name)) ?? []);
  }

  #save(person: Person): void {
    const file = fileFor(this.#folder, person.id);
    if (person.accounts.length > 0) write(file, person);
    else rmSync(file, { force: true });
  }

  /** One change at a time, because each waits for Key Vault between reading and writing its record. */
  #inTurn<T>(change: () => Promise<T>): Promise<T> {
    const result = this.#last.then(change);
    this.#last = result.catch(() => undefined);
    return result;
  }
}
