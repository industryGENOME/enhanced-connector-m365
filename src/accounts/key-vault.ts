import type { SecretClient } from '@azure/keyvault-secrets';

/** Where Microsoft refresh tokens live: one secret per linked account. */
export interface SecretStore {
  /** Fails when there is no such secret. */
  get(name: string): Promise<string>;
  set(name: string, value: string): Promise<void>;
  /** Succeeds when the secret is already gone, so an interrupted unlink can be tried again. */
  delete(name: string): Promise<void>;
}

const isMissing = (error: unknown) => (error as { statusCode?: unknown } | undefined)?.statusCode === 404;

export function keyVaultSecrets(
  client: Pick<SecretClient, 'getSecret' | 'setSecret' | 'beginDeleteSecret' | 'purgeDeletedSecret'>,
): SecretStore {
  return {
    async get(name) {
      const { value } = await client.getSecret(name);
      if (!value) throw new Error('The secret has no value');
      return value;
    },
    async set(name, value) {
      await client.setSecret(name, value);
    },
    async delete(name) {
      try {
        await (await client.beginDeleteSecret(name)).pollUntilDone();
      } catch (error) {
        if (!isMissing(error)) throw error;
      }
      // Key Vault keeps a deleted secret recoverable for days, so that copy goes too, if the vault and the
      // app's role allow it. Where the vault does not, the unlink page says how long it is kept.
      try {
        await client.purgeDeletedSecret(name);
      } catch (error) {
        if (!isMissing(error)) {
          console.error('A deleted sign-in could not be purged: Key Vault keeps it recoverable until its retention ends');
        }
      }
    },
  };
}
