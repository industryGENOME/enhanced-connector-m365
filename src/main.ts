import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { ManagedIdentityCredential } from '@azure/identity';
import { SecretClient } from '@azure/keyvault-secrets';
import type { JWK } from 'jose';
import { keyVaultSecrets } from './accounts/key-vault.js';
import { createApp } from './app.js';
import { PERMISSION_ROWS } from './microsoft/permissions.js';
import { readConfig, setting } from './settings.js';
import { stopOnSignal } from './stop.js';

/** The audience Microsoft Entra expects of a managed identity standing in for a client secret. */
const TOKEN_EXCHANGE_SCOPE = 'api://AzureADTokenExchange/.default';

/** Azure's storage, for the locked copy of the audit log. */
const STORAGE_SCOPE = 'https://storage.azure.com/.default';

// First, so that a stop is also heeded while the app is still starting.
const stopper = stopOnSignal();
const config = readConfig(process.env);

const identity = new ManagedIdentityCredential({ clientId: setting(process.env, 'CEC_MANAGED_IDENTITY_CLIENT_ID') });
const vault = new SecretClient(setting(process.env, 'CEC_KEY_VAULT_URL'), identity);
const signingKey = await vault.getSecret(setting(process.env, 'CEC_SIGNING_KEY_NAME'));

const app = await createApp({
  config,
  signingKey: JSON.parse(signingKey.value ?? '') as JWK,
  stateDir: setting(process.env, 'CEC_STATE_DIR'),
  tempDir: join(tmpdir(), 'cec-files'),
  permissions: PERMISSION_ROWS,
  fetch,
  // The same identity for both registrations. If Microsoft ever asks for a Key Vault
  // certificate instead, this is what changes.
  clientAssertion: async () => (await identity.getToken(TOKEN_EXCHANGE_SCOPE)).token,
  auditCopyPass: async () => (await identity.getToken(STORAGE_SCOPE)).token,
  secrets: keyVaultSecrets(vault),
  // None yet besides the app's own (src/app.ts). More come with later functions.
  tools: [],
});

stopper.serve(app.fetch, Number(process.env.PORT ?? 8080), (port) => {
  console.log(`Listening on port ${port}`);
});
