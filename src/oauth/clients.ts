import { CLAUDE_CALLBACK } from '../config.js';
import type { Signer } from './signer.js';

/** Where a Client ID Metadata Document may live. Claude's only, so nobody can aim our fetch elsewhere. */
const METADATA_HOST = 'claude.ai';
const METADATA_MAX_BYTES = 64 * 1024;
const METADATA_TIMEOUT_MS = 5000;

export type Registration =
  | { ok: true; client: Record<string, unknown> }
  | { ok: false; error: 'invalid_redirect_uri' | 'invalid_client_metadata'; description: string };

const onlyClaudeCallback = (value: unknown) =>
  Array.isArray(value) && value.length > 0 && value.every((uri) => uri === CLAUDE_CALLBACK);

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null && !Array.isArray(value);

/**
 * Dynamic Client Registration. The client ID is itself signed, so nothing is stored for a request
 * anyone can make, and it still works after the app has slept.
 */
export async function registerClient(signer: Signer, metadata: unknown): Promise<Registration> {
  if (!isRecord(metadata)) {
    return { ok: false, error: 'invalid_client_metadata', description: 'The request must be a JSON object' };
  }
  if (!onlyClaudeCallback(metadata.redirect_uris)) {
    return { ok: false, error: 'invalid_redirect_uri', description: `The only redirect accepted is ${CLAUDE_CALLBACK}` };
  }
  if ((metadata.token_endpoint_auth_method ?? 'none') !== 'none') {
    return { ok: false, error: 'invalid_client_metadata', description: 'Only public clients using PKCE are accepted' };
  }
  return {
    ok: true,
    client: {
      client_id: await signer.sign('client', {}),
      client_id_issued_at: Math.floor(Date.now() / 1000),
      redirect_uris: [CLAUDE_CALLBACK],
      grant_types: ['authorization_code', 'refresh_token'],
      response_types: ['code'],
      token_endpoint_auth_method: 'none',
    },
  };
}

/** True for a client we registered, or one whose metadata document on claude.ai checks out. */
export async function isKnownClient(signer: Signer, fetchFn: typeof fetch, clientId: string): Promise<boolean> {
  if (!clientId.startsWith('https://')) return (await signer.verify('client', clientId)) !== undefined;

  const url = URL.parse(clientId);
  // Comparing with the parsed form also refuses credentials, ports, fragments and dot segments.
  if (!url || url.pathname === '/' || clientId !== `https://${METADATA_HOST}${url.pathname}${url.search}`) return false;
  try {
    const response = await fetchFn(clientId, {
      headers: { accept: 'application/json' },
      redirect: 'error',
      signal: AbortSignal.timeout(METADATA_TIMEOUT_MS),
    });
    if (!response.ok) return false;
    const document: unknown = JSON.parse(await readLimited(response));
    return (
      isRecord(document) &&
      document.client_id === clientId &&
      Array.isArray(document.redirect_uris) &&
      document.redirect_uris.includes(CLAUDE_CALLBACK) &&
      (document.token_endpoint_auth_method ?? 'none') === 'none'
    );
  } catch {
    return false;
  }
}

async function readLimited(response: Response): Promise<string> {
  const decoder = new TextDecoder();
  let text = '';
  let size = 0;
  for await (const chunk of response.body ?? []) {
    size += chunk.byteLength;
    if (size > METADATA_MAX_BYTES) throw new Error('The metadata document is too large');
    text += decoder.decode(chunk, { stream: true });
  }
  return text + decoder.decode();
}
