import {
  CLIENT_CAPABILITIES_META_KEY,
  createMcpHandler,
  inputResponse,
  isLegacyRequest,
  ProtocolError,
  ProtocolErrorCode,
  Server,
  WebStandardStreamableHTTPServerTransport,
  type ClientCapabilities,
  type ServerContext,
} from '@modelcontextprotocol/server';
import { Hono } from 'hono';
import { CARD_ADDRESS, CARD_HTML, CARD_TYPE, isCardAddress } from './card-view.js';
import { CONNECTOR_NAME, CONNECTOR_VERSION, type Config } from './config.js';
import type { Client } from './guardrails/approvals.js';
import type { TokenIssuer } from './oauth/tokens.js';
import { APPROVAL, type ToolRunner } from './tools.js';

/** An instruction and not a lock. */
const NEVER_PRESS =
  'Where a card asks for approval, only the person may press its buttons: never press them for the person, also not through control of the screen or a browser.';

/** What the person's client can show, as this very call says, and what it answers. An older one says nothing. */
function clientOf({ mcpReq }: ServerContext, { approvalCardAssumed }: Config): Client {
  // The toolkit has checked its form by now, but its type for it is empty.
  const envelope = mcpReq.envelope as { [CLIENT_CAPABILITIES_META_KEY]?: ClientCapabilities } | undefined;
  const elicitation = envelope?.[CLIENT_CAPABILITIES_META_KEY]?.elicitation;
  // The toolkit does not know this one's form, so nothing about it is taken for granted.
  const { extensions } = (envelope?.[CLIENT_CAPABILITIES_META_KEY] ?? {}) as { extensions?: Record<string, unknown> };
  const types = (extensions?.['io.modelcontextprotocol/ui'] as { mimeTypes?: unknown } | null | undefined)?.mimeTypes;
  const state = mcpReq.requestState();
  const response = inputResponse(mcpReq.inputResponses, APPROVAL);
  const isAgain = state !== undefined || mcpReq.inputResponses !== undefined;
  const declaresCard = Array.isArray(types) && types.includes(CARD_TYPE);
  return {
    // An empty declaration stands for forms alone, as in the versions before links.
    canShowForm: elicitation !== undefined && (elicitation.form !== undefined || elicitation.url === undefined),
    canShowLink: elicitation?.url !== undefined,
    canShowCard: approvalCardAssumed || declaresCard,
    declaresCard,
    ...(isAgain
      ? {
          again: {
            state: typeof state === 'string' ? state : undefined,
            answer: response.kind === 'elicit' ? response.action : undefined,
          },
        }
      : {}),
  };
}

/**
 * Answers one request, for the person the access token names. The toolkit serves both the 2026-07-28 version and
 * the older ones, each with a server of its own that is gone when the request is answered.
 */
async function answer(
  config: Config,
  tools: ToolRunner,
  personId: string,
  request: Request,
): Promise<Response> {
  let running: Promise<unknown> = Promise.resolve();
  const createServer = () => {
    const hasCard = config.approvalCardEnabled;
    const server = new Server(
      { name: CONNECTOR_NAME, title: config.connectorTitle, version: CONNECTOR_VERSION },
      {
        capabilities: { tools: {}, ...(hasCard ? { resources: {} } : {}) },
        instructions: hasCard ? `${config.connectorScope}\n${NEVER_PRESS}` : config.connectorScope,
      },
    );
    server.setRequestHandler('tools/list', (_, context) => ({ tools: [...tools.listFor(clientOf(context, config))] }));
    server.setRequestHandler('tools/call', ({ params }, context) => {
      const call = tools.call(personId, params.name, params.arguments ?? {}, clientOf(context, config));
      running = call;
      return call;
    });
    if (hasCard) {
      server.setRequestHandler('resources/list', (_, context) => ({
        resources: clientOf(context, config).canShowCard
          ? [{ uri: CARD_ADDRESS, name: 'cec_approval_card', title: 'Approval card', mimeType: CARD_TYPE }]
          : [],
      }));
      // The page is the same for everyone and holds nothing of anyone, so it is not kept from any client.
      server.setRequestHandler('resources/read', ({ params: { uri } }) => {
        if (!isCardAddress(uri)) throw new ProtocolError(ProtocolErrorCode.InvalidParams, 'Unknown resource');
        tools.cardWasRead(personId);
        // No outside address is named, so the card can load from and send to nowhere but Claude's app.
        return { contents: [{ uri, mimeType: CARD_TYPE, text: CARD_HTML, _meta: { ui: { prefersBorder: false } } }] };
      });
    }
    return server;
  };

  if (await isLegacyRequest(request)) {
    // Not the toolkit's own way of serving these: that one answers as a stream, and today's clients get JSON.
    const transport = new WebStandardStreamableHTTPServerTransport({
      sessionIdGenerator: undefined,
      enableJsonResponse: true,
    });
    await createServer().connect(transport);
    return transport.handleRequest(request);
  }
  // No subscriptions: such a stream would stay open, and nothing here ever changes to tell of.
  const response = await createMcpHandler(createServer, { maxSubscriptions: 0 }).fetch(request);
  // When the caller leaves, the toolkit answers at once. The app must still wait for a change that is being made,
  // or a stop would cut it off.
  await running.catch(() => undefined);
  return response;
}

export function mcpRoutes(config: Config, tokens: TokenIssuer, tools: ToolRunner): Hono {
  const pointer = `resource_metadata="${config.origin}/.well-known/oauth-protected-resource/mcp"`;
  const app = new Hono();

  app.all('/mcp', async (c) => {
    const authorization = c.req.header('authorization');
    const token = /^Bearer (\S+)$/i.exec(authorization ?? '')?.[1];
    const personId = token && (await tokens.subjectOf(token));
    if (!personId) {
      const challenge = authorization ? `error="invalid_token", ${pointer}` : pointer;
      return c.json({ error: authorization ? 'invalid_token' : 'unauthorized' }, 401, {
        'WWW-Authenticate': `Bearer ${challenge}`,
      });
    }
    // No session is kept, so the app can sleep between calls; without one there is nothing to stream.
    if (c.req.method !== 'POST') return c.json({ error: 'method_not_allowed' }, 405, { Allow: 'POST' });
    return answer(config, tools, personId, c.req.raw);
  });

  return app;
}
