import { randomUUID } from 'node:crypto';
import { GRAPH, ORIGIN, WORK_NAME, type Harness, type HarnessOptions } from './helpers.js';
import { connectedChannels, POST } from './sample-channel.js';
import { connectedTeams, MESSAGE } from './sample-chat.js';
import { connectedCalendar, EVENT } from './sample-event.js';
import { connectedMail, EMAIL } from './sample-mail.js';

/** How everything about a change in the sample work account starts. */
export const FROM = `From: ${WORK_NAME} (work)`;

export const NEWER = '2026-07-28';
/** What a client of the newer version says it can show. */
export const FORM = { elicitation: { form: {} } };
export const FORM_AND_LINK = { elicitation: { form: {}, url: {} } };

/** One request as a client of the 2026-07-28 version makes it. */
export const newer = async (
  h: Harness,
  method: string,
  params: Record<string, unknown>,
  token?: string,
  capabilities: object = {},
) =>
  h.app.request(`${ORIGIN}/mcp`, {
    method: 'POST',
    headers: {
      'content-type': 'application/json',
      accept: 'application/json, text/event-stream',
      'mcp-protocol-version': NEWER,
      'mcp-method': method,
      ...(typeof (params.name ?? params.uri) === 'string' ? { 'mcp-name': String(params.name ?? params.uri) } : {}),
      ...(token ? { authorization: `Bearer ${token}` } : {}),
    },
    body: JSON.stringify({
      jsonrpc: '2.0',
      id: randomUUID(),
      method,
      params: {
        ...params,
        _meta: {
          'io.modelcontextprotocol/protocolVersion': NEWER,
          'io.modelcontextprotocol/clientInfo': { name: 'sample-client', version: '1.0.0' },
          'io.modelcontextprotocol/clientCapabilities': capabilities,
        },
      },
    }),
  });

interface ApprovalRequest {
  mode: string;
  message: string;
  url?: string;
  requestedSchema?: unknown;
}

export interface Asked {
  text: string;
  isError: boolean;
  /** The one request for the person's approval, if that is what came back. */
  request?: ApprovalRequest;
  state?: string;
  error?: { message: string };
}

export interface Reply {
  action?: string;
  state?: string;
  capabilities?: object;
}

/** Calls a tool as a client of the newer version. With an `action` or a `state` it is the call made again. */
export async function callNewer(
  h: Harness,
  token: string,
  name: string,
  args: Record<string, unknown>,
  { action, state, capabilities = FORM_AND_LINK }: Reply = {},
): Promise<Asked> {
  const params = {
    name,
    arguments: args,
    ...(action ? { inputResponses: { approval: { action, ...(action === 'accept' ? { content: {} } : {}) } } } : {}),
    ...(state === undefined ? {} : { requestState: state }),
  };
  const response = await newer(h, 'tools/call', params, token, capabilities);
  const { result, error } = (await response.json()) as {
    result?: {
      content?: { text: string }[];
      isError?: boolean;
      requestState?: string;
      inputRequests?: Record<string, { params: ApprovalRequest }>;
    };
    error?: { message: string };
  };
  const requests = Object.values(result?.inputRequests ?? {});
  if (requests.length > 1) throw new Error('More than one request at a time');
  return {
    text: result?.content?.map((part) => part.text).join('\n') ?? '',
    isError: result?.isError ?? false,
    request: requests[0]?.params,
    state: result?.requestState,
    error,
  };
}

/** What the app made or sent at Microsoft, as paths. Looking something up is left out. */
export const changesAt = (h: Harness) =>
  h.calls
    .filter(({ url, method }) => url.startsWith(GRAPH) && method !== 'GET')
    .map(({ url }) => decodeURIComponent(url.slice(GRAPH.length)));

/** The four sending tools, each with a call that is right and a few that differ from it. */
export const SENDING = [
  {
    kind: 'email',
    tool: 'cec_send_mail',
    args: EMAIL,
    connect: connectedMail,
    others: [{ to: ['other.person@sample.test'] }, { subject: 'other subject' }, { body: 'other body' }, { alias: 'personal' }],
    made: 2,
  },
  {
    kind: 'invite',
    tool: 'cec_create_event',
    args: EVENT,
    connect: connectedCalendar,
    others: [{ attendees: ['other.person@sample.test'] }, { end: '2037-03-11T15:50' }, { body: 'other body' }, { alias: 'personal' }],
    made: 1,
  },
  {
    kind: 'chat message',
    tool: 'cec_send_chat_message',
    args: MESSAGE,
    connect: connectedTeams,
    others: [{ to: ['first.person@sample.test'] }, { text: 'other text' }],
    made: 2,
  },
  {
    kind: 'channel post',
    tool: 'cec_post_channel_message',
    args: POST,
    connect: connectedChannels,
    others: [{ channel: 'Sample Private Room' }, { text: 'other text' }],
    made: 1,
  },
];

/** One of the four connected with the box on, and changes allowed on both accounts. */
export async function connectedBox(sending: (typeof SENDING)[number], options: HarnessOptions = {}) {
  const { h, token, setReadOnly } = await sending.connect({ approvalBoxEnabled: true, ...options });
  await setReadOnly('personal', 'off');
  h.calls.length = 0;
  const call = (args: Record<string, unknown> = {}, reply?: Reply) =>
    callNewer(h, token, sending.tool, { ...sending.args, ...args }, reply);
  return { h, token, call };
}

/** Email with the box on and its browser, for the full page. `personal` stays read-only. */
export async function connectedMailBox(options: HarnessOptions = {}) {
  const mail = await connectedMail({ approvalBoxEnabled: true, ...options });
  const call = (args: Record<string, unknown> = {}, reply?: Reply) =>
    callNewer(mail.h, mail.token, 'cec_send_mail', { ...EMAIL, ...args }, reply);
  return { ...mail, call };
}

/** Too long for the box. */
export const LONG_BODY = `first sample line\n${'sample long words '.repeat(300)}\nlast sample line`;
export const pathOfPage = (asked: Asked) => (asked.request?.url ?? '').slice(ORIGIN.length);
