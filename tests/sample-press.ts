import type { Browser } from './browser.js';
import { GRAPH, type Harness } from './helpers.js';
import { CHANGES, connectedChange } from './sample-changes.js';
import { PAGE_KINDS } from './sample-page.js';

/** What was asked of Microsoft that does more than look. */
export const changesIn = (h: Harness) =>
  h.calls
    .filter(({ method, url }) => method !== 'GET' && url.startsWith(GRAPH) && !/\/(?:search\/query|getSchedule|findMeetingTimes|translateExchangeIds|\$batch)$/.test(url))
    .map(({ method, url }) => `${method} ${decodeURIComponent(url.slice(GRAPH.length))}`);
/** Every way to change something that needs the person, with the same call for an app with the card and one without. */
interface Ready {
  h: Harness;
  token: string;
  browser: Browser;
  call: Record<string, unknown>;
  meddle?: () => void;
}
export const NEEDS_PRESS: { what: string; tool: string; ready(): Promise<Ready> }[] = [
  ...PAGE_KINDS.map(({ kind, tool, args, connect }) => ({
    what: kind,
    tool,
    ready: async () => ({ ...(await connect({ approvalBoxEnabled: true, approvalCardEnabled: true })), call: args }),
  })),
  ...CHANGES.map((change) => ({ what: change.what, tool: change.tool, ready: () => connectedChange(change) })),
];
