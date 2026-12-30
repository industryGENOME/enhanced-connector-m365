import { GRAPH, type HarnessOptions, type OutboundCall } from './helpers.js';
import { connectedMail } from './sample-mail.js';
import { callTool } from './sample-tools.js';

export type SampleEvent = Record<string, unknown> & { id: string; from: string; to: string };

/** The mailbox's zone as Microsoft names it, and below the same for `Intl`. */
export const ZONE = 'W. Europe Standard Time';
const PLACES: Record<string, string> = { [ZONE]: 'Europe/Berlin', 'Eastern Standard Time': 'America/New_York' };

/** An event as Microsoft keeps it: `from` and `to` are moments in UTC, or two days for one that takes whole days. */
export const sampleEvent = (id: string, from: string, to: string, fields: Record<string, unknown> = {}): SampleEvent => ({
  id,
  from,
  to,
  subject: `sample subject ${id}`,
  isAllDay: !from.includes('T'),
  isCancelled: false,
  isOrganizer: false,
  isOnlineMeeting: false,
  sensitivity: 'normal',
  type: 'singleInstance',
  seriesMasterId: null,
  recurrence: null,
  location: { displayName: `sample place ${id}` },
  organizer: { emailAddress: { name: 'Sample Organizer', address: 'organizer@sample.test' } },
  responseStatus: { response: 'notResponded', time: '0001-01-01T00:00:00Z' },
  attendees: [
    { type: 'required', status: { response: 'accepted' }, emailAddress: { name: 'First Person', address: 'first.person@sample.test' } },
    { type: 'optional', status: { response: 'tentativelyAccepted' }, emailAddress: { name: 'Second Person', address: 'second.person@sample.test' } },
    { type: 'resource', status: { response: 'none' }, emailAddress: { name: 'Room One', address: 'room.one@sample.test' } },
  ],
  body: { contentType: 'text', content: `sample text ${id}\r\nsecond line` },
  ...fields,
});

const localTime = (moment: string, zone: string) =>
  `${new Date(moment).toLocaleString('sv-SE', { timeZone: PLACES[zone] ?? 'UTC' }).replace(' ', 'T')}.0000000`;

const zoneIn = ({ headers }: OutboundCall) => /outlook\.timezone="([^"]+)"/.exec(headers.get('prefer') ?? '')?.[1] ?? 'UTC';

/** How often an event was changed, for the version that Microsoft gives with it. */
const versions = new WeakMap<SampleEvent, number>();
const etagOf = (event: SampleEvent) => `W/"${event.id}-${versions.get(event) ?? 0}"`;

/** Somebody changes the event at Microsoft, so that it has another version from now on. */
export function changeSample(event: SampleEvent, fields: Record<string, unknown>) {
  Object.assign(event, fields);
  versions.set(event, (versions.get(event) ?? 0) + 1);
}

/** The event in the zone that was asked for. That whole days stay midnight to midnight in any zone is assumed. */
function given(whole: SampleEvent, timeZone: string) {
  const { from, to, ...event } = whole;
  const time = (moment: string) => ({ dateTime: event.isAllDay ? `${moment}T00:00:00.0000000` : localTime(moment, timeZone), timeZone });
  return { '@odata.etag': etagOf(whole), ...event, start: time(from), end: time(to) };
}

/** What becomes of an event by each of these. That Microsoft answers 202 without a body to all of them is assumed. */
const ACTIONS: Record<string, object> = {
  cancel: { isCancelled: true },
  accept: { responseStatus: { response: 'accepted' } },
  tentativelyAccept: { responseStatus: { response: 'tentativelyAccepted' } },
  decline: { responseStatus: { response: 'declined' } },
};

/**
 * Microsoft's stub for a calendar: one event by its ID, the view of a stretch of time and the dates of one series in it, in
 * pages of at most `perPage`.
 */
function sampleCalendar(events: readonly SampleEvent[], zone: unknown, perPage: number) {
  return (call: OutboundCall): Response | undefined => {
    const { pathname, searchParams } = new URL(call.url);
    if (call.method === 'PATCH') {
      const wanted = decodeURIComponent(/\/me\/events\/([^/]+)$/.exec(pathname)?.[1] ?? '');
      const changed = events.find((event) => event.id === wanted);
      if (!changed) return undefined;
      // That Microsoft looks at the version is assumed (SRC-60).
      const version = call.headers.get('if-match');
      if (version !== null && version !== etagOf(changed)) return new Response(null, { status: 412 });
      // The stub keeps times in a form of its own, so a new time is seen only in what was sent.
      const { subject, location, attendees, sensitivity } = { ...changed, ...(JSON.parse(call.body) as Record<string, unknown>) };
      changeSample(changed, { subject, location, attendees, sensitivity });
      return Response.json(given(changed, zoneIn(call)));
    }
    const [, acted, action] = /\/me\/events\/([^/]+)\/(cancel|accept|tentativelyAccept|decline)$/.exec(pathname) ?? [];
    if (call.method === 'POST' && acted !== undefined && action !== undefined) {
      const found = events.find((event) => event.id === decodeURIComponent(acted));
      if (!found) return new Response(null, { status: 404 });
      changeSample(found, { ...ACTIONS[action] });
      return new Response(null, { status: 202 });
    }
    if (call.method !== 'GET') return undefined;
    if (pathname.endsWith('/me/mailboxSettings/timeZone')) return Response.json({ value: zone });
    const id = /\/me\/events\/([^/]+)$/.exec(pathname)?.[1];
    if (id !== undefined) {
      const found = events.find((event) => event.id === decodeURIComponent(id));
      return found ? Response.json(given(found, zoneIn(call))) : Response.json({ error: { code: 'ErrorItemNotFound' } }, { status: 404 });
    }
    const series = /\/me\/events\/([^/]+)\/instances$/.exec(pathname)?.[1];
    if (series === undefined && !pathname.endsWith('/me/calendarView')) return undefined;
    const start = Date.parse(searchParams.get('startDateTime') ?? '');
    const end = Date.parse(searchParams.get('endDateTime') ?? '');
    if (Number.isNaN(start) || Number.isNaN(end)) return new Response(null, { status: 400 });
    const within = events
      .filter(({ seriesMasterId }) => series === undefined || seriesMasterId === decodeURIComponent(series))
      .filter(({ from, to }) => Date.parse(from) < end && Date.parse(to) > start)
      .sort((a, b) => Date.parse(a.from) - Date.parse(b.from));
    const at = Number(searchParams.get('sample-page') ?? 0);
    const until = at + Math.min(perPage, Number(searchParams.get('$top') ?? 10));
    const next = new URL(call.url);
    next.searchParams.set('sample-page', String(until));
    return Response.json({
      value: within.slice(at, until).map((event) => given(event, zoneIn(call))),
      ...(until < within.length ? { '@odata.nextLink': next.href } : {}),
    });
  };
}

/** Claude connected with both accounts linked and the calendar switched on. `personal` is read-only. */
export async function connectedEvents(
  events: readonly SampleEvent[],
  { zone = ZONE, perPage = 1000, graph, ...options }: HarnessOptions & { zone?: unknown; perPage?: number } = {},
) {
  const calendar = sampleCalendar(events, zone, perPage);
  const mail = await connectedMail({
    sendEnabled: false,
    approvalBoxEnabled: true,
    approvalCardEnabled: true,
    calendarEnabled: true,
    graph: (call) => graph?.(call) ?? calendar(call),
    ...options,
  });
  const list = (args: Record<string, unknown> = {}) =>
    callTool(mail.h, mail.token, 'cec_list_events', { alias: 'work', first_day: '2026-03-02', last_day: '2026-03-08', ...args });
  const read = (args: Record<string, unknown> = {}) => callTool(mail.h, mail.token, 'cec_read_event', { alias: 'work', event_id: 'a', ...args });
  const asked = () => mail.h.calls.filter(({ url }) => url.startsWith(GRAPH));
  return { ...mail, list, read, asked };
}
