import { GRAPH, OBJECT_ID, type HarnessOptions, type OutboundCall } from './helpers.js';
import { ZONE } from './sample-calendar.js';
import { connectedMail } from './sample-mail.js';
import { callTool } from './sample-tools.js';

type Entry = Record<string, unknown>;

/** Someone in the firm's directory, as Microsoft gives them. The address is `<id>@sample.test`. */
export const samplePerson = (id: string, displayName: string, fields: Entry = {}): Entry & { id: string } => ({
  '@odata.type': '#microsoft.graph.user',
  id,
  displayName,
  mail: `${id}@sample.test`,
  userPrincipalName: `${id}@sample.test`,
  ...fields,
});

export const ANNA = samplePerson('anna', 'Anna Sample');
export const BEN = samplePerson('ben', 'Ben Sample');
export const GUEST = samplePerson('guest', 'Guest Sample', { userPrincipalName: 'guest_other.test#EXT#@sample.test' });
/** The account itself, by the object ID it signed in with. */
const SELF = samplePerson(OBJECT_ID, 'Self Sample', { mail: 'self@sample.test', userPrincipalName: 'self@sample.test' });
const PEOPLE = [ANNA, BEN, GUEST, SELF];

export const GROUP_ID = '77777777-7777-4777-8777-777777777777';
export const GROUP = { id: GROUP_ID, displayName: 'Sample Group' };

const during = (from: string, to: string) => ({
  start: { dateTime: `2026-03-${from}:00.0000000`, timeZone: ZONE },
  end: { dateTime: `2026-03-${to}:00.0000000`, timeZone: ZONE },
});

/** An entry of a colleague's calendar with what must never be passed on. The times are local to the zone asked for. */
export const entry = (status: string, from: string, to: string, fields: Entry = {}): Entry => ({
  isPrivate: false,
  status,
  subject: 'zzsubject',
  location: 'zzplace',
  isMeeting: true,
  ...during(from, to),
  ...fields,
});

/** One suggestion of Microsoft's. */
export const suggestion = (from: string, to: string, fields: Entry = {}): Entry => ({
  confidence: 100,
  organizerAvailability: 'free',
  attendeeAvailability: [{ availability: 'free', attendee: { emailAddress: { address: 'anna@sample.test' } } }],
  locations: [],
  meetingTimeSlot: during(from, to),
  ...fields,
});

interface SampleFirm {
  people?: readonly Entry[];
  groups?: readonly Entry[];
  members?: readonly Entry[];
  /** What Microsoft gives for an address besides the address itself. Without it the calendar is empty. */
  schedules?: Record<string, Entry>;
  suggestions?: readonly Entry[];
  perPage?: number;
  zone?: unknown;
}

/** Microsoft's stub for the directory and for free and busy times. */
function sampleFirm({ people = PEOPLE, groups = [GROUP], members = [], schedules = {}, suggestions = [], perPage = 1000, zone = ZONE }: SampleFirm) {
  const none = () => Response.json({ error: { code: 'Request_ResourceNotFound' } }, { status: 404 });
  return (call: OutboundCall): Response | undefined => {
    const url = new URL(call.url);
    const path = decodeURIComponent(url.pathname.slice('/v1.0'.length));
    const filter = url.searchParams.get('$filter') ?? '';
    const page = (all: readonly Entry[]) => {
      const at = Number(url.searchParams.get('sample-page') ?? 0);
      const until = at + perPage;
      const next = new URL(call.url);
      next.searchParams.set('sample-page', String(until));
      return Response.json({ value: all.slice(at, until), ...(until < all.length ? { '@odata.nextLink': next.href } : {}) });
    };
    if (call.method === 'POST') {
      if (path === '/me/calendar/getSchedule') {
        const { schedules: asked } = JSON.parse(call.body) as { schedules: string[] };
        return Response.json({
          value: asked.map((scheduleId) => ({ scheduleId, availabilityView: '0', scheduleItems: [], ...schedules[scheduleId] })),
        });
      }
      return path === '/me/findMeetingTimes' ? Response.json({ emptySuggestionsReason: '', meetingTimeSuggestions: suggestions }) : undefined;
    }
    if (path === '/me/mailboxSettings/timeZone') return Response.json({ value: zone });
    // Only the text in the first quotes is looked at: the start of a name, or the whole of a name or an address.
    const wanted = (/'((?:[^']|'')*)'/.exec(filter)?.[1] ?? '').replaceAll("''", "'").toLowerCase();
    const isWhole = (field: string) => (found: Entry) => String(found[field]).toLowerCase() === wanted;
    const begins = (found: Entry) => String(found.displayName).toLowerCase().startsWith(wanted);
    if (path === '/users') return page(people.filter(filter.startsWith('mail eq') ? isWhole('mail') : begins));
    if (path === '/groups') return page(groups.filter(filter.startsWith('displayName eq') ? isWhole('displayName') : begins));
    const person = /^\/users\/([^/]+)$/.exec(path)?.[1];
    if (person !== undefined) {
      const found = people.find(({ userPrincipalName }) => userPrincipalName === person);
      return found ? Response.json(found) : none();
    }
    const [, group, isMembers] = /^\/groups\/([^/]+)(\/members)?$/.exec(path) ?? [];
    if (group === undefined) return undefined;
    const found = groups.find(({ id }) => id === group);
    if (!found) return none();
    return isMembers ? page(members) : Response.json(found);
  };
}

/** Claude connected with both accounts linked and the calendar switched on. `personal` is read-only. */
export async function connectedFirm(firm: SampleFirm = {}, { graph, ...options }: HarnessOptions = {}) {
  const stub = sampleFirm(firm);
  const mail = await connectedMail({
    sendEnabled: false,
    approvalBoxEnabled: true,
    approvalCardEnabled: true,
    calendarEnabled: true,
    graph: (call) => graph?.(call) ?? stub(call),
    ...options,
  });
  const find = (args: Record<string, unknown> = {}) => callTool(mail.h, mail.token, 'cec_find_people', { alias: 'work', ...args });
  const times = (args: Record<string, unknown> = {}) =>
    callTool(mail.h, mail.token, 'cec_find_times', { alias: 'work', people: ['anna@sample.test'], first_day: '2026-03-02', last_day: '2026-03-04', ...args });
  const asked = () => mail.h.calls.filter(({ url }) => url.startsWith(GRAPH));
  /** What was sent to this path of Microsoft Graph, each time. */
  const sentTo = (path: string) =>
    asked()
      .filter(({ url }) => url === `${GRAPH}${path}`)
      .map(({ body }) => JSON.parse(body) as Record<string, unknown>);
  /** The permissions of each pass, in order. */
  const scopes = () =>
    mail.h.calls
      .filter(({ url }) => url.includes('login.'))
      .map(({ body }) => (new URLSearchParams(body).get('scope') ?? '').replaceAll('https://graph.microsoft.com/', ''));
  return { ...mail, find, times, asked, sentTo, scopes };
}
