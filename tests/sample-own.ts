import { GRAPH } from './helpers.js';
import { connectedEvents, sampleEvent, type SampleEvent } from './sample-calendar.js';
import { callCard, cardOf, cardPage, openCard, type Answer, type CallTool } from './sample-card.js';
import { EVENT } from './sample-event.js';
import { callTool } from './sample-tools.js';

type Fields = Record<string, unknown>;

/** Somebody on a meeting, as Microsoft gives them. The address is `<id>@sample.test`. */
export const onIt = (id: string, type = 'required', response = 'accepted'): Fields => ({
  type,
  status: { response, time: '2037-01-05T08:00:00Z' },
  emailAddress: { name: `Sample ${id}`, address: `${id}@sample.test` },
});

/** Something this account organized, on Wednesday, 11 March 2037, from 15:00 to 15:45 in New York. Nobody else is on it. */
export const ownEvent = ({ from = '2037-03-11T19:00Z', to = '2037-03-11T19:45Z', ...fields }: Fields = {}): SampleEvent =>
  sampleEvent('a', String(from), String(to), {
    subject: 'old subject',
    location: { displayName: 'old place' },
    isOrganizer: true,
    onlineMeeting: null,
    attendees: [],
    ...fields,
  });

export const PEOPLE = [onIt('anna'), onIt('ben', 'optional', 'tentativelyAccepted'), onIt('room', 'resource')];
export const ownMeeting = (fields: Fields = {}) => ownEvent({ attendees: PEOPLE, ...fields });
/** A series on every Wednesday. */
export const SERIES = {
  type: 'seriesMaster',
  recurrence: {
    pattern: { type: 'weekly', interval: 1, daysOfWeek: ['wednesday'], firstDayOfWeek: 'sunday' },
    range: { type: 'endDate', startDate: '2037-03-11', endDate: '2037-06-03' },
  },
};

/** The dates of that series on these days, for the calendar next to it. */
export const datesOn = (...days: string[]) =>
  days.map((day, index) => ownMeeting({ id: `a-${index}`, type: 'occurrence', seriesMasterId: 'a', from: `${day}T19:00Z`, to: `${day}T19:45Z` }));

/** A meeting at the same time that somebody else organized, to which this account is invited. */
export const theirMeeting = (fields: Fields = {}) =>
  ownMeeting({ isOrganizer: false, subject: 'their subject', location: { displayName: 'their place' }, ...fields });

/** The calendar with invites and cancelling on, for a client that shows the card. */
export async function connectedOwn(events: readonly SampleEvent[] = [], options: Parameters<typeof connectedEvents>[1] = {}) {
  const calendar = await connectedEvents(events, { invitesEnabled: true, cancelEnabled: true, workName: 'owner@sample.test', ...options });
  const { h, token, asked } = calendar;
  const call: CallTool = (name, args) => callCard(h, token, name, args);
  const html = await cardPage(h, token);
  return {
    ...calendar,
    ...cardOf(h, token),
    save: (args: Fields = {}) => callTool(h, token, 'cec_save_entry', { alias: 'work', ...args }),
    change: (args: Fields = {}) => callCard(h, token, 'cec_change_event', { alias: 'work', event_id: 'a', ...args }),
    cancel: (args: Fields = {}) => callCard(h, token, 'cec_cancel_event', { alias: 'work', event_id: 'a', ...args }),
    answer: (args: Fields = {}) => callCard(h, token, 'cec_answer_invite', { alias: 'work', event_id: 'a', answer: 'accept', ...args }),
    invite: (args: Fields = {}) => callCard(h, token, 'cec_create_event', { ...EVENT, ...args }),
    open: (prepared: Answer) => openCard(html, prepared, call),
    /** Everything that was asked of Microsoft besides looking. */
    changes: () =>
      asked()
        .filter(({ method }) => method !== 'GET')
        .map(({ method, url, body }) => ({ what: `${method} ${url.slice(GRAPH.length)}`, body: JSON.parse(body) as Fields })),
  };
}
