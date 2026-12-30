import type { Browser } from './browser.js';
import type { Harness, HarnessOptions } from './helpers.js';
import { connectedBetween } from './sample-between.js';
import { callNewer } from './sample-box.js';
import { changeSample } from './sample-calendar.js';
import { callCard, cardOf, keyOf, type View } from './sample-card.js';
import { changeContact, connectedContacts, fullContact } from './sample-contacts.js';
import { WORK_DRIVE } from './sample-finding.js';
import { connectedLinks } from './sample-links.js';
import { connectedBoxes, idsOf, mails, REPLY_ON, TURN_ON } from './sample-mailbox.js';
import { connectedOwn, datesOn, ownMeeting, SERIES, theirMeeting } from './sample-own.js';
import { assigned, changePlanned, sampleDetails, samplePlan, samplePlanTask } from './sample-plans.js';
import { connectedTasks, sampleList, sampleTask } from './sample-tasks.js';

type Fields = Record<string, unknown>;

interface Ready {
  h: Harness;
  token: string;
  browser: Browser;
  /** The call that Claude makes, besides the alias. */
  args: Fields;
  /** Somebody else changes at Microsoft what the call is about. */
  meddle(): void;
}

/** One way to use a tool that needed the card, with something to do for it. */
export interface Change {
  what: string;
  tool: string;
  title: string;
  /** The button that does it, and the one that does not. */
  buttons: [string, string];
  /** What the page is called once it is done, once it was refused, and where to look when that is not certain. */
  ends: { done: string; not: string; look: string };
  ready(options?: HarnessOptions): Promise<Ready>;
}

const CALENDAR = { not: 'Nothing was changed', look: 'the calendar' };
const OFFICE = { not: 'Nothing was changed', look: 'the automatic replies in Outlook' };
const FILES = { look: 'the files and the folder' };

/** The nine tools, and those of their ways whose words differ. */
export const CHANGES: Change[] = [
  {
    what: 'a meeting changed',
    tool: 'cec_change_event',
    title: 'Change this meeting?',
    buttons: ['Change', "Don't"],
    ends: { done: 'Meeting changed', ...CALENDAR },
    async ready(options) {
      const event = ownMeeting();
      const own = await connectedOwn([event], options);
      return { ...own, args: { event_id: 'a', subject: 'new subject', add_attendees: ['far@other.test'], remove: ['ben@sample.test'] }, meddle: () => changeSample(event, { subject: 'theirs' }) };
    },
  },
  {
    what: 'a meeting cancelled',
    tool: 'cec_cancel_event',
    title: 'Cancel this meeting?',
    buttons: ['Cancel meeting', 'Keep it'],
    ends: { done: 'Meeting cancelled', ...CALENDAR },
    async ready(options) {
      const event = ownMeeting();
      const own = await connectedOwn([event], options);
      return { ...own, args: { event_id: 'a', message: 'sorry <b>all</b>' }, meddle: () => changeSample(event, { subject: 'theirs' }) };
    },
  },
  {
    what: 'a series cancelled',
    tool: 'cec_cancel_event',
    title: 'Cancel the whole series?',
    buttons: ['Cancel series', 'Keep it'],
    ends: { done: 'Series cancelled', ...CALENDAR },
    async ready(options) {
      const event = ownMeeting(SERIES);
      const own = await connectedOwn([event, ...datesOn('2037-03-11', '2037-03-18')], options);
      return { ...own, args: { event_id: 'a' }, meddle: () => changeSample(event, { subject: 'theirs' }) };
    },
  },
  {
    what: 'an invitation declined',
    tool: 'cec_answer_invite',
    title: 'Decline this invitation?',
    buttons: ['Decline', "Don't"],
    ends: { done: 'Answer sent', ...CALENDAR },
    async ready(options) {
      const event = theirMeeting();
      const own = await connectedOwn([event], options);
      return { ...own, args: { event_id: 'a', answer: 'decline', message: 'cannot come' }, meddle: () => changeSample(event, { subject: 'theirs' }) };
    },
  },
  {
    what: 'out-of-office turned on',
    tool: 'cec_out_of_office',
    title: 'Turn on this out-of-office reply?',
    buttons: ['Turn on', "Don't"],
    ends: { done: 'Out-of-office is on', ...OFFICE },
    async ready(options) {
      const boxes = await connectedBoxes({ reply: { ...REPLY_ON, status: 'disabled' } }, options);
      return { ...boxes, args: { ...TURN_ON }, meddle: () => Object.assign(boxes.box.reply, { externalReplyMessage: 'theirs' }) };
    },
  },
  {
    what: 'out-of-office turned off',
    tool: 'cec_out_of_office',
    title: 'Turn off your out-of-office reply?',
    buttons: ['Turn off', 'Keep it'],
    ends: { done: 'Out-of-office is off', ...OFFICE },
    async ready(options) {
      const boxes = await connectedBoxes({ reply: { ...REPLY_ON } }, options);
      return { ...boxes, args: { action: 'off', clear_texts: true }, meddle: () => Object.assign(boxes.box.reply, { externalReplyMessage: 'theirs' }) };
    },
  },
  {
    what: 'many emails moved',
    tool: 'cec_file_many_mails',
    title: 'Move these 12 emails?',
    buttons: ['Move', "Don't"],
    ends: { done: '12 emails moved', not: 'Nothing was changed', look: 'the mail folders' },
    async ready(options) {
      const messages = mails(12);
      const boxes = await connectedBoxes({ messages }, options);
      return { ...boxes, args: { message_ids: idsOf(messages), folder_id: 'f-customers' }, meddle: () => Object.assign(messages[3] ?? {}, { parentFolderId: 'f-other' }) };
    },
  },
  {
    what: 'a contact changed',
    tool: 'cec_change_contact',
    title: 'Change this contact?',
    buttons: ['Change', "Don't"],
    ends: { done: 'Contact changed', not: 'Nothing was changed', look: 'the contact in Outlook' },
    async ready(options) {
      const contact = fullContact();
      const contacts = await connectedContacts([contact], options);
      return { ...contacts, args: { contact_id: 'anna', company: 'new company', job_title: '', notes: 'new note\nsecond' }, meddle: () => changeContact(contact, { mobilePhone: '+1 212 555 0177' }) };
    },
  },
  {
    what: 'tasks saved in To Do and Planner',
    tool: 'cec_save_shared_tasks',
    title: 'Save these 2 tasks?',
    buttons: ['Save', "Don't"],
    ends: { done: '2 tasks saved', not: 'Nothing was changed', look: 'To Do and Planner' },
    async ready(options) {
      const task = samplePlanTask('a', { assignments: assigned('anna') });
      const plan = samplePlan('plan', [task]);
      plan.details.a = sampleDetails('a', 'old note', { s1: { title: 'step' } });
      const tasks = await connectedTasks([sampleList('team', { isShared: true }, [sampleTask('t')])], { planner: { plans: [plan] }, ...options });
      const wishes = [
        { list_id: 'team', task_id: 't', title: 'new title' },
        { plan_id: 'plan', task_id: 'a', notes: 'new note', add_people: ['ben@sample.test'], checklist: [{ text: 'more' }, { text: 'and more' }] },
      ];
      return { ...tasks, args: { tasks: wishes }, meddle: () => changePlanned(plan.tasks[0] ?? {}, { title: 'theirs' }) };
    },
  },
  {
    what: 'files copied',
    tool: 'cec_share_files',
    title: 'Copy these 2 files?',
    buttons: ['Copy', "Don't"],
    ends: { done: 'Being copied', not: 'Not copied', ...FILES },
    async ready(options) {
      const files = await connectedBetween(options);
      return { ...files, args: { action: 'copy', files: [`${WORK_DRIVE}/a`, `${WORK_DRIVE}/b`], folder: `${WORK_DRIVE}/shared` }, meddle: () => Object.assign(files.itemOf('a'), { eTag: 'theirs' }) };
    },
  },
  {
    what: 'a file replaced',
    tool: 'cec_share_files',
    title: 'Replace the content of this file?',
    buttons: ['Replace', "Don't"],
    ends: { done: 'Replaced', not: 'Not replaced', ...FILES },
    async ready(options) {
      const files = await connectedBetween(options);
      return { ...files, args: { action: 'replace', files: [`${WORK_DRIVE}/a`], replaces: `${WORK_DRIVE}/s` }, meddle: () => Object.assign(files.itemOf('s'), { eTag: 'theirs' }) };
    },
  },
  {
    what: 'a sharing link ended',
    tool: 'cec_end_link',
    title: 'End this sharing link?',
    buttons: ['End link', "Don't"],
    ends: { done: 'Link ended', not: 'Link not ended', look: 'who can open the file' },
    async ready(options) {
      const links = await connectedLinks(options);
      const [link] = await links.linksOf({ alias: 'work', file: `${WORK_DRIVE}/a` });
      return { ...links, args: { file: `${WORK_DRIVE}/a`, link }, meddle: () => Object.assign(links.itemOf('a'), { eTag: 'theirs' }) };
    },
  },
];

/** One of them at an app without the card, and the same call with it. */
export async function connectedChange({ tool, ready }: Change, options?: HarnessOptions) {
  const made = await ready(options);
  const { h, token, browser, args } = made;
  const call = { alias: 'work', ...args };
  const ask = (more: Fields = {}, capabilities: object = {}) => callNewer(h, token, tool, { ...call, ...more }, { capabilities });
  const status = (request: unknown, more: Fields = {}, as = token) => callNewer(h, as, 'cec_approval_status', { alias: 'work', request, ...more }, { capabilities: {} });
  const open = async (path: string, by = browser) => (await by.get(path)).text();
  const press = async (path: string, answer: 'send' | 'dont-send' = 'send', by = browser) => (await by.post(path, { answer })).text();
  /** What the card shows for the very same call. */
  const onCard = async () => {
    const key = keyOf(await callCard(h, token, tool, call));
    const view = (await cardOf(h, token).show(key)).structuredContent?.card as View & { labels: Record<string, string> };
    return { key, view };
  };
  h.calls.length = 0;
  return { ...made, call, ask, status, open, press, onCard };
}
