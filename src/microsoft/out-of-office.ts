import { escapeHtml } from '../accounts/signature.js';
import type { LabelledText } from '../guardrails/shown.js';
import { visible } from '../guardrails/shown.js';
import { NotBegun, ToolFailure, type WriteTool } from '../tools.js';
import { clockOf } from './calendar.js';
import { clockIn, dayAndTime, instantOf, problemWithTimes, TIME_INPUT } from './create-event.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { MAX_TEXT, problemWithBody, takesOnly } from './input.js';
import { problemWithMailbox } from './mail-folders.js';
import { REFUSED } from './own-event.js';
import { plainOf } from './plain-text.js';

/** GP-09. */
const PERMISSIONS = ['MailboxSettings.ReadWrite'];
const SETTING = '/me/mailboxSettings/automaticRepliesSetting';
/** Our own choice of number. */
const MAX_DAYS_AHEAD = 366;
const DAY_MS = 86_400_000;

/** Who the others are that get a reply: what Microsoft calls it, and what the card says. */
const OTHERS = {
  nobody: { audience: 'none', shown: 'nobody' },
  contacts: { audience: 'contactsOnly', shown: 'only contacts of this account' },
  everyone: { audience: 'all', shown: 'everyone' },
} as const;
type Others = keyof typeof OTHERS;
const isOthers = (value: unknown): value is Others => typeof value === 'string' && Object.hasOwn(OTHERS, value);

const STATES = new Map([['disabled', 'off'], ['alwaysEnabled', 'on, with no end'], ['scheduled', 'on for a set time']]);
const ACTIONS = ['show', 'on', 'off'];

interface Wanted {
  start: string;
  end: string;
  time_zone: string;
  text_for_colleagues: string;
  others: Others;
  text_for_others?: string;
}

/** The setting as Microsoft has it now. Its times are in the zone that Microsoft names, and its texts are page code. */
interface Setting {
  status: string;
  externalAudience: unknown;
  scheduledStartDateTime: unknown;
  scheduledEndDateTime: unknown;
  internalReplyMessage: unknown;
  externalReplyMessage: unknown;
}

/** The words of the person as page code that shows just them. */
const htmlOf = (text: string) => escapeHtml(text).replace(/\r\n?|\n/g, '<br>');

const audienceOf = ({ externalAudience }: Setting) => Object.values(OTHERS).find(({ audience }) => audience === externalAudience)?.shown ?? 'not known';

function timeShown(time: unknown): string {
  if (time === undefined || time === null) return 'not given';
  const { local, zone } = clockOf(time);
  return `${dayAndTime(local)}, ${visible(zone) || 'time zone not given'}`;
}

/** What is set, in facts and texts, for the card and for Claude alike. */
function describe(setting: Setting): { facts: (readonly [string, string])[]; texts: LabelledText[] } {
  const others = audienceOf(setting);
  return {
    facts: [
      ['Set now', STATES.get(setting.status) ?? ''],
      ...(setting.status === 'scheduled' ? [['Start', timeShown(setting.scheduledStartDateTime)] as const, ['End', timeShown(setting.scheduledEndDateTime)] as const] : []),
      ['Others who get a reply', others],
    ],
    texts: textsOf(plainOf(setting.internalReplyMessage), others === OTHERS.nobody.shown ? undefined : plainOf(setting.externalReplyMessage)),
  };
}

const textsOf = (colleagues: string, others: string | undefined): LabelledText[] => [
  { label: 'Text for colleagues', text: colleagues },
  ...(others === undefined ? [] : [{ label: 'Text for others', text: others }]),
];

/** Each text that is saved, also one that nobody gets now. */
const savedTexts = (setting: Setting) =>
  (
    [
      { name: 'internalReplyMessage', who: 'colleagues' },
      { name: 'externalReplyMessage', who: 'others' },
    ] as const
  )
    .map((each) => ({ ...each, text: plainOf(setting[each.name]) }))
    .filter(({ text }) => text !== '');

async function readSetting(graph: GraphClient, pass: string): Promise<Setting> {
  try {
    const given = (await (await graph.request(pass, 'GET', SETTING)).json()) as Record<string, unknown>;
    const { status, externalAudience, scheduledStartDateTime, scheduledEndDateTime, internalReplyMessage, externalReplyMessage } = given;
    if (typeof status !== 'string' || !STATES.has(status)) throw new GraphError('Microsoft Graph did not say whether out-of-office is on');
    const setting = { status, externalAudience, scheduledStartDateTime, scheduledEndDateTime, internalReplyMessage, externalReplyMessage };
    // Throws for a time that cannot be read.
    describe(setting);
    return setting;
  } catch (error) {
    throw new NotBegun('Microsoft did not give the out-of-office setting. Nothing was changed.', reasonOf(error));
  }
}

const FOR_ON = ['start', 'end', 'time_zone', 'text_for_colleagues', 'others', 'text_for_others'];
const FOR_OFF = ['clear_texts', 'others'];
const WRONG_OTHERS = '"others" must be nobody, contacts or everyone.';

/** What is wrong with what is given for switching it off, or undefined. */
function problemWithOff({ clear_texts: clears, others, ...rest }: Record<string, unknown>): string | undefined {
  if (Object.keys(rest).length > 0) return 'Everything besides "action", "clear_texts" and "others" is only for switching it on.';
  if (clears !== undefined && clears !== true) return '"clear_texts" must be true, or left out.';
  return others === undefined || isOthers(others) ? undefined : WRONG_OTHERS;
}

/** What is wrong with what is given for switching it on, or undefined. */
function problemWithReply({ start, end, time_zone: zone, text_for_colleagues: colleagues, others, text_for_others: forOthers }: Record<string, unknown>): string | undefined {
  if (end === undefined) return 'An "end" is required, so that no reply runs on unseen.';
  // A start may pass while the card waits, so one in the past counts as at once.
  const problem = problemWithTimes(start, end, zone, true);
  if (problem !== undefined) return problem;
  const clock = clockIn(zone);
  const endsAt = (clock && instantOf(String(end), clock)) ?? 0;
  if (endsAt <= Date.now()) return 'The end is in the past in that time zone.';
  // From the start on where that is still to come, as a leave can be planned long before.
  const startsAt = (clock && instantOf(String(start), clock)) ?? 0;
  if (endsAt - Math.max(startsAt, Date.now()) > MAX_DAYS_AHEAD * DAY_MS) return 'A reply can be on for at most one year.';
  const problemWithReplyText = (name: string, value: unknown) =>
    typeof value === 'string' && value.trim() === '' ? `"${name}" must not be empty.` : problemWithBody(value, `"${name}"`);
  const wrong = problemWithReplyText('text_for_colleagues', colleagues);
  if (wrong !== undefined) return wrong;
  if (!isOthers(others)) return WRONG_OTHERS;
  if (others !== 'nobody') return problemWithReplyText('text_for_others', forOthers);
  return forOthers === undefined ? undefined : 'Nobody else gets a reply, so leave out "text_for_others".';
}

/** The moment as Microsoft takes it. In UTC, which leaves no doubt about the name of a zone. */
function inUtc(local: string, zone: string) {
  const clock = clockIn(zone);
  const instant = clock && instantOf(local, clock);
  // Both were checked before.
  if (instant === undefined) throw new NotBegun('The time cannot be used. Nothing was done.', 'a time that was checked could not be read');
  return { dateTime: new Date(instant).toISOString().slice(0, 19), timeZone: 'UTC' };
}

const isSameTime = (one: unknown, other: unknown) => JSON.stringify(clockOf(one)) === JSON.stringify(clockOf(other));

const wordsOf = (html: unknown) => plainOf(html).split(/\s+/).join(' ');

/** Whether Microsoft gives what was asked for. The texts may come back in page code of its own, so what they say is compared. */
function isAsAsked(now: Setting, asked: Partial<Setting>): boolean {
  return Object.entries(asked).every(([name, value]) => {
    const given = now[name as keyof Setting];
    if (name.endsWith('DateTime')) return isSameTime(given, value);
    if (name.endsWith('Message')) return wordsOf(given) === wordsOf(value);
    return given === value;
  });
}

/**
 * cec_out_of_office: a change is made by the card or the approval page alone, and showing what is set needs none. It exists only
 * on a copy where the mailbox tools are switched on: see `createApp`.
 */
export function outOfOfficeTool(graph: GraphClient): WriteTool {
  const description =
    'Shows the out-of-office reply of a linked account, or switches it on or off. With "show" it tells what is set, and changes nothing. With "on" or "off" this call only prepares it: a card in the chat shows the reply to the person, who switches it on or off or leaves it there. A reply always needs an end. Colleagues and others get a text each. Turning it off keeps the texts, unless the person asks to clear them. It changes no other setting of the mailbox.';

  /** Makes the one change, and looks whether it is there. Of the mailbox's settings nothing else is named. */
  const change = async (pass: string, asked: Partial<Setting>): Promise<string | undefined> => {
    try {
      await graph.request(pass, 'PATCH', '/me/mailboxSettings', { automaticRepliesSetting: asked });
    } catch (error) {
      if (error instanceof GraphError && REFUSED.includes(error.status ?? 0)) {
        throw new NotBegun('Microsoft did not take the change. Nothing was done.', reasonOf(error));
      }
      throw new ToolFailure('The change did not finish. It may or may not be made: look at the automatic replies in Outlook before trying again.', reasonOf(error));
    }
    // What Microsoft makes of it is not proven, so it is looked at.
    const isThere = await readSetting(graph, pass)
      .then((now) => isAsAsked(now, asked))
      .catch(() => false);
    return isThere ? undefined : 'Microsoft took the change, but does not show it as asked: look at the automatic replies in Outlook.';
  };

  return {
    kind: 'write',
    guarded: true,
    isCardOnly: true,
    name: 'cec_out_of_office',
    title: 'Email: out-of-office reply',
    description,
    onCard: description,
    input: {
      action: { type: 'string', enum: ACTIONS, description: 'What to do.' },
      start: { type: 'string', description: 'Only with "on": local time as YYYY-MM-DDTHH:MM, with no offset. One in the past means at once.' },
      end: { type: 'string', description: 'With "on" always: local time as YYYY-MM-DDTHH:MM, with no offset. After the start, and at most one year later.' },
      time_zone: TIME_INPUT.time_zone,
      text_for_colleagues: { type: 'string', maxLength: MAX_TEXT, description: 'With "on" always: the plain text that people in the firm get.' },
      others: { type: 'string', enum: Object.keys(OTHERS), description: 'Who outside the firm gets a reply. With "on" always: ask the person if it is not clear. With "off" only when the person asks to change it.' },
      text_for_others: { type: 'string', maxLength: MAX_TEXT, description: 'The plain text that those others get. Leave it out for nobody.' },
      clear_texts: { type: 'boolean', enum: [true], description: 'With "off" alone, and only when the person asks: true empties the saved text for colleagues and the one for others.' },
    },
    required: ['action'],
    problemWith({ action, ...others }, account) {
      const problem = problemWithMailbox(account);
      if (problem !== undefined) return problem;
      if (Object.keys(others).some((name) => ![...FOR_ON, ...FOR_OFF].includes(name))) return takesOnly(['alias', 'action', ...FOR_ON, 'clear_texts'], true);
      if (typeof action !== 'string' || !ACTIONS.includes(action)) return '"action" must be show, on or off.';
      if (action === 'off') return problemWithOff(others);
      if (action === 'on') return 'clear_texts' in others ? '"clear_texts" is only for switching it off.' : problemWithReply(others);
      return Object.keys(others).length > 0 ? 'Everything besides "action" is only for switching it on or off.' : undefined;
    },

    look({ action }) {
      if (action !== 'show') return undefined;
      return async (account, _args, personId) => {
        const pass = await graph.passFor(personId, account, PERMISSIONS, 'Nothing was read.');
        const { facts, texts } = describe(await readSetting(graph, pass));
        return {
          itemIds: [],
          text: `This is the out-of-office reply of "${account.alias}". Nothing was changed.`,
          microsoftText: [facts.map(([label, value]) => `${label}: ${value}`).join('\n'), ...texts.map(({ label, text }) => `${label}:\n${text || '(empty)'}`)].join('\n\n'),
        };
      };
    },

    async plan(account, args, personId) {
      const pass = await graph.passFor(personId, account, PERMISSIONS, 'Nothing was done.');
      const now = await readSetting(graph, pass);
      const { facts, texts } = describe(now);
      // Whatever is set now, so that a press after somebody changed it does nothing. Times count only where they have an effect.
      const { scheduledStartDateTime, scheduledEndDateTime, ...untimed } = now;
      const boundIds = [JSON.stringify(now.status === 'scheduled' ? { ...untimed, scheduledStartDateTime, scheduledEndDateTime } : untimed)];
      const mailbox = `the out-of-office reply of "${account.alias}"`;
      if (args.action === 'off') {
        const { clear_texts: clears, others: wish } = args as { clear_texts?: true; others?: Others };
        const isOff = now.status === 'disabled';
        // The texts that go are those that the card shows, and nobody but the person asks for either choice.
        const going = clears ? savedTexts(now) : [];
        const next = wish !== undefined && OTHERS[wish].audience !== now.externalAudience ? OTHERS[wish] : undefined;
        if (isOff && going.length === 0 && !next) return { refused: 'Out-of-office is off already.' };
        const whatStays = going.length > 0 ? 'the saved texts are emptied, and ' : savedTexts(now).length > 0 ? 'the texts stay saved in Outlook, and ' : '';
        const rest = `${whatStays}who outside gets a reply ${next ? `is now: ${next.shown}` : 'stays as it was'}.`;
        return {
          itemIds: [],
          summary: `${isOff ? 'change' : 'turn off'} ${mailbox}`,
          boundIds,
          shown: {
            action: `${isOff ? 'Change' : 'Turn off'} ${mailbox}`,
            facts: [...facts, ...(next ? [['Others who get a reply after this', next.shown] as const] : [])],
            texts: going.length > 0 ? going.map(({ who, text }) => ({ label: `Text for ${who}, will be emptied`, text })) : texts,
            fileChange: isOff ? 'officeChange' : 'officeOff',
          },
          cardTitle: isOff ? 'Change your saved out-of-office reply?' : 'Turn off your out-of-office reply?',
          async run() {
            const check = await change(pass, {
              // Also where it is off already.
              status: 'disabled',
              ...(next ? { externalAudience: next.audience } : {}),
              ...Object.fromEntries(going.map(({ name }) => [name, ''])),
            });
            const done = isOff ? `Microsoft saved the change to ${mailbox}. It stays off.` : `Microsoft saved that ${mailbox} is off.`;
            // Where Microsoft shows something else, nothing is said of the texts.
            return { itemIds: [], text: `${done} ${check ?? rest.charAt(0).toUpperCase() + rest.slice(1)}`, check };
          },
        };
      }
      const { start, end, time_zone: zone, text_for_colleagues: colleagues, others, text_for_others: forOthers } = args as unknown as Wanted;
      return {
        itemIds: [],
        summary: `turn on ${mailbox}`,
        boundIds,
        shown: {
          action: `Turn on ${mailbox}`,
          facts: [
            ['Start', `${dayAndTime(start)}, ${zone}`],
            ['End', `${dayAndTime(end)}, ${zone}`],
            ['Others who get a reply', OTHERS[others].shown],
            ['Set now', STATES.get(now.status) ?? ''],
          ],
          texts: [
            ...textsOf(colleagues, forOthers),
            // Without others their old text stays, so it is not named.
            ...savedTexts(now)
              .filter(({ who }) => who === 'colleagues' || forOthers !== undefined)
              .map(({ who, text }) => ({ label: `Saved now, will be replaced: text for ${who}`, text })),
          ],
          fileChange: 'officeOn',
        },
        cardTitle: 'Turn on this out-of-office reply?',
        async run() {
          const check = await change(pass, {
            status: 'scheduled',
            externalAudience: OTHERS[others].audience,
            scheduledStartDateTime: inUtc(start, zone),
            scheduledEndDateTime: inUtc(end, zone),
            internalReplyMessage: htmlOf(colleagues),
            // Without others their old text stays as it is, unused.
            ...(forOthers === undefined ? {} : { externalReplyMessage: htmlOf(forOthers) }),
          });
          return { itemIds: [], text: [`Microsoft saved ${mailbox}, from its start to its end.`, ...(check === undefined ? [] : [check])].join(' '), check };
        },
      };
    },
  };
}
