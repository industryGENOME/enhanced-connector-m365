import type { LinkedAccount } from '../accounts/store.js';
import { teamsHtml } from './mail-body.js';

/**
 * Checks on what Claude gives a tool. Each says what is wrong, or gives undefined, and never repeats any of the
 * text it was given.
 */

/** The most people one invite may go to. */
export const MAX_PEOPLE = 10;
/** The most rooms one event may ask for. */
export const MAX_ROOMS = 5;
/** Of the place of an event. Our own choice of number. */
export const MAX_PLACE = 255;
/** Of the line that goes along with a cancelling or an answer. Our own choice of number. */
const MAX_LINE = 1000;
/** The most people one email may go to, To, Cc and Bcc together. */
export const MAX_RECIPIENTS = 50;
export const MAX_TEXT = 20_000;
/** What the description of an email's text goes on with after "Plain text". */
export const OR_MARKUP = ', or simple markup with formatted true';
export const FORMATTED_INPUT = {
  formatted: {
    type: 'boolean',
    description:
      'True to send the text with formatting: **bold**, *italics*, # to ### at the start of a line for headings, lines that begin with - or 1. for lists, [words](https://address) for a link, and tables with | between the cells and a line of --- below the first row. Leave it out for an email without formatting. HTML is never accepted: it goes out as the words it is.',
  },
};
/** Of a Teams message as HTML, in UTF-8. */
const MAX_TEAMS_BYTES = 80_000;

const LETTERS = "[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+";
const LABEL = '[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?';
/**
 * One plain address in unaccented letters, with a dot in its domain. Quoted, accented and other rare forms
 * are refused as well.
 */
const ADDRESS = new RegExp(`^(?=.{1,254}$)(?=[^@]{1,64}@)${LETTERS}(?:\\.${LETTERS})*@${LABEL}(?:\\.${LABEL})+$`);
export const isAddress = (value: unknown) => typeof value === 'string' && ADDRESS.test(value);
/** Control characters, and the two Unicode line breaks that are not among them. */
const CONTROL = /[\p{Cc}\u2028\u2029]/u;

/** Says what a tool takes. With the approval box on there is no code. */
export function takesOnly(names: readonly string[], box: boolean): string {
  const all = box ? names : [...names, 'confirm_code'];
  return `This tool takes ${all.slice(0, -1).join(', ')} and ${all.at(-1)} only.`;
}

/** For a tool's description: how the person approves with the box on. `unanswered` is what happens without an answer. */
export const approvedInBox = (unanswered: string) =>
  `The person approves each one in a box or on a page that this connector shows; nothing is sent before that. ${unanswered}`;

/** The same on a copy with the card, for an app that cannot show it. */
export const SENT_ON_PAGE =
  "This call only prepares it: the answer has a link to a page of this connector, which you give the person. The person sees all of it there and presses Send or Don't send. Without an answer nothing is sent and nothing is saved.";

/** The same for a client that shows the approval card. */
export const APPROVED_ON_CARD =
  'This call only prepares it: a card in the chat shows it to the person, who sends it, saves it as a draft or discards it there.';
/** The same for what cannot be saved as a draft: an invite or a Teams message. */
export const SENT_ON_CARD = 'This call only prepares it: a card in the chat shows it to the person, who sends it or discards it there.';

/** `name` is what the tool calls the argument, `most` how many addresses it takes. */
export function problemWithAddresses(name: string, value: unknown, most = MAX_PEOPLE): string | undefined {
  if (!Array.isArray(value) || value.length < 1 || value.length > most) {
    return `"${name}" must be a list of 1 to ${most} addresses.`;
  }
  const wrong = value.findIndex((entry) => !isAddress(entry));
  if (wrong < 0) return undefined;
  return `Entry ${wrong + 1} of "${name}" is not one plain email address. Give the address alone, with no display name, space or line break.`;
}

/**
 * The people of an email: `to` where the tool takes it and then needs it, and `cc` and `bcc`, which may be left out
 * or empty. Nobody twice, whatever the letters.
 */
export function problemWithRecipients(lists: { to?: unknown; cc?: unknown; bcc?: unknown }, needsTo = false): string | undefined {
  const all: string[] = [];
  for (const [name, list] of Object.entries(lists)) {
    const isNone = list === undefined || (Array.isArray(list) && list.length === 0);
    if (isNone && !(name === 'to' && needsTo)) continue;
    const problem = problemWithAddresses(name, list, MAX_RECIPIENTS);
    if (problem !== undefined) return problem;
    all.push(...(list as string[]).map((address) => address.toLowerCase()));
  }
  if (all.length > MAX_RECIPIENTS) return `An email can go to at most ${MAX_RECIPIENTS} people, copies included.`;
  if (new Set(all).size < all.length) return 'Somebody is named twice. Give each address once.';
  return undefined;
}

/**
 * The people and rooms of an event, in groups with a limit each. Any list may be left out or empty. Nobody twice, in
 * whichever of them, whatever the letters.
 */
export function problemWithInvited(groups: readonly { most: number; what: string; lists: Record<string, unknown> }[]): string | undefined {
  const all: string[] = [];
  for (const { most, what, lists } of groups) {
    const before = all.length;
    for (const [name, list] of Object.entries(lists)) {
      if (list === undefined || (Array.isArray(list) && list.length === 0)) continue;
      const problem = problemWithAddresses(name, list, most);
      if (problem !== undefined) return problem;
      all.push(...(list as string[]).map((address) => address.toLowerCase()));
    }
    if (all.length - before > most) return `One call takes at most ${most} ${what}, optional ones included.`;
  }
  return new Set(all).size < all.length ? 'Somebody is named twice. Give each address once.' : undefined;
}

export function problemWithPlace(value: unknown): string | undefined {
  if (typeof value === 'string' && !CONTROL.test(value) && [...value].length <= MAX_PLACE) return undefined;
  return `The place must be one line of text of at most ${MAX_PLACE} characters.`;
}

/** The line that goes along with a cancelling or an answer. */
export const MESSAGE_INPUT = { type: 'string', maxLength: MAX_LINE, description: 'One line of text that goes along. Leave it out for none.' };

export function problemWithMessage(value: unknown): string | undefined {
  if (value === undefined || (typeof value === 'string' && !CONTROL.test(value) && [...value].length <= MAX_LINE)) return undefined;
  return `"message" must be one line of text of at most ${MAX_LINE.toLocaleString('en-US')} characters.`;
}

/** Text on one line, which may be empty. */
export const isOneLine = (value: unknown, most: number): value is string => typeof value === 'string' && !CONTROL.test(value) && [...value].length <= most;

/** An ID of something in a mailbox, in the characters Microsoft uses. No dot, so that it cannot lead to another address. */
const isMailboxId = (value: unknown) => typeof value === 'string' && /^[\w=+/-]{1,1000}$/.test(value);

export function problemWithEventId(value: unknown): string | undefined {
  return isMailboxId(value) ? undefined : '"event_id" must be an event ID or a series ID exactly as cec_list_events or cec_read_event gives it.';
}

export function problemWithFolderId(value: unknown): string | undefined {
  return isMailboxId(value) ? undefined : '"folder_id" must be a folder ID exactly as cec_list_mail_folders gives it.';
}

export function problemWithContactId(value: unknown): string | undefined {
  return isMailboxId(value) ? undefined : '"contact_id" must be a contact ID exactly as cec_find_contacts gives it.';
}

export function problemWithListId(value: unknown): string | undefined {
  return isMailboxId(value) ? undefined : '"list_id" must be a list ID exactly as cec_list_tasks gives it.';
}

export function problemWithTaskId(value: unknown): string | undefined {
  return isMailboxId(value) ? undefined : '"task_id" must be a task ID exactly as cec_list_tasks or cec_list_plans gives it.';
}

export function problemWithPlanId(value: unknown): string | undefined {
  return isMailboxId(value) ? undefined : '"plan_id" must be a plan ID exactly as cec_list_plans or cec_list_tasks gives it.';
}

/** Several emails by their IDs, each once. */
export function problemWithMessageIds(value: unknown): string | undefined {
  if (!Array.isArray(value) || value.length === 0) return '"message_ids" must be a list of message IDs.';
  const wrong = value.findIndex((id) => !isMailboxId(id));
  if (wrong >= 0) return `Entry ${wrong + 1} of "message_ids" is not a message ID exactly as cec_search_mail or cec_read_mail gives it.`;
  return new Set(value).size < value.length ? 'An email is named twice in "message_ids". Name each once.' : undefined;
}

export function problemWithMessageId(value: unknown): string | undefined {
  if (isMailboxId(value)) return undefined;
  return '"message_id" must be a message ID exactly as cec_search_mail or cec_read_mail gives it.';
}

/** A name that OneDrive takes, and that looks to a person like what it is. The rest of Microsoft's rules it checks itself. */
export const isFileName = (name: unknown): name is string =>
  typeof name === 'string' &&
  name.length >= 1 &&
  name.length <= 255 &&
  name === name.trim() &&
  !name.endsWith('.') &&
  name.isWellFormed() &&
  !/["*:<>?/\\|\p{Cc}\p{Zl}\p{Zp}\p{Bidi_Control}]/u.test(name);

export function problemWithSubject(value: unknown): string | undefined {
  if (typeof value === 'string' && !CONTROL.test(value)) return undefined;
  return 'The subject must be one line of text, with no line break or other control character.';
}

/** Spread, so that an emoji counts as one character, as it does in the schema's maxLength. */
const fits = (value: unknown): value is string => typeof value === 'string' && [...value].length <= MAX_TEXT;

/** `name` is what the tool calls the text. */
export function problemWithBody(value: unknown, name = 'The body'): string | undefined {
  if (fits(value)) return undefined;
  return `${name} must be plain text of at most ${MAX_TEXT.toLocaleString('en-US')} characters.`;
}

/** Both Teams tools are for work accounts only. */
export function problemWithTeamsAccount({ type }: LinkedAccount): string | undefined {
  return type === 'personal' ? 'Microsoft does not offer Teams messages for personal accounts.' : undefined;
}

/** What a team or channel is called, or its ID. `name` is what the tool calls the argument. */
export function problemWithName(name: string, value: unknown): string | undefined {
  if (typeof value === 'string' && value !== '' && !CONTROL.test(value)) return undefined;
  return `"${name}" must be the whole name or the ID, on one line.`;
}

/** The text of a Teams message, which cannot be empty. */
export function problemWithText(value: unknown): string | undefined {
  if (!fits(value) || value === '') return `"text" must be plain text of 1 to ${MAX_TEXT.toLocaleString('en-US')} characters.`;
  if (Buffer.byteLength(teamsHtml(value)) <= MAX_TEAMS_BYTES) return undefined;
  return '"text" is too long for Teams once it is prepared for sending. Make it shorter or send it in two parts.';
}
