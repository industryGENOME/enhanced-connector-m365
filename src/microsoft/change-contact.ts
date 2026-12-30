import { quoted, type LabelledText } from '../guardrails/shown.js';
import type { Refusal, WriteTool } from '../tools.js';
import {
  boundPartsOf,
  CONTACT_PERMISSIONS,
  contactNameOf,
  ENTRY_WORDS,
  entryShown,
  isEntry,
  lineOf,
  LINES,
  LISTS,
  listOf,
  markOf,
  MAX_LINE,
  MOBILE,
  NOTES,
  partsOf,
  placeInput,
  placeOf,
  PLACES,
  placeShown,
  problemWithContacts,
  problemWithLine,
  problemWithMobile,
  problemWithParts,
  readContact,
  sendContact,
  toEntry,
  type Contact,
  type ListName,
} from './contacts.js';
import type { GraphClient } from './graph.js';
import { isOneLine, MAX_TEXT, problemWithBody, problemWithContactId, takesOnly } from './input.js';
import { NOTHING_CHANGES } from './own-event.js';

const LINE_NAMES = Object.keys(LINES) as (keyof typeof LINES)[];
const LIST_NAMES = Object.keys(LISTS) as ListName[];
const PLACE_NAMES = Object.keys(PLACES) as (keyof typeof PLACES)[];
const CHANGED = [...LINE_NAMES, ...LIST_NAMES, 'mobile_phone', ...PLACE_NAMES, 'notes'];
/** Of an address or number to look for, which can be one that Microsoft gives in a form of its own. */
const MAX_OLD = 500;
/** The most changes in one list: each of the old ones, and as many new ones. */
const MAX_CHANGES = 6;

/** One change in a list: without `old` it is added, and without `new` it is taken out. */
interface Swap {
  old?: string;
  new?: string;
}
type Wish = { contact_id: string; mobile_phone?: string; notes?: string } & Partial<Record<keyof typeof LINES, string>> &
  Partial<Record<ListName, Swap[]>> &
  Partial<Record<keyof typeof PLACES, Record<string, string>>>;

function problemWithSwaps(name: ListName, value: unknown): string | undefined {
  if (!Array.isArray(value) || value.length < 1 || value.length > MAX_CHANGES) return `"${name}" must be a list of 1 to ${MAX_CHANGES} changes, each with "old", "new" or both.`;
  const wrong = value.findIndex((entry: unknown) => {
    if (typeof entry !== 'object' || entry === null) return true;
    const { old, new: next, ...others } = entry as Record<string, unknown>;
    if (Object.keys(others).length > 0 || (old === undefined && next === undefined)) return true;
    return (old !== undefined && !(isOneLine(old, MAX_OLD) && old.trim() !== '')) || (next !== undefined && !isEntry(name, next));
  });
  return wrong < 0 ? undefined : `Entry ${wrong + 1} of "${name}" must have "old", "new" or both, and "new" must be ${ENTRY_WORDS[name]}.`;
}

/** An address keeps its name, unless that is made of the old address. */
function replaced(entry: unknown, next: string): unknown {
  if (typeof entry !== 'object' || entry === null) return next;
  const { name, address } = entry as { name?: unknown; address?: unknown };
  const isOld = typeof name === 'string' && typeof address === 'string' && address !== '' && name.toLowerCase().includes(address.toLowerCase());
  return { ...entry, ...(isOld ? { name: next } : {}), address: next };
}

/** The whole list with the changes in it, and the rest as Microsoft gave it, or why not. */
function swapped(name: ListName, there: readonly unknown[], swaps: readonly Swap[]): unknown[] | Refusal {
  const list = [...there];
  // As an entry of its list, because an address can be in a form that does not look like one.
  const placeIn = (value: string, except = -1) => list.findIndex((entry, place) => place !== except && markOf(entry) === markOf(toEntry(name, value)));
  for (const [index, { old, new: next }] of swaps.entries()) {
    const at = old === undefined ? -1 : placeIn(old);
    if (old !== undefined && at < 0) return { refused: `Entry ${index + 1} of "${name}" has an "old" that is not on the contact.` };
    if (next !== undefined && placeIn(next, at) >= 0) {
      return { refused: `Entry ${index + 1} of "${name}" has a "new" that is there already.` };
    }
    if (next === undefined) list.splice(at, 1);
    else if (at < 0) list.push(toEntry(name, next));
    else list[at] = replaced(list[at], next);
  }
  const most = LISTS[name][2];
  return list.length > Math.max(most, there.length) ? { refused: `Outlook keeps at most ${most} in "${name}", and this would be more.` } : list;
}

interface Worked {
  fields: Contact;
  /** Old and new of each field, for the card. */
  facts: [label: string, value: string][];
  texts: LabelledText[];
}

/** What changes, as Microsoft takes it and as the card shows it. */
function workOut(contact: Contact, wish: Wish): Worked | Refusal {
  const fields: Contact = {};
  const facts: Worked['facts'] = [];
  const texts: LabelledText[] = [];
  const unknown: string[] = [];
  const note = (label: string, before: string, after: string) => facts.push([`${label} before`, before || 'none'], [`${label} after`, after || 'none']);
  const changeLine = (name: string, [field, label]: readonly [string, string], next: string | undefined) => {
    if (next === undefined) return;
    const there = lineOf(contact, field);
    if (there === undefined) unknown.push(name);
    else if (there !== next) {
      fields[field] = next === '' ? null : next;
      note(label, there && quoted(there), next && quoted(next));
    }
  };
  for (const name of LINE_NAMES) changeLine(name, LINES[name], wish[name]);
  for (const name of LIST_NAMES) {
    const swaps = wish[name];
    if (!swaps) continue;
    const [field, label] = LISTS[name];
    const there = listOf(contact, name);
    if (!there) {
      unknown.push(name);
      continue;
    }
    const after = swapped(name, there, swaps);
    if ('refused' in after) return after;
    if (JSON.stringify(after) === JSON.stringify(there)) continue;
    fields[field] = after;
    const shown = (list: readonly unknown[]) => list.map((entry) => quoted(entryShown(entry))).join(', ');
    note(label, shown(there), shown(after));
  }
  changeLine('mobile_phone', MOBILE, wish.mobile_phone);
  for (const name of PLACE_NAMES) {
    if (!wish[name]) continue;
    const [field, label] = PLACES[name];
    const there = placeOf(contact, field);
    if (!there) {
      unknown.push(name);
      continue;
    }
    const after = { ...there, ...partsOf(wish[name]) };
    if (placeShown(after) === placeShown(there)) continue;
    fields[field] = after;
    note(label, placeShown(there), placeShown(after));
  }
  if (wish.notes !== undefined) {
    const there = lineOf(contact, NOTES);
    if (there === undefined) unknown.push('notes');
    else if (there !== wish.notes) {
      fields[NOTES] = wish.notes === '' ? null : wish.notes;
      texts.push({ label: 'Notes before', text: there }, { label: 'Notes after', text: wish.notes });
    }
  }
  if (unknown.length > 0) return { refused: `Microsoft does not say what is in ${unknown.map((name) => `"${name}"`).join(', ')} now, so the card could not show it.` };
  return { fields, facts, texts };
}

/**
 * cec_change_contact, by the card or the approval page alone. It exists only on a copy where the contact tools are switched on: see
 * `createApp`. The runner works it out again at the press and compares, so a contact that differs is left alone.
 */
export function changeContactTool(graph: GraphClient): WriteTool {
  const description =
    'Changes a saved contact: it replaces or empties fields that hold something. This call only prepares it: a card in the chat shows old and new of each field to the person, who changes it or leaves it there. Give only what is to change; an empty text empties a field. In the lists of addresses and numbers each entry names the old one, the new one or both, and the others stay. The name under which a contact is listed changes only with "display_name". Birthdays, categories and pictures cannot be changed. To add a company, job title, address, number or note where nothing is replaced use cec_save_contact, which needs no card; any other empty field is filled with this tool. It never deletes a contact.';
  const line = (what: string) => ({ type: 'string', maxLength: MAX_LINE, description: what });
  const swaps = (what: string) => ({
    type: 'array',
    minItems: 1,
    maxItems: MAX_CHANGES,
    items: { type: 'object', properties: { old: { type: 'string' }, new: { type: 'string' } }, additionalProperties: false },
    description: `${what} "old" with "new" replaces one, "old" alone takes it out, and "new" alone adds one.`,
  });
  const place = (what: string) => placeInput(`${what} A part that is left out stays as it is.`);
  return {
    kind: 'write',
    guarded: true,
    isCardOnly: true,
    name: 'cec_change_contact',
    title: 'Contacts: change',
    description,
    onCard: description,
    input: {
      contact_id: { type: 'string', description: 'The ID of the contact, exactly as cec_find_contacts gives it.' },
      ...Object.fromEntries(LINE_NAMES.map((name) => [name, line(name === 'display_name' ? 'The whole name, under which the contact is listed.' : `${LINES[name][1]}.`)])),
      emails: swaps('Changes to the email addresses.'),
      business_phones: swaps('Changes to the business numbers.'),
      home_phones: swaps('Changes to the home numbers.'),
      mobile_phone: { type: 'string', description: 'The mobile number.' },
      business_address: place('The postal address of the business.'),
      home_address: place('The postal address of the home.'),
      other_address: place('Another postal address.'),
      notes: { type: 'string', maxLength: MAX_TEXT, description: 'Plain text that takes the place of all of the notes. To add to them use cec_save_contact.' },
    },
    required: ['contact_id'],
    problemWith({ contact_id: id, ...args }, account) {
      const problem = problemWithContacts(account);
      if (problem !== undefined) return problem;
      if (Object.keys(args).some((name) => !CHANGED.includes(name))) return takesOnly(['alias', 'contact_id', ...CHANGED], true);
      const has = (name: string) => args[name] !== undefined;
      const wrongs = [
        problemWithContactId(id),
        ...LINE_NAMES.map((name) => (has(name) ? problemWithLine(name, args[name], true) : undefined)),
        ...LIST_NAMES.map((name) => (has(name) ? problemWithSwaps(name, args[name]) : undefined)),
        has('mobile_phone') ? problemWithMobile(args.mobile_phone, true) : undefined,
        ...PLACE_NAMES.map((name) => (has(name) ? problemWithParts(name, args[name], true) : undefined)),
        has('notes') ? problemWithBody(args.notes, '"notes"') : undefined,
      ];
      return wrongs.find((wrong) => wrong !== undefined) ?? (CHANGED.some(has) ? undefined : 'Give what is to change.');
    },

    async plan(account, args, personId) {
      const wish = args as unknown as Wish;
      const pass = await graph.passFor(personId, account, CONTACT_PERMISSIONS, 'Nothing was done.');
      const contact = await readContact(graph, pass, account, wish.contact_id);
      if ('refused' in contact) return contact as unknown as Refusal;
      const worked = workOut(contact, wish);
      if ('refused' in worked) return worked;
      const { fields, facts, texts } = worked;
      if (Object.keys(fields).length === 0) return NOTHING_CHANGES;
      return {
        itemIds: [wish.contact_id],
        summary: `change 1 contact in "${account.alias}"`,
        // All of it, also what the card does not show: whatever else changed since then stops it too.
        boundIds: boundPartsOf(contact),
        shown: {
          action: `Change 1 contact in "${account.alias}"`,
          facts: [['Contact', quoted(contactNameOf(contact))], ...facts],
          texts,
          fileChange: 'changeContact',
        },
        cardTitle: 'Change this contact?',
        async run() {
          const { check } = await sendContact(graph, pass, fields, contact);
          return { itemIds: [wish.contact_id], text: [`Microsoft saved the change of the contact in "${account.alias}".`, ...(check === undefined ? [] : [check])].join(' '), check };
        },
      };
    },
  };
}
