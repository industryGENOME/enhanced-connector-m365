import { NotBegun, type WriteTool } from '../tools.js';
import {
  CONTACT_PERMISSIONS,
  describeContact,
  ENTRY_WORDS,
  findByAddress,
  isEmptyPlace,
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
import { reasonOf, type GraphClient } from './graph.js';
import { MAX_TEXT, problemWithBody, problemWithContactId, takesOnly } from './input.js';
import { NOTHING_CHANGES, type LeftAlone } from './own-event.js';

/** Only for a new contact: the names of one that is there are changed on the card alone. */
const NAMES = ['display_name', 'first_name', 'last_name'] as const;
/** What can also be added to one that is there, besides the note. */
const ADDED_LINES = ['company', 'job_title'] as const;
const LIST_NAMES = Object.keys(LISTS) as ListName[];
const PLACE_NAMES = Object.keys(PLACES) as (keyof typeof PLACES)[];
const ADDED = [...ADDED_LINES, ...LIST_NAMES, 'mobile_phone', ...PLACE_NAMES, 'note'];
const ALL = ['contact_id', ...NAMES, ...ADDED, 'make_second'];

type Wish = { contact_id?: string; make_second?: boolean; note?: string; mobile_phone?: string } & Partial<Record<(typeof NAMES | typeof ADDED_LINES)[number], string>> &
  Partial<Record<ListName, string[]>> &
  Partial<Record<keyof typeof PLACES, Record<string, string>>>;

function problemWithList(name: ListName, value: unknown): string | undefined {
  const most = LISTS[name][2];
  if (!Array.isArray(value) || value.length < 1 || value.length > most) return `"${name}" must be a list of 1 to ${most}.`;
  const wrong = value.findIndex((entry) => !isEntry(name, entry));
  if (wrong >= 0) return `Entry ${wrong + 1} of "${name}" is not ${ENTRY_WORDS[name]}.`;
  return new Set(value.map(markOf)).size < value.length ? `"${name}" has the same entry twice. Give each once.` : undefined;
}

/** A new contact, with what was given alone. */
function newFields(wish: Wish): Contact {
  const lines = [...NAMES, ...ADDED_LINES].flatMap((name) => (wish[name] === undefined ? [] : [[LINES[name][0], wish[name]]]));
  const name = wish.display_name ?? ([wish.first_name, wish.last_name].filter(Boolean).join(' ') || wish.company);
  return {
    displayName: name,
    ...Object.fromEntries(lines),
    ...(wish.mobile_phone === undefined ? {} : { [MOBILE[0]]: wish.mobile_phone }),
    ...Object.fromEntries(LIST_NAMES.flatMap((list) => (wish[list] ? [[LISTS[list][0], wish[list].map((entry) => toEntry(list, entry))]] : []))),
    ...Object.fromEntries(PLACE_NAMES.flatMap((place) => (wish[place] ? [[PLACES[place][0], partsOf(wish[place])]] : []))),
    ...(wish.note === undefined ? {} : { [NOTES]: wish.note }),
  };
}

const TOOL_FOR_THAT = 'The tool for changing it is cec_change_contact, where the person approves on a card.';
const inWords = (names: readonly string[]) => names.map((name) => `"${name}"`).join(', ');

/**
 * What is added to a contact as it is now. A field that holds something else, or of which Microsoft does not say that it is
 * empty, stops all of it: nothing here ever replaces or empties one.
 */
function addedFields(contact: Contact, wish: Wish): Contact | LeftAlone {
  const fields: Contact = {};
  const filled: string[] = [];
  const full: ListName[] = [];
  const addLine = (name: string, field: string, value: string | undefined, isSame: (there: string) => boolean) => {
    if (value === undefined) return;
    const there = lineOf(contact, field);
    if (there === '') fields[field] = value;
    else if (there === undefined || !isSame(there)) filled.push(name);
  };
  for (const name of ADDED_LINES) addLine(name, LINES[name][0], wish[name], (there) => there === wish[name]);
  for (const name of LIST_NAMES) {
    const given = wish[name];
    if (!given) continue;
    const there = listOf(contact, name);
    if (!there) {
      filled.push(name);
      continue;
    }
    const known = new Set(there.map(markOf));
    const more = given.filter((entry) => !known.has(markOf(entry)));
    if (more.length === 0) continue;
    // Whole, and those that are there just as Microsoft gave them, so that none drops out.
    if (there.length + more.length > LISTS[name][2]) full.push(name);
    else fields[LISTS[name][0]] = [...there, ...more.map((entry) => toEntry(name, entry))];
  }
  addLine('mobile_phone', MOBILE[0], wish.mobile_phone, (there) => markOf(there) === markOf(wish.mobile_phone));
  for (const name of PLACE_NAMES) {
    if (!wish[name]) continue;
    const [field] = PLACES[name];
    const there = placeOf(contact, field);
    const parts = partsOf(wish[name]);
    if (there && isEmptyPlace(there)) fields[field] = { ...there, ...parts };
    else if (!there || Object.entries(parts).some(([part, text]) => there[part] !== text)) filled.push(name);
  }
  if (wish.note !== undefined) {
    const there = lineOf(contact, NOTES);
    const isThere = there !== undefined && `\n${there.replace(/\r\n?/g, '\n').trimEnd()}`.endsWith(`\n${wish.note.replace(/\r\n?/g, '\n').trimEnd()}`);
    if (there === undefined) filled.push('note');
    else if (!isThere) fields[NOTES] = there === '' ? wish.note : `${there}\n${wish.note}`;
  }
  if (filled.length === 0 && full.length === 0) return fields;
  return {
    refused: [
      ...(filled.length > 0 ? [`On this contact ${inWords(filled)} holds something else already, or Microsoft does not say that it is empty, and this tool never replaces anything.`] : []),
      ...full.map((name) => `Outlook keeps at most ${LISTS[name][2]} in "${name}", and this would be more.`),
      TOOL_FOR_THAT,
    ].join(' '),
    reason: [
      ...(filled.length > 0 ? ['a field holds something already, or Microsoft does not say that it is empty'] : []),
      ...(full.length > 0 ? ['a list has no room for more'] : []),
    ].join('; '),
  };
}

const isLeftAlone = (found: Contact | LeftAlone): found is LeftAlone => 'refused' in found;

/**
 * cec_save_contact: direct, so it only ever makes a contact or adds to one. It exists only on a copy where the
 * contact tools are switched on: see `createApp`.
 */
export function saveContactTool(graph: GraphClient): WriteTool {
  const line = (what: string) => ({ type: 'string', maxLength: MAX_LINE, description: what });
  const list = (name: ListName, what: string) => ({ type: 'array', items: { type: 'string' }, minItems: 1, maxItems: LISTS[name][2], description: what });
  return {
    kind: 'write',
    guarded: false,
    name: 'cec_save_contact',
    title: 'Contacts: save',
    description:
      'Saves a new contact, or adds something to one that is there. It is done at once, in the contacts of a linked work account. With "contact_id" it adds to that contact: a further address or number, a company, title or postal address where there is none, or a note at the end of the note that is there. Without it a new one is made, which needs a name or a company; one with the same email address is named first. It never replaces or empties anything and deletes nothing: for that cec_change_contact asks the person on a card.',
    input: {
      contact_id: { type: 'string', description: 'Only to add to a contact: its ID, exactly as cec_find_contacts gives it.' },
      display_name: line('Only for a new contact: the whole name, where it is not the first and last name.'),
      first_name: line('Only for a new contact.'),
      last_name: line('Only for a new contact.'),
      company: line('The company.'),
      job_title: line('The job title.'),
      emails: list('emails', 'Email addresses to add, each plain, with no display name.'),
      business_phones: list('business_phones', 'Business numbers to add.'),
      home_phones: list('home_phones', 'Home numbers to add.'),
      mobile_phone: { type: 'string', description: 'The mobile number.' },
      business_address: placeInput('The postal address of the business.'),
      home_address: placeInput('The postal address of the home.'),
      other_address: placeInput('Another postal address.'),
      note: { type: 'string', maxLength: MAX_TEXT, description: 'Plain text. It goes at the end of the notes that are there.' },
      make_second: { type: 'boolean', enum: [true], description: 'Only after this tool named a contact with the same address, and the person wants a second one all the same.' },
    },
    problemWith(args, account) {
      const problem = problemWithContacts(account);
      if (problem !== undefined) return problem;
      if (Object.keys(args).some((name) => !ALL.includes(name))) return takesOnly(['alias', ...ALL], true);
      const { contact_id: id, note, mobile_phone: mobile, make_second: second } = args;
      const has = (name: string) => args[name] !== undefined;
      if (second !== undefined && second !== true) return '"make_second" must be true, or left out.';
      if (id === undefined) {
        if (![...NAMES, 'company'].some(has)) return 'A new contact needs a name or a company.';
      } else {
        const wrong = problemWithContactId(id);
        if (wrong !== undefined) return wrong;
        if (NAMES.some(has)) return `The name of a contact that is there is not changed by this tool. ${TOOL_FOR_THAT}`;
        if (second !== undefined) return '"make_second" is only for a new contact.';
        if (!ADDED.some(has)) return 'Give what is to be added.';
      }
      for (const name of [...NAMES, ...ADDED_LINES]) {
        const wrong = has(name) ? problemWithLine(name, args[name], false) : undefined;
        if (wrong !== undefined) return wrong;
      }
      for (const name of LIST_NAMES) {
        const wrong = has(name) ? problemWithList(name, args[name]) : undefined;
        if (wrong !== undefined) return wrong;
      }
      for (const name of PLACE_NAMES) {
        const wrong = has(name) ? problemWithParts(name, args[name], false) : undefined;
        if (wrong !== undefined) return wrong;
      }
      if (mobile !== undefined) {
        const wrong = problemWithMobile(mobile, false);
        if (wrong !== undefined) return wrong;
      }
      if (note === undefined) return undefined;
      return typeof note === 'string' && note.trim() === '' ? '"note" must not be empty.' : problemWithBody(note, '"note"');
    },

    async plan(account, args, personId) {
      const wish = args as Wish;
      const pass = await graph.passFor(personId, account, CONTACT_PERMISSIONS, 'Nothing was done.');
      const id = wish.contact_id;
      if (id === undefined) {
        if (wish.emails && !wish.make_second) {
          const there = await findByAddress(graph, pass, wish.emails).catch((error: unknown) => {
            throw new NotBegun('Microsoft did not say whether there is a contact with this address already. Nothing was done.', reasonOf(error));
          });
          if (there.length > 0) {
            return {
              refused: 'There is a contact with the same email address already. Add to that one with its "contact_id", or set "make_second" to true if the person wants a second one.',
              microsoftText: there.slice(0, 5).map((contact, index) => describeContact(contact, index + 1, 500)).join('\n\n'),
            };
          }
        }
        return {
          itemIds: [],
          summary: `make 1 contact in "${account.alias}"`,
          async run() {
            const { id: made, check } = await sendContact(graph, pass, newFields(wish));
            return {
              itemIds: made === undefined ? [] : [made],
              text: check ?? `The contact is in the contacts of "${account.alias}".`,
              ...(made === undefined ? {} : { microsoftText: `Contact ID: ${made}` }),
            };
          },
        };
      }
      const look = async () => {
        const contact = await readContact(graph, pass, account, id);
        return { contact, fields: isLeftAlone(contact) ? contact : addedFields(contact, wish) };
      };
      const { fields: first } = await look();
      if (isLeftAlone(first)) return first;
      if (Object.keys(first).length === 0) return NOTHING_CHANGES;
      return {
        itemIds: [id],
        summary: `add to 1 contact in "${account.alias}"`,
        async run() {
          // Again, right before the change, as nobody approves this: a field may be filled by now.
          const { contact, fields } = await look();
          if (isLeftAlone(fields)) throw new NotBegun(`${String(fields.refused)} Nothing was done.`, String(fields.reason));
          if (Object.keys(fields).length === 0) throw new NotBegun(`${NOTHING_CHANGES.refused} Nothing was done.`, 'the contact has it by now');
          const { check } = await sendContact(graph, pass, fields, contact as Contact);
          return { itemIds: [id], text: check ?? `It is added to the contact in "${account.alias}". Nothing that was there was replaced.` };
        },
      };
    },
  };
}
