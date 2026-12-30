import type { LinkedAccount } from '../accounts/store.js';
import { quoted } from '../guardrails/shown.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { NotBegun, ToolFailure } from '../tools.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { isAddress, isOneLine } from './input.js';
import { listMessages, personOf } from './mail.js';
import { REFUSED, type LeftAlone } from './own-event.js';

/** GP-10. */
export const CONTACT_PERMISSIONS = ['Contacts.ReadWrite'];

/** The most contacts one call goes through (TODOS.md, Contacts). */
const MOST_CONTACTS = 2000;
/** How many Microsoft gives on one page is not proven, so more pages are taken where they are smaller than asked for. */
const PAGE_SIZE = 200;
const MOST_PAGES = 40;
/** Of one field of one line, and of a number. Our own choice of number. */
export const MAX_LINE = 255;
const MAX_PHONE = 100;

/** The fields of one line, by the name of the argument: what Microsoft calls each, and what the person reads. */
export const LINES = {
  display_name: ['displayName', 'Name'],
  first_name: ['givenName', 'First name'],
  middle_name: ['middleName', 'Middle name'],
  last_name: ['surname', 'Last name'],
  nickname: ['nickName', 'Nickname'],
  company: ['companyName', 'Company'],
  department: ['department', 'Department'],
  job_title: ['jobTitle', 'Job title'],
  office: ['officeLocation', 'Office'],
  profession: ['profession', 'Profession'],
  manager: ['manager', 'Manager'],
  assistant: ['assistantName', 'Assistant'],
  spouse: ['spouseName', 'Spouse'],
  web_page: ['businessHomePage', 'Web page'],
} as const;
export const MOBILE = ['mobilePhone', 'Mobile phone'] as const;
export const NOTES = 'personalNotes';

/** The lists. How many Outlook keeps in each is assumed, not seen. */
export const LISTS = {
  emails: ['emailAddresses', 'Email addresses', 3],
  business_phones: ['businessPhones', 'Business phones', 2],
  home_phones: ['homePhones', 'Home phones', 2],
} as const;
export type ListName = keyof typeof LISTS;

export const PLACES = {
  business_address: ['businessAddress', 'Business address'],
  home_address: ['homeAddress', 'Home address'],
  other_address: ['otherAddress', 'Other address'],
} as const;
export const PARTS = {
  street: ['street', 'street'],
  city: ['city', 'city'],
  state: ['state', 'state'],
  // Not "postal_code": with the box on nothing that Claude is told of a tool speaks of a code (T-H11).
  zip: ['postalCode', 'postal code'],
  country: ['countryOrRegion', 'country'],
} as const;

const FIELDS: readonly string[] = [...[...Object.values(LINES), MOBILE, ...Object.values(LISTS), ...Object.values(PLACES)].map(([field]) => field), NOTES];
const SELECT = `$select=id,${FIELDS.join(',')}`;

export type Contact = Record<string, unknown>;

// What Microsoft says of a field. Undefined where it does not say it, or not in a form that is known.

export const lineOf = (contact: Contact, field: string): string | undefined => {
  const value = contact[field];
  return value === null ? '' : typeof value === 'string' ? value : undefined;
};
export const listOf = (contact: Contact, name: ListName): unknown[] | undefined => {
  const value = contact[LISTS[name][0]];
  return value === null ? [] : Array.isArray(value) ? (value as unknown[]) : undefined;
};
export const placeOf = (contact: Contact, field: string): Contact | undefined => {
  const value = contact[field];
  return value === null ? {} : typeof value === 'object' && !Array.isArray(value) ? (value as Contact) : undefined;
};

const plain = (value: unknown) => (typeof value === 'string' ? value : value === null || value === undefined ? '' : JSON.stringify(value)).replace(/\r\n?/g, '\n').trim();
export const isEmptyPlace = (place: Contact) => Object.values(place).every((part) => (part ?? '') === '');

/** An address or number that was given, as an entry of that list. */
export const toEntry = (name: ListName, value: string) => (name === 'emails' ? { address: value } : value);

/** By what an address or a number is known, whatever its letters, spaces and brackets. */
export function markOf(entry: unknown): string {
  if (typeof entry === 'string') return isAddress(entry) ? entry.toLowerCase() : entry.replace(/[^\d+]/g, '') || entry;
  const { address } = (entry ?? {}) as { address?: unknown };
  return typeof address === 'string' ? address.trim().toLowerCase() : '';
}

/** An address with its name, or a number. From Microsoft, so only ever shown wrapped or `quoted`. */
export const entryShown = (entry: unknown): string => (typeof entry === 'string' ? onOneLine(entry) : (personOf({ emailAddress: entry }) ?? '(empty)'));

/** Part by part, so that nothing in one can pass for another. */
export const placeShown = (place: Contact): string =>
  Object.values(PARTS)
    .flatMap(([field, label]) => (plain(place[field]) ? [`${label} ${quoted(plain(place[field]))}`] : []))
    .join(', ');

export const contactIdOf = ({ id }: Contact): string => {
  if (typeof id !== 'string' || !id) throw new GraphError('Microsoft Graph gave a contact without an ID');
  return id;
};
export const contactNameOf = (contact: Contact) => onOneLine(lineOf(contact, 'displayName') ?? '').trim() || '(no name)';

const cut = (text: string, most: number) => {
  const all = [...text];
  return all.length > most ? `${all.slice(0, most).join('')} (cut)` : text;
};

/** A contact for Claude, always wrapped. */
export function describeContact(contact: Contact, number: number, mostNotes: number): string {
  const name = contactNameOf(contact);
  const line = (label: string, value: string) => (value ? [`${label}: ${cut(onOneLine(value), 1000)}`] : []);
  const notes = plain(contact[NOTES]);
  return [
    `${number}. ${cut(name, 1000)}`,
    // The parts of a name only where the name itself has them not.
    ...Object.values(LINES).flatMap(([field, label]) => {
      const value = plain(contact[field]);
      return field === 'displayName' || (['givenName', 'middleName', 'surname'].includes(field) && name.includes(value)) ? [] : line(label, value);
    }),
    ...(Object.keys(LISTS) as ListName[]).flatMap((list) => line(LISTS[list][1], (listOf(contact, list) ?? []).map(entryShown).join(', '))),
    ...line(MOBILE[1], plain(contact[MOBILE[0]])),
    ...Object.values(PLACES).flatMap(([field, label]) => line(label, placeShown(placeOf(contact, field) ?? {}))),
    // Set in, so that no line of it can pass for another contact.
    ...(notes ? [`Notes: ${cut(notes, mostNotes).replace(/[\n\v\f\u0085\u2028\u2029]/g, '\n  ')}`] : []),
    `Contact ID: ${onOneLine(contactIdOf(contact))}`,
  ].join('\n');
}

export function problemWithContacts({ type }: LinkedAccount): string | undefined {
  return type === 'personal' ? 'The contact tools are for work accounts only.' : undefined;
}

// What is wrong with an argument, never repeating it.

export function problemWithLine(name: string, value: unknown, canBeEmpty: boolean): string | undefined {
  if (isOneLine(value, MAX_LINE) && (value.trim() !== '' || (canBeEmpty && value === ''))) return undefined;
  return `"${name}" must be one line of text of at most ${MAX_LINE} characters${canBeEmpty ? ', or empty to empty the field' : ', and not empty'}.`;
}

const isPhone = (value: unknown) => isOneLine(value, MAX_PHONE) && /\d/.test(value);

export function problemWithMobile(value: unknown, canBeEmpty: boolean): string | undefined {
  return isPhone(value) || (canBeEmpty && value === '') ? undefined : `"mobile_phone" must be one phone number${canBeEmpty ? ', or empty to empty the field' : ''}.`;
}

/** Whether this can be put in that list. */
export const isEntry = (name: ListName, value: unknown): value is string => (name === 'emails' ? isAddress(value) : isPhone(value));
export const ENTRY_WORDS = { emails: 'one plain email address', business_phones: 'one phone number', home_phones: 'one phone number' };

export function problemWithParts(name: string, value: unknown, canBeEmpty: boolean): string | undefined {
  const parts = typeof value === 'object' && value !== null && !Array.isArray(value) ? Object.entries(value) : [];
  const isRight = ([part, text]: [string, unknown]) => Object.hasOwn(PARTS, part) && problemWithLine(part, text, canBeEmpty) === undefined;
  if (parts.length > 0 && parts.every(isRight)) return undefined;
  return `"${name}" must have one or more of ${Object.keys(PARTS).join(', ')}, each one line of text${canBeEmpty ? ', or empty to empty that part' : ', and not empty'}.`;
}

/** The parts as Microsoft calls them. An empty one is taken away. */
export const partsOf = (given: Record<string, string>): Contact =>
  Object.fromEntries(Object.entries(given).map(([part, text]) => [PARTS[part as keyof typeof PARTS][0], text === '' ? null : text]));

export const placeInput = (what: string) => ({
  type: 'object',
  properties: Object.fromEntries(Object.keys(PARTS).map((part) => [part, { type: 'string', maxLength: MAX_LINE }])),
  additionalProperties: false,
  description: what,
});

/** The contacts of the main folder, up to 2,000. `isCut` says that there are more. */
export async function listContacts(graph: GraphClient, pass: string): Promise<{ contacts: Contact[]; isCut: boolean }> {
  const { messages, isCut } = await listMessages(graph, pass, `/me/contacts?${SELECT}&$top=${PAGE_SIZE}`, {
    what: 'contacts',
    isEnough: (soFar) => soFar.length > MOST_CONTACTS,
    maxPages: MOST_PAGES,
  });
  return { contacts: messages.slice(0, MOST_CONTACTS), isCut: isCut || messages.length > MOST_CONTACTS };
}

/** Those that have one of these addresses already. Where there are too many to go through, Microsoft looks for each address. */
export async function findByAddress(graph: GraphClient, pass: string, addresses: readonly string[]): Promise<Contact[]> {
  const wanted = new Set(addresses.map(markOf));
  const { contacts, isCut } = await listContacts(graph, pass);
  const found = contacts.filter((contact) => (listOf(contact, 'emails') ?? []).some((entry) => wanted.has(markOf(entry))));
  if (!isCut || found.length > 0) return found;
  for (const address of addresses) {
    const filter = encodeURIComponent(`emailAddresses/any(a:a/address eq '${address.replaceAll("'", "''")}')`);
    const { messages } = await listMessages(graph, pass, `/me/contacts?$filter=${filter}&${SELECT}`, { what: 'contacts', isEnough: () => true });
    if (messages.length > 0) return messages;
  }
  return [];
}

const contactPath = (id: string) => `/me/contacts/${encodeURIComponent(id)}`;

/** The contact as it is now, or that there is none. */
export async function readContact(graph: GraphClient, pass: string, { alias }: LinkedAccount, id: string): Promise<Contact | LeftAlone> {
  try {
    const contact = (await (await graph.request(pass, 'GET', `${contactPath(id)}?${SELECT}`)).json()) as Contact;
    contactIdOf(contact);
    // Without it nobody could tell that Microsoft puts another name in its place: see `sendContact`.
    if (lineOf(contact, 'displayName') === undefined) throw new GraphError('Microsoft Graph did not say what a contact is called');
    return contact;
  } catch (error) {
    if (error instanceof GraphError && error.status === 404) return { refused: `There is no contact with this ID in "${alias}".`, reason: 'there is no such contact' };
    throw new NotBegun('Microsoft did not give the contact. Nothing was done.', reasonOf(error));
  }
}

/** All that a tool here knows of a contact, for the check at the press. */
export const boundPartsOf = (contact: Contact): string[] => [JSON.stringify(FIELDS.map((field) => contact[field] ?? null))];

/** Whether Microsoft gives a field as it was sent. */
function isAsSent(given: unknown, sent: unknown): boolean {
  if (Array.isArray(sent)) {
    const there = Array.isArray(given) ? (given as unknown[]) : [];
    const nameIn = (entry: unknown) => plain((entry as { name?: unknown } | null)?.name);
    // An address that was sent without a name may get one from Microsoft.
    const isSame = (one: unknown, other: unknown) => markOf(one) === markOf(other) && (nameIn(other) === '' || nameIn(one) === nameIn(other));
    return there.length === sent.length && sent.every((entry) => there.some((each) => isSame(each, entry)));
  }
  if (typeof sent === 'object' && sent !== null) return Object.entries(sent).every(([part, value]) => plain((given as Contact | null | undefined)?.[part]) === plain(value));
  return given !== undefined && plain(given) === plain(sent);
}

/**
 * Makes a contact of these fields, or changes them in `old` and nothing else. That Microsoft keeps lists and addresses just
 * as they are sent is not proven, so its answer is looked at: `check` says where it shows something else.
 */
export async function sendContact(graph: GraphClient, pass: string, fields: Contact, old?: Contact): Promise<{ id?: string; check?: string }> {
  // Microsoft can make another name of the new fields, unless the name goes along with every change.
  const name = old && lineOf(old, 'displayName');
  const sent = { ...(name ? { displayName: name } : {}), ...fields };
  let answer: Response;
  try {
    if (old) {
      const version = old['@odata.etag'];
      answer = await graph.request(pass, 'PATCH', contactPath(contactIdOf(old)), sent, undefined, undefined, typeof version === 'string' && version ? version : undefined);
    } else {
      answer = await graph.request(pass, 'POST', '/me/contacts', sent);
    }
  } catch (error) {
    const status = error instanceof GraphError ? error.status : undefined;
    if (status === 412) throw new NotBegun('The contact was changed in the meantime. Nothing was done.', reasonOf(error));
    if (status === 429 || REFUSED.includes(status ?? 0)) throw new NotBegun(`Microsoft did not take the ${old ? 'change' : 'contact'}. Nothing was done.`, reasonOf(error));
    throw new ToolFailure(`Saving the contact did not finish. It may or may not be ${old ? 'changed' : 'there'}: look at the contacts in Outlook before trying again.`, reasonOf(error));
  }
  const given = (await answer.json().catch(() => ({}))) as Contact;
  const isRight = Object.entries(sent).every(([field, value]) => isAsSent(given[field], value));
  return {
    id: typeof given.id === 'string' && given.id ? given.id : undefined,
    check: isRight ? undefined : 'Microsoft took it, but does not show it as asked: look at the contact in Outlook.',
  };
}
