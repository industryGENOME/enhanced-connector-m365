import { ToolFailure, type ReadTool } from '../tools.js';
import { CONTACT_PERMISSIONS, contactIdOf, contactNameOf, describeContact, lineOf, listContacts, listOf, markOf, problemWithContacts, type Contact } from './contacts.js';
import { reasonOf, type GraphClient } from './graph.js';
import { takesOnly } from './input.js';
import { MAX_COUNT, MOST_TEXT, problemWithCount } from './teams.js';

const USUAL_COUNT = 20;
/** Our own choice of number: it is that of the email search. */
export const MAX_WORDS = 500;

/** Without accents and capitals, so that "muller" finds "Müller". */
export const fold = (text: string) => text.normalize('NFKD').replace(/\p{M}/gu, '').toLowerCase();
/** What has no letter or number in it is no word to look for. */
export const wordsIn = (text: string) => fold(text).split(/\s+/).filter((word) => /[\p{L}\p{N}]/u.test(word));

/** All that is searched of a contact: its names, company and addresses, and never its notes. */
const searched = (contact: Contact) =>
  fold(
    [
      ...['displayName', 'givenName', 'middleName', 'surname', 'nickName', 'companyName'].map((field) => lineOf(contact, field) ?? ''),
      ...(listOf(contact, 'emails') ?? []).map(markOf),
    ].join('\n'),
  );

/** cec_find_contacts. It exists only on a copy where the contact tools are switched on: see `createApp`. */
export function findContactsTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_find_contacts',
    title: 'Contacts: find',
    description:
      'Finds saved contacts of one linked work account by name, company or email address. It gives the company, title, addresses, numbers and notes of each, and the contact ID for cec_save_contact and cec_change_contact. It looks in the main contacts folder alone, and at 2,000 contacts at most. For people in the firm\'s directory it is the wrong tool. Changes nothing.',
    input: {
      words: { type: 'string', maxLength: MAX_WORDS, description: 'Words, or parts of words, that must all be in the name, company or addresses of a contact.' },
      count: { type: 'integer', minimum: 1, maximum: MAX_COUNT, description: `How many to give. ${USUAL_COUNT} if not given.` },
    },
    required: ['words'],
    problemWith({ words, count, ...others }, account) {
      const problem = problemWithContacts(account);
      if (problem !== undefined) return problem;
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'words', 'count'], true);
      if (typeof words !== 'string' || words.length > MAX_WORDS || wordsIn(words).length === 0) {
        return `"words" must be text of at most ${MAX_WORDS} characters, with a letter or a number in it.`;
      }
      return problemWithCount(count);
    },

    async read(account, args, personId) {
      const { words, count = USUAL_COUNT } = args as { words: string; count?: number };
      const pass = await graph.passFor(personId, account, CONTACT_PERMISSIONS, 'Nothing was read.');
      try {
        const { contacts, isCut } = await listContacts(graph, pass);
        const wanted = wordsIn(words);
        const found = contacts
          .filter((contact) => {
            const text = searched(contact);
            return wanted.every((word) => text.includes(word));
          })
          .sort((a, b) => contactNameOf(a).localeCompare(contactNameOf(b), 'en'));
        const chosen = found.slice(0, count);
        const given: string[] = [];
        let length = 0;
        for (const contact of chosen) {
          // Half of the room is for the notes, in equal shares.
          const text = describeContact(contact, given.length + 1, Math.floor(MOST_TEXT / 2 / chosen.length));
          length += text.length + 2;
          if (given.length > 0 && length > MOST_TEXT) break;
          given.push(text);
        }
        const own = [
          given.length === 0
            ? `No contact found in "${account.alias}". Only its main contacts folder was looked at.`
            : `${given.length} contact${given.length === 1 ? '' : 's'} found in "${account.alias}", by name.`,
          ...(found.length > given.length ? [`${found.length} were found, and the others are not given here: use more words to narrow it.`] : []),
          ...(isCut ? [`There are more contacts than the ${contacts.length.toLocaleString('en-US')} that were looked at, so some may be missing.`] : []),
        ];
        return {
          itemIds: chosen.slice(0, given.length).map(contactIdOf),
          text: own.join(' '),
          ...(given.length > 0 ? { microsoftText: given.join('\n\n') } : {}),
        };
      } catch (error) {
        throw new ToolFailure('Microsoft did not give the contacts. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
