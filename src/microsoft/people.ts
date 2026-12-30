import { onOneLine } from '../guardrails/untrusted.js';
import type { Refusal } from '../tools.js';
import { fewAtATime } from './drive.js';
import { GraphError, type GraphClient } from './graph.js';

/** All that finding people asks for: GP-06. */
export const PEOPLE_PERMISSIONS = ['User.ReadBasic.All'];

export const PERSON_FIELDS = '$select=id,displayName,mail,userPrincipalName';

/** Someone in the firm's directory. */
export interface Person {
  id: string;
  /** Name and address as Microsoft has them, on one line. From Microsoft, so only ever shown wrapped or `quoted`. */
  shown: string;
  address: string;
  isGuest: boolean;
}

export function toPerson(entry: unknown): Person {
  const { id, displayName, mail, userPrincipalName } = entry as Record<string, unknown>;
  // Without the sign-in name there is no telling whether this is a guest.
  if (typeof id !== 'string' || !id || typeof userPrincipalName !== 'string' || !userPrincipalName) {
    throw new GraphError('Microsoft Graph gave a person without an ID or a sign-in name');
  }
  const address = String(mail || userPrincipalName);
  return {
    id,
    address,
    shown: onOneLine(`${String(displayName || '(no name)')} <${address}>`),
    isGuest: /#EXT#/i.test(userPrincipalName),
  };
}

/** The one person with this address: by sign-in name, and only if that finds nobody by mail address. */
async function findPerson(graph: GraphClient, pass: string, address: string): Promise<Person | 'none' | 'several'> {
  try {
    const found = await graph.request(pass, 'GET', `/users/${encodeURIComponent(address)}?${PERSON_FIELDS}`);
    return toPerson(await found.json());
  } catch (error) {
    if (!(error instanceof GraphError && error.status === 404)) throw error;
  }
  const filter = encodeURIComponent(`mail eq '${address.replaceAll("'", "''")}'`);
  const found = await graph.request(pass, 'GET', `/users?$filter=${filter}&${PERSON_FIELDS}`);
  const { value, '@odata.nextLink': more } = (await found.json()) as Record<string, unknown>;
  if (!Array.isArray(value)) throw new GraphError('Microsoft Graph gave no list of people');
  if (value.length > 1 || more !== undefined) return 'several';
  return value.length === 0 ? 'none' : toPerson(value[0]);
}

/** Looks these people up, at most 3 at once. */
export const lookUpPeople = (graph: GraphClient, pass: string, addresses: readonly string[]) =>
  fewAtATime(addresses, (address) => findPerson(graph, pass, address), 3);

/**
 * Looks up everyone a message is for, or says which entry it cannot go to, by its place in the list.
 * Changes nothing. Throws when a lookup does not finish.
 */
export async function findPeople(
  graph: GraphClient,
  pass: string,
  addresses: readonly string[],
  senderId: string,
): Promise<Person[] | Refusal> {
  const found = await lookUpPeople(graph, pass, addresses);
  const people: Person[] = [];
  for (const [index, person] of found.entries()) {
    const refuse = (why: string): Refusal => ({ refused: `Entry ${index + 1} of "to" ${why}.` });
    if (person === 'none') return refuse("was not found in the firm's directory");
    if (person === 'several') return refuse("matches more than one person in the firm's directory");
    if (person.isGuest) return refuse('is a guest, not someone in the firm');
    if (person.id.toLowerCase() === senderId.toLowerCase()) return refuse('is the account the message would come from');
    if (people.some(({ id }) => id === person.id)) return refuse('is the same person as an earlier entry');
    people.push(person);
  }
  return people;
}
