import type { LinkedAccount } from '../accounts/store.js';
import { quoted, type Addressee } from '../guardrails/shown.js';
import { onOneLine } from '../guardrails/untrusted.js';
import type { Refusal } from '../tools.js';
import { wholeList } from './channels.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { isAddress } from './input.js';

type Entry = Record<string, unknown>;

/** The only kinds that anything is sent into. */
const KINDS = new Map<unknown, string>([
  ['oneOnOne', 'a one-to-one chat'],
  ['group', 'a group chat that is there already'],
  ['meeting', 'a meeting chat'],
]);
/** How Microsoft writes the address of a guest in the directory of the firm. Its domain is then not the guest's own. */
const GUEST_ADDRESS = /#EXT#/i;

/** Somebody in a chat besides the account itself. */
interface Member extends Addressee {
  shown: string;
  isOutside: boolean;
  /** Name and mail domain, or that the firm is not known, for the warning. */
  named: string;
  /** All that makes this the same person as before. */
  identity: string;
}

/** A chat that is there already, as Microsoft has it now. */
export interface ChatNow {
  /** In the connector's own words. */
  kind: string;
  /** On one line. From Microsoft, so only ever shown wrapped or `quoted`. */
  topic?: string;
  people: Member[];
  /** Who of them is outside the firm. */
  warning?: string;
  /** What an approval must hold for: exactly these people, in whatever order Microsoft gives them. */
  boundIds: string[];
}

const textIn = (value: unknown) => (typeof value === 'string' ? onOneLine(value).trim() : '');
const isSame = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();

/** Whoever is not surely of the firm counts as outside: a guest, and one whose firm or roles Microsoft does not give. */
function toMember({ id, userId, tenantId, roles, displayName, email }: Entry, ownFirm: string): Member {
  const [name, address, firm] = [textIn(displayName) || '(no name)', textIn(email), textIn(tenantId)];
  const isGuest = !Array.isArray(roles) || roles.some((role) => isSame(String(role), 'guest')) || GUEST_ADDRESS.test(address);
  // Of an address that has not the usual form nothing is told: a domain is never guessed.
  const domain = isAddress(address) && !GUEST_ADDRESS.test(address) ? address.slice(address.lastIndexOf('@') + 1).toLowerCase() : undefined;
  return {
    address,
    shown: address ? `${name} <${address}>` : name,
    isOutside: isGuest || !isSame(firm, ownFirm),
    named: `${quoted(name)} (${[domain, domain && firm ? undefined : 'firm not known'].filter(Boolean).join(', ')})`,
    identity: JSON.stringify([textIn(userId) || textIn(id), firm, isGuest, name, address]),
  };
}

/** Microsoft's word that this account may not see something, or that it is not there. */
const isRefused = (error: unknown) => error instanceof GraphError && (error.status === 403 || error.status === 404);

/** Without the whole list nobody could be warned, so nothing may be sent. The log says why, and names nobody. */
function notGiven(reason: string): Refusal {
  console.error(`The people of a chat were not given: ${reason}`);
  return { refused: 'Microsoft does not give the people of this chat, so it is not known who would get this.' };
}

/**
 * The chat and everybody in it, from the list of its members, read whole, or why nothing can be sent there. The
 * list is read last, so that it is as new as it can be. Changes nothing. Throws when a look does not finish.
 */
export async function lookAtChat(graph: GraphClient, pass: string, account: LinkedAccount, chatId: string): Promise<ChatNow | Refusal> {
  const path = `/chats/${encodeURIComponent(chatId)}`;
  let chat: Entry;
  try {
    chat = (await (await graph.request(pass, 'GET', path)).json()) as Entry;
  } catch (error) {
    if (isRefused(error)) return { refused: `Microsoft gives "${account.alias}" no chat with this ID.` };
    throw error;
  }
  // It may be a channel, or something that Microsoft made since. Nobody can tell who would read it there.
  const kind = KINDS.get(chat.chatType);
  if (kind === undefined) return { refused: 'Microsoft does not say that this is a chat, so nothing can be sent there.' };

  let entries: Entry[] | Refusal;
  try {
    entries = await wholeList(graph, pass, `${path}/members`, 'people of a chat');
  } catch (error) {
    if (isRefused(error)) return notGiven(reasonOf(error));
    throw error;
  }
  if ('refused' in entries) return notGiven('the list was too long, or went on outside Microsoft Graph');
  if (entries.some((entry) => typeof entry !== 'object' || entry === null)) {
    throw new GraphError('Microsoft Graph gave a member of a chat in a form that is not known');
  }

  // The record's identity is `<tenant ID>.<object ID>`.
  const dot = account.identity.indexOf('.');
  const [ownFirm, ownId] = [account.identity.slice(0, dot), account.identity.slice(dot + 1)];
  const people = entries
    .filter(({ userId }) => !isSame(textIn(userId), ownId))
    .map((entry) => toMember(entry, ownFirm))
    // In an order of our own, because the card must be the same for the same people.
    .sort((a, b) => a.shown.localeCompare(b.shown, 'en') || (a.identity < b.identity ? -1 : 1));
  if (people.length === 0) return notGiven('the list named nobody else');

  const outside = people.filter(({ isOutside }) => isOutside);
  const howMany = outside.length === 1 ? '1 person' : `${outside.length} people`;
  return {
    kind,
    topic: textIn(chat.topic) || undefined,
    people,
    warning: outside.length === 0 ? undefined : `${howMany} outside your firm will get this: ${outside.map(({ named }) => named).join(', ')}`,
    boundIds: people.map(({ identity }) => identity),
  };
}
