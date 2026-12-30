import { onOneLine } from '../guardrails/untrusted.js';
import { ToolFailure, type ReadTool } from '../tools.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { takesOnly } from './input.js';
import {
  authorOf,
  dateOf,
  listMessages,
  MAX_PAGES,
  messageIdOf,
  READ_PERMISSIONS,
  receivedAt,
  subjectOf,
  withAddresses,
  type Message,
} from './mail.js';

const MAX_COUNT = 50;
const USUAL_COUNT = 20;
const PREVIEW_LENGTH = 150;
/** All that Microsoft gives for one `$search`, whether or not it found more. */
const MOST_FOUND = 1000;
/** Our own choice of number. */
const MAX_WORDS = 500;
const DAY_MS = 24 * 60 * 60_000;

/** What the tool calls a folder, and what Microsoft calls it in every language. */
const FOLDERS: ReadonlyMap<unknown, string> = new Map([
  ['inbox', 'inbox'],
  ['sent', 'sentitems'],
  ['drafts', 'drafts'],
  ['archive', 'archive'],
  ['junk', 'junkemail'],
  ['deleted', 'deleteditems'],
]);

const FIELDS = '$select=id,receivedDateTime,from,subject,bodyPreview,hasAttachments';

interface Search {
  words?: string;
  sender?: string;
  received_after?: string;
  received_before?: string;
  folder?: string;
  count?: number;
}

/**
 * Text as one phrase in quotes for Microsoft's search, or undefined when it holds no letter or number. Only what
 * is listed here is kept, so nothing in it can end the quotes, and inside them every operator is a plain word.
 * The backslashes are Microsoft's way of putting a quote inside `$search`.
 */
function phraseOf(text: string): string | undefined {
  const plain = text.replace(/[^\p{L}\p{M}\p{N}@._'+-]+/gu, ' ').trim();
  return /[\p{L}\p{N}]/u.test(plain) ? `\\"${plain}\\"` : undefined;
}

const phrasesOf = (words: string) => words.split(/\s+/).flatMap((word) => phraseOf(word) ?? []);

/** A day, which starts at midnight UTC, or a time with its zone. Undefined for anything else. */
export function timeOf(value: unknown): Date | undefined {
  const [, day] =
    /^((?:19|20|21)\d\d-\d\d-\d\d)(?:T\d\d:\d\d(?::\d\d)?(?:Z|[+-]\d\d:\d\d))?$/.exec(typeof value === 'string' ? value : '') ?? [];
  if (day === undefined) return undefined;
  const [midnight, time] = [new Date(day), new Date(value as string)];
  // Otherwise 30 February would quietly be a day in March.
  if (Number.isNaN(midnight.getTime()) || midnight.toISOString().slice(0, 10) !== day) return undefined;
  return Number.isNaN(time.getTime()) ? undefined : time;
}

export const dayBeside = (time: Date, days: number) => new Date(time.getTime() + days * DAY_MS).toISOString().slice(0, 10);

/** What is wrong with the arguments, or undefined. Never repeats any of what it was given. */
function problemWith(args: Record<string, unknown>): string | undefined {
  const { words, sender, received_after: after, received_before: before, folder, count, ...others } = args;
  if (Object.keys(others).length > 0) {
    return takesOnly(['alias', 'words', 'sender', 'received_after', 'received_before', 'folder', 'count'], true);
  }
  for (const [name, value] of [['words', words], ['sender', sender]] as const) {
    if (value === undefined) continue;
    if (typeof value !== 'string' || value.length > MAX_WORDS || !phraseOf(value)) {
      return `"${name}" must be text of at most ${MAX_WORDS} characters, with a letter or a number in it.`;
    }
  }
  for (const [name, value] of [['received_after', after], ['received_before', before]] as const) {
    if (value !== undefined && !timeOf(value)) {
      return `"${name}" must be a day, such as 2026-12-31, or a time with its zone, such as 2026-12-31T09:00:00+01:00.`;
    }
  }
  const [from, to] = [timeOf(after), timeOf(before)];
  if (from && to && from >= to) return '"received_after" must be earlier than "received_before".';
  if (folder !== undefined && !FOLDERS.has(folder)) return `"folder" must be one of ${[...FOLDERS.keys()].join(', ')}.`;
  if (count !== undefined && !(Number.isInteger(count) && Number(count) >= 1 && Number(count) <= MAX_COUNT)) {
    return `"count" must be a whole number from 1 to ${MAX_COUNT}.`;
  }
  return undefined;
}

/** The query for Microsoft. It takes no `$filter` or `$orderby` next to `$search`, which itself sorts by date. */
function queryOf({ words = '', sender, received_after, received_before }: Search): string {
  const [after, before] = [timeOf(received_after), timeOf(received_before)];
  const phrases = phrasesOf(words);
  const from = sender === undefined ? undefined : phraseOf(sender);
  if (phrases.length > 0 || from) {
    const parts = [
      ...phrases,
      ...(from ? [`from:${from}`] : []),
      // Whole days only, and a day more on each side as the zone Microsoft counts them in is not known. The exact
      // times are kept to in `read`.
      ...(after ? [`received>=${dayBeside(after, -1)}`] : []),
      ...(before ? [`received<=${dayBeside(before, 1)}`] : []),
    ];
    return `$search=${encodeURIComponent(`"${parts.join(' AND ')}"`)}`;
  }
  const limits = [
    ...(after ? [`receivedDateTime ge ${after.toISOString()}`] : []),
    ...(before ? [`receivedDateTime lt ${before.toISOString()}`] : []),
  ].join(' and ');
  return `${limits ? `$filter=${encodeURIComponent(limits)}&` : ''}$orderby=${encodeURIComponent('receivedDateTime desc')}`;
}

function describe(message: Message, index: number): string {
  const { bodyPreview, hasAttachments } = message;
  const preview = [...onOneLine(typeof bodyPreview === 'string' ? bodyPreview : '')].slice(0, PREVIEW_LENGTH).join('');
  return [
    `${index + 1}. ${dateOf(message)}`,
    `From: ${authorOf(message)}`,
    `Subject: ${subjectOf(message)}`,
    `Files: ${hasAttachments === true ? 'yes' : 'no'}`,
    `Preview: ${preview}`,
    `Message ID: ${onOneLine(messageIdOf(message))}`,
  ].join('\n');
}

/** cec_search_mail. It exists only on a copy where reading mail is switched on: see `createApp`. */
export function searchMailTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_search_mail',
    title: 'Email: search',
    description:
      'Searches the email of one linked account. It lists what it finds, newest first: date, sender, subject, the first words, whether there are files, and the message ID for cec_read_mail. Without any search argument it lists the newest mail. Changes nothing.',
    input: {
      words: { type: 'string', maxLength: MAX_WORDS, description: 'Words that must all be in the email. Search operators are taken as plain words.' },
      sender: { type: 'string', maxLength: MAX_WORDS, description: 'Name or address of the sender.' },
      received_after: {
        type: 'string',
        description: 'From this day or time on, such as 2026-12-31 or 2026-12-31T09:00:00+01:00. A day starts at midnight UTC.',
      },
      received_before: { type: 'string', description: 'Before this day or time, written in the same way. The day itself is left out.' },
      folder: { type: 'string', enum: [...FOLDERS.keys()], description: 'Leave it out for the whole mailbox.' },
      count: { type: 'integer', minimum: 1, maximum: MAX_COUNT, description: `How many to list. ${USUAL_COUNT} if not given.` },
    },
    problemWith,

    async read(account, args, personId) {
      const search = args as Search;
      const { folder, count = USUAL_COUNT } = search;
      const [after, before] = [timeOf(search.received_after), timeOf(search.received_before)];
      const isWanted = (message: Message) =>
        (!after || receivedAt(message) >= after.getTime()) && (!before || receivedAt(message) < before.getTime());
      const pass = await graph.passFor(personId, account, READ_PERMISSIONS, 'Nothing was read.');
      const place = folder === undefined ? '/me' : `/me/mailFolders/${FOLDERS.get(folder)}`;
      try {
        const query = queryOf(search);
        const isSearch = query.startsWith('$search=');
        // One more than asked for shows whether there are more. A search with dates also gives messages of the days
        // around them, so there the pages are large enough to reach everything Microsoft gives.
        const pageSize = isSearch && (after || before) ? MOST_FOUND / MAX_PAGES : count + 1;
        const path = `${place}/messages?${query}&${FIELDS}&$top=${pageSize}`;
        const { messages, isCut } = await listMessages(graph, pass, path, {
          isEnough: (soFar) => soFar.filter(isWanted).length > count,
        });
        const wanted = messages.filter(isWanted).sort((a, b) => receivedAt(b) - receivedAt(a));
        const given = await withAddresses(graph, pass, wanted.slice(0, count));
        const found =
          given.length === 0
            ? `No message found in "${account.alias}".`
            : `${given.length} message${given.length === 1 ? '' : 's'} in "${account.alias}", newest first.`;
        const more = isCut || wanted.length > count || (isSearch && messages.length >= MOST_FOUND);
        return {
          itemIds: given.map(messageIdOf),
          text: more ? `${found} There may be more: narrow the search with words, a sender, dates or a folder.` : found,
          ...(given.length > 0 ? { microsoftText: given.map(describe).join('\n\n') } : {}),
        };
      } catch (error) {
        if (folder !== undefined && error instanceof GraphError && error.status === 404) {
          return { refused: 'This mailbox has no such folder.' };
        }
        throw new ToolFailure('Microsoft did not give the messages. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
