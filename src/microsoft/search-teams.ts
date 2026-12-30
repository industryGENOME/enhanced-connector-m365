import { onOneLine } from '../guardrails/untrusted.js';
import { ToolFailure, type ReadTool } from '../tools.js';
import { CHANNEL_PERMISSIONS, placesOfChannels, type Sought } from './channels.js';
import { plainWords } from './find-files.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { problemWithTeamsAccount, takesOnly } from './input.js';
import { MAX_PAGES, personOf } from './mail.js';
import { plainOf, webAddress } from './plain-text.js';
import { dayBeside } from './search-mail.js';
import { CHAT_PERMISSIONS, hiddenAs, isChannelId, isNotice, momentOf, problemWithCount, problemWithDates, sentAt, wordsOf, writerOf, type TeamsMessage } from './teams.js';

/** GP-20 and GP-22, and GP-18 and GP-19 for the team and the name of a channel. */
const PERMISSIONS = ['ChannelMessage.Read.All', ...CHAT_PERMISSIONS, ...CHANNEL_PERMISSIONS];
/** Also the most that Microsoft gives of messages at a time. */
const MAX_COUNT = 25;
/** Our own choice of numbers. */
const MAX_WORDS = 200;
const MAX_TEXT = 300;

interface Search {
  words?: string;
  sender?: string;
  sent_after?: string;
  sent_before?: string;
  count?: number;
}

/** A message that was found: Microsoft gives the part of its text around the words apart from it. */
interface Hit {
  message: TeamsMessage;
  summary: unknown;
}

/** What is wrong with the arguments, or undefined. Never repeats any of what it was given. */
function problemWith({ words, sender, sent_after: after, sent_before: before, count, ...others }: Record<string, unknown>): string | undefined {
  if (Object.keys(others).length > 0) return takesOnly(['alias', 'words', 'sender', 'sent_after', 'sent_before', 'count'], true);
  if ([words, sender, after, before].every((value) => value === undefined)) return 'Give "words", a "sender" or a date to search for.';
  for (const [name, value] of [['words', words], ['sender', sender]] as const) {
    if (value !== undefined && !(typeof value === 'string' && value.length <= MAX_WORDS && plainWords(value).length > 0)) {
      return `"${name}" must be text of at most ${MAX_WORDS} characters, with a letter or a number in it.`;
    }
  }
  return problemWithDates(after, before) ?? problemWithCount(count, MAX_COUNT);
}

/**
 * The question for Microsoft's search service. Whatever Claude gave stands in quotes, and `plainWords` leaves nothing that
 * could end them, so every operator in it is a plain word. Only the "AND" and the names of the fields are ours.
 */
function queryOf({ words = '', sender, sent_after, sent_before }: Search): string {
  const [after, before] = [momentOf(sent_after), momentOf(sent_before)];
  return [
    ...plainWords(words).map((word) => `"${word}"`),
    ...(sender === undefined ? [] : [`from:"${plainWords(sender).join(' ')}"`]),
    // Whole days, and one more on each side, as the zone they are counted in is not known. `read` keeps to the exact times.
    ...(after ? [`sent>=${dayBeside(after, -1)}`] : []),
    ...(before ? [`sent<=${dayBeside(before, 1)}`] : []),
  ].join(' AND ');
}

const textIn = (value: unknown) => (typeof value === 'string' && value ? onOneLine(value) : undefined);

/** Where a message is. `mayBeChat` marks an ID of the older form, which a channel and a group chat both can have. */
type Where = { chatId: string } | (Sought & { mayBeChat: boolean });

/** By what the ID looks like and not by where it stands, because the search was seen to give a channel's as that of a chat. */
function whereIs({ chatId, channelIdentity }: TeamsMessage): Where | undefined {
  const given = (channelIdentity ?? {}) as { teamId?: unknown; channelId?: unknown };
  const [chat, teamId, channel] = [chatId, given.teamId, given.channelId].map(textIn);
  const id = [channel, chat].find((each) => each !== undefined && isChannelId(each)) ?? chat ?? channel;
  if (id === undefined) return undefined;
  const mayBeChat = teamId === undefined && /@thread\.skype$/i.test(id);
  // That a chat can come as a channel without a team is assumed.
  const isChat = !isChannelId(id) && !mayBeChat && (id === chat || (teamId === undefined && /@(?:thread\.v2|unq\.gbl\.spaces)$/.test(id)));
  return isChat ? { chatId: id } : { channelId: id, teamId, mayBeChat };
}

/** The place by the IDs that the reading tools take, a channel also by name. */
function placeLines(where: Where | undefined, places: Awaited<ReturnType<typeof placesOfChannels>>): string[] {
  if (!where) return ['Place: not given by Microsoft'];
  if ('chatId' in where) return [`Chat ID: ${where.chatId}`];
  const { channelId, teamId, mayBeChat } = where;
  const place = places.get(channelId);
  const named = teamId === undefined || place?.team.id === teamId ? place : undefined;
  const id = teamId ?? named?.team.id;
  if (id === undefined) return mayBeChat ? [`Chat ID: ${channelId}`] : [`Channel ID: ${channelId}`, 'Team: not found'];
  return [`Team: ${named?.team.shown ?? NO_NAME}`, `Team ID: ${id}`, `Channel: ${named?.channel.shown ?? NO_NAME}`, `Channel ID: ${channelId}`];
}
const NO_NAME = '(name not given)';

function describe({ message, summary }: Hit, index: number, place: readonly string[]): string {
  // Around a word that was found Microsoft puts tags of its own.
  const words = [...onOneLine(plainOf(summary) || wordsOf(message))];
  const link = webAddress(message.webLink) ?? webAddress(message.webUrl);
  return [
    `${index + 1}. ${textIn(message.createdDateTime) ?? '(no date)'}`,
    `From: ${personOf(message.from) ?? writerOf(message)}`,
    hiddenAs(message) ?? `Part of the text: ${words.slice(0, MAX_TEXT).join('') || '(no words)'}`,
    ...place,
    `Message ID: ${textIn(message.id) ?? '(none)'}`,
    ...(link ? [`Link: ${link}`] : []),
  ].join('\n');
}

/** cec_search_teams. It exists only on a copy where reading Teams is switched on: see `createApp`. */
export function searchTeamsTool(graph: GraphClient): ReadTool {
  /** One answer of the search service. It is a POST that only reads, and takes a turn of Teams. */
  async function ask(pass: string, queryString: string, from: number): Promise<{ hits: Hit[]; hasMore: boolean }> {
    const request = { entityTypes: ['chatMessage'], query: { queryString }, from, size: MAX_COUNT };
    const answer = (await (await graph.request(pass, 'POST', '/search/query', { requests: [request] })).json()) as {
      value?: { hitsContainers?: { hits?: { summary?: unknown; resource?: TeamsMessage }[]; moreResultsAvailable?: unknown }[] }[];
    };
    const containers = answer.value?.[0]?.hitsContainers;
    if (!Array.isArray(containers)) throw new GraphError('Microsoft Graph gave no answer to a search');
    return {
      hits: containers.flatMap(({ hits }) => hits ?? []).map(({ summary, resource }) => ({ message: resource ?? {}, summary })),
      hasMore: containers.some(({ moreResultsAvailable }) => moreResultsAvailable === true),
    };
  }

  return {
    kind: 'read',
    name: 'cec_search_teams',
    title: 'Teams: search messages',
    description:
      'Searches the Teams messages that one linked work account can open, in chats and channels. It gives them newest first: date, sender, a part of the text, and the chat, or the team and channel, with the IDs for cec_read_chat or cec_read_channel. The newest messages may not be found yet. Changes nothing.',
    input: {
      words: { type: 'string', maxLength: MAX_WORDS, description: 'Words that must all be in the message. Search operators are taken as plain words.' },
      sender: { type: 'string', maxLength: MAX_WORDS, description: 'Name or address of the sender.' },
      sent_after: {
        type: 'string',
        description: 'From this day or time on, such as 2026-12-31 or 2026-12-31T09:00:00+01:00. A day starts at midnight UTC.',
      },
      sent_before: { type: 'string', description: 'Before this day or time, written in the same way. The day itself is left out.' },
      count: { type: 'integer', minimum: 1, maximum: MAX_COUNT, description: `How many to give. ${MAX_COUNT} if not given.` },
    },
    problemWith: (args, account) => problemWithTeamsAccount(account) ?? problemWith(args),

    async read(account, args, personId) {
      const search = args as Search;
      const { count = MAX_COUNT } = search;
      const [after, before] = [momentOf(search.sent_after), momentOf(search.sent_before)];
      const isWanted = ({ message }: Hit) =>
        !isNotice(message) && (!after || sentAt(message) >= after.getTime()) && (!before || sentAt(message) < before.getTime());
      const pass = await graph.passFor(personId, account, PERMISSIONS, 'Nothing was read.');
      try {
        const query = queryOf(search);
        const wanted: Hit[] = [];
        let hasMore = true;
        // A page can hold messages of the days around the dates, which are not given.
        for (let page = 0; page < MAX_PAGES && hasMore && wanted.length < count; page += 1) {
          const found = await ask(pass, query, page * MAX_COUNT);
          wanted.push(...found.hits.filter(isWanted));
          hasMore = found.hasMore && found.hits.length > 0;
        }
        const given = wanted.slice(0, count).sort((a, b) => sentAt(b.message) - sentAt(a.message));
        const spots = given.map(({ message }) => whereIs(message));
        const places = await placesOfChannels(graph, pass, spots.flatMap((where) => (where && 'channelId' in where ? [where] : [])));
        const lines = spots.map((where) => placeLines(where, places));
        const own = [
          given.length === 0 ? `No message found in "${account.alias}".` : `${given.length} message${given.length === 1 ? '' : 's'} in "${account.alias}", newest first.`,
          ...(lines.some(([first]) => first?.startsWith('Team: ')) ? ['For those in a channel, cec_read_channel takes the team ID and the channel ID.'] : []),
          "Microsoft's search may not hold the newest messages.",
          ...(hasMore || wanted.length > count ? ['There may be more: narrow the search with words, a sender or dates.'] : []),
        ];
        return {
          // Of the messages, and never of a chat.
          itemIds: given.flatMap(({ message: { id } }) => (typeof id === 'string' ? [id] : [])),
          text: own.join(' '),
          ...(given.length > 0 ? { microsoftText: given.map((hit, index) => describe(hit, index, lines[index] ?? [])).join('\n\n') } : {}),
        };
      } catch (error) {
        throw new ToolFailure('Microsoft did not answer the search. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
