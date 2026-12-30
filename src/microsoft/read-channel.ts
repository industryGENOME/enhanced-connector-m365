import { ToolFailure, type ReadTool } from '../tools.js';
import { CHANNEL_PERMISSIONS } from './channels.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { problemWithName, problemWithTeamsAccount, takesOnly } from './input.js';
import { listMessages, messageIdOf } from './mail.js';
import { findToRead } from './shared-channels.js';
import { isNotice, messageLines, MOST_TEXT, problemWithCount, sentAt, thatFit, type Fitted, type TeamsMessage } from './teams.js';

/** GP-18 to GP-20. */
const PERMISSIONS = [...CHANNEL_PERMISSIONS, 'ChannelMessage.Read.All'];
const MAX_POSTS = 20;

const newestFirst = (messages: readonly TeamsMessage[]) => messages.filter((message) => !isNotice(message)).sort((a, b) => sentAt(b) - sentAt(a));

/** What a message takes up besides its text, so that a thousand short replies do not make an endless answer. */
const besides = (message: TeamsMessage) => messageLines({ message, text: '', isWhole: true }).join('\n').length + 40;

/**
 * The replies that Microsoft gave with a post, and whether these are all: they are where it names no further page and no
 * higher number. Undefined where it gives no list, so that it does not say.
 */
function repliesOf(post: TeamsMessage): { replies: TeamsMessage[]; areAll: boolean | undefined } {
  const { replies, 'replies@odata.nextLink': next, 'replies@odata.count': number } = post;
  if (!Array.isArray(replies)) return { replies: [], areAll: undefined };
  const areAll = (next ?? null) === null && !(Number(number) > replies.length);
  return { replies: newestFirst(replies as TeamsMessage[]), areAll };
}

interface Post extends ReturnType<typeof repliesOf> {
  fitted: Fitted;
  given: Fitted[];
}

/** The posts first, and then their replies, with an equal share of the room that is left for each post. */
function postsThatFit(messages: readonly TeamsMessage[]): Post[] {
  const fitting = thatFit(messages, MOST_TEXT, besides);
  let room = fitting.reduce((left, { message, text }) => left - [...text].length - besides(message), MOST_TEXT);
  return fitting.map((fitted, index) => {
    const { replies, areAll } = repliesOf(fitted.message);
    const share = Math.floor(room / (fitting.length - index));
    const [first] = replies;
    const given = first && besides(first) < share ? thatFit(replies, share, besides) : [];
    room -= given.reduce((used, { message, text }) => used + [...text].length + besides(message), 0);
    return { fitted, replies, areAll, given };
  });
}

const isShort = ({ replies, areAll, given }: Post) => areAll !== true || given.length < replies.length;

function repliesLine({ fitted, replies, areAll, given }: Post): string {
  if (!Array.isArray(fitted.message.replies)) return 'Replies: not given by Microsoft, so it is not known whether there are any';
  const none = areAll ? 'none' : 'none given';
  const number = given.length < replies.length ? `${given.length} of the ${replies.length} that Microsoft gave` : replies.length || none;
  return `Replies: ${number}${areAll ? '' : ', and there are more'}`;
}

/** One post as Claude reads it, with its replies after it. */
function describe(post: Post, index: number, { length }: readonly unknown[]): string {
  const { fitted, given } = post;
  return [
    [`Post ${index + 1} of ${length}`, ...messageLines(fitted), `Post ID: ${messageIdOf(fitted.message)}`, repliesLine(post)].join('\n'),
    ...given.map((reply, number) => [`Reply ${number + 1} of ${given.length} to post ${index + 1}`, ...messageLines(reply)].join('\n')),
  ].join('\n\n');
}

interface Wanted {
  team: string;
  channel: string;
  count?: number;
}

/** cec_read_channel. It exists only on a copy where reading Teams is switched on: see `createApp`. */
export function readChannelTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_read_channel',
    title: 'Teams: read a channel',
    description:
      'Reads the newest posts of one Teams channel, with their replies. The linked work account must be in the team, or in the channel where it is a shared one. It gives them newest first as plain text, with date, writer, and the names and links of files. It opens no file and no link. Changes nothing.',
    input: {
      team: { type: 'string', minLength: 1, description: 'The whole name or the ID of a team the account is in, or the ID of the team that a shared channel belongs to.' },
      channel: { type: 'string', minLength: 1, description: 'The whole name or the ID of a channel in that team.' },
      count: { type: 'integer', minimum: 1, maximum: MAX_POSTS, description: `How many posts to give. ${MAX_POSTS} if not given.` },
    },
    required: ['team', 'channel'],
    problemWith({ team, channel, count, ...others }, account) {
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'team', 'channel', 'count'], true);
      return problemWithTeamsAccount(account) ?? problemWithName('team', team) ?? problemWithName('channel', channel) ?? problemWithCount(count, MAX_POSTS);
    },

    async read(account, args, personId) {
      const { count = MAX_POSTS, ...wanted } = args as unknown as Wanted;
      const pass = await graph.passFor(personId, account, PERMISSIONS, 'Nothing was read.');
      try {
        const found = await findToRead(graph, pass, wanted);
        if ('refused' in found) return found;
        const { team, channel, homeId } = found;
        // Microsoft takes neither dates nor an order here.
        const path = `/teams/${encodeURIComponent(homeId ?? team.id)}/channels/${encodeURIComponent(channel.id)}/messages?$expand=replies&$top=${count}`;
        const { messages, isCut } = await listMessages(graph, pass, path, { isEnough: (soFar) => newestFirst(soFar).length >= count });
        const all = newestFirst(messages);
        const posts = postsThatFit(all.slice(0, count));
        const isFull = posts.length < Math.min(count, all.length);
        const hasNotice = messages.some((post) => isNotice(post) || (Array.isArray(post.replies) && (post.replies as TeamsMessage[]).some(isNotice)));
        const own = [
          posts.length === 0
            ? `No post found in this channel in "${account.alias}".`
            : `${posts.length} post${posts.length === 1 ? '' : 's'} of this channel in "${account.alias}", newest first, each with its replies, newest first. Each line of their text starts with "| ".`,
          ...(hasNotice ? ['Notices, such as who was added, are left out.'] : []),
          ...(posts.some(isShort) ? ['Not all replies are here, or it is not known whether they are: each post says so.'] : []),
          ...(isFull ? ['Not all posts that were asked for fit into one answer.'] : []),
          ...(isCut || all.length > posts.length ? [`There are older posts, which are not given${count < MAX_POSTS && !isFull ? `: "count" can be up to ${MAX_POSTS}` : ''}.`] : []),
        ];
        return {
          // Of the messages, and never of the team or the channel.
          itemIds: posts.flatMap(({ fitted, given }) => [fitted, ...given].map(({ message }) => messageIdOf(message))),
          text: own.join(' '),
          microsoftText: [`Team: ${team.shown}\nChannel: ${channel.shown}${homeId === undefined ? '' : `\nShared by another team, whose ID is ${homeId}`}`, ...posts.map(describe)].join('\n\n'),
        };
      } catch (error) {
        if (error instanceof GraphError && (error.status === 403 || error.status === 404)) {
          return { refused: `Microsoft does not let "${account.alias}" read this channel, or it is not there.` };
        }
        throw new ToolFailure('Microsoft did not give the posts. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
