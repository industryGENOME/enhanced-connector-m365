import type { LinkedAccount } from '../accounts/store.js';
import { quoted } from '../guardrails/shown.js';
import { ToolFailure, type Refusal, type WriteTool } from '../tools.js';
import { CHANNEL_PERMISSIONS, findChannel } from './channels.js';
import { GraphError, idOf, reasonOf, type GraphClient } from './graph.js';
import { approvedInBox, MAX_TEXT, problemWithName, problemWithTeamsAccount, problemWithText, SENT_ON_CARD, SENT_ON_PAGE, takesOnly } from './input.js';
import { teamsHtml } from './mail-body.js';
import { hiddenAs, isNotice, subjectOf, wordsOf, type TeamsMessage } from './teams.js';

/** GP-21. Asked for only once the code is accepted, in a pass of its own, as for a chat message. */
const POSTING_PERMISSIONS = ['ChannelMessage.Send'];
/** GP-20 as well, only to read the one post that an answer goes under. */
const PERMISSIONS_WITH_POST = [...CHANNEL_PERMISSIONS, 'ChannelMessage.Read.All'];
/** Microsoft's IDs of posts are numbers alone, so that one cannot lead to another address. */
const POST_ID = /^\d{1,20}$/;
/** Of the first line of a post, in characters. Our own choice of number. */
const MAX_LINE = 200;

type Facts = (readonly [label: string, value: string])[];

interface Post {
  team: string;
  channel: string;
  text: string;
  /** The post to answer under. */
  post_id?: string;
}

/** What is wrong with the arguments, or undefined. */
function problemWith(
  { team, channel, text, post_id: postId, ...others }: Record<string, unknown>,
  account: LinkedAccount,
  box: boolean,
  hasCard: boolean,
): string | undefined {
  const problem = problemWithTeamsAccount(account);
  if (problem) return problem;
  if (Object.keys(others).length > 0 || (postId !== undefined && !hasCard)) {
    return hasCard
      ? `${takesOnly(['alias', 'team', 'channel', 'post_id', 'text'], box)} It has no subject, mentions, attachments or formatting.`
      : `${takesOnly(['alias', 'team', 'channel', 'text'], box)} It has no subject, replies, mentions, attachments or formatting.`;
  }
  const wrongPlace = problemWithName('team', team) ?? problemWithName('channel', channel);
  if (wrongPlace) return wrongPlace;
  if (postId !== undefined && !(typeof postId === 'string' && POST_ID.test(postId))) {
    return '"post_id" must be a post ID exactly as cec_read_channel gives it.';
  }
  return problemWithText(text);
}

/** What the person is shown of the post that an answer goes under, or why none can go there. */
async function lookAtPost(graph: GraphClient, pass: string, path: string): Promise<{ facts: Facts } | Refusal> {
  let post: TeamsMessage;
  try {
    post = (await (await graph.request(pass, 'GET', path)).json()) as TeamsMessage;
  } catch (error) {
    if (error instanceof GraphError && (error.status === 403 || error.status === 404)) {
      return { refused: 'Microsoft gives no post with this ID in that channel.' };
    }
    throw error;
  }
  if ((post.replyToId ?? null) !== null || isNotice(post)) return { refused: 'That is not a post but an answer to one, or a notice.' };
  if (hiddenAs(post) !== undefined) return { refused: 'That post was deleted or blocked.' };
  const subject = subjectOf(post);
  const lines = wordsOf(post).split('\n').map((line) => line.trim());
  // By whole characters, so that a cut never breaks one.
  const first = [...(lines.find(Boolean) ?? '')];
  const shown = first.length === 0 ? 'a post without text' : quoted(first.slice(0, MAX_LINE).join(''));
  return {
    facts: [
      ...(subject ? [['Subject of the post', quoted(subject)] as const] : []),
      ['Answer to', first.length > MAX_LINE ? `${shown}, shortened here` : shown],
    ],
  };
}

/**
 * cec_post_channel_message. It exists only on a copy where Teams is switched on: see `createApp`. `box`
 * says whether the person approves in the connector's own box. Only with `hasCard` does it answer under a post.
 *
 */
export function postChannelMessageTool(graph: GraphClient, box: boolean, hasCard: boolean): WriteTool {
  const approval = box
    ? approvedInBox('Without an answer nothing is done.')
    : 'The first call only looks the team and channel up and returns a preview and a confirm code; call again with the code to post.';
  const describe = (how: string) =>
    `Posts one message in a Teams channel${hasCard ? ', or one answer under a post there' : ''}. It is plain text, from a linked work account that is in the team. ${how} Not for personal accounts, archived teams or shared channels.`;
  return {
    kind: 'write',
    guarded: true,
    name: 'cec_post_channel_message',
    title: 'Teams: post in a channel',
    description: describe(approval),
    onCard: describe(SENT_ON_CARD),
    onPage: describe(SENT_ON_PAGE),
    input: {
      team: { type: 'string', minLength: 1, description: 'The whole name or the ID of a team the account is in.' },
      channel: { type: 'string', minLength: 1, description: 'The whole name or the ID of a channel in that team.' },
      ...(hasCard
        ? { post_id: { type: 'string', description: 'The ID of the post to answer under, exactly as cec_read_channel gives it. Leave it out for a new post.' } }
        : {}),
      text: { type: 'string', minLength: 1, maxLength: MAX_TEXT, description: 'Plain text.' },
    },
    required: ['team', 'channel', 'text'],
    problemWith: (args, account) => problemWith(args, account, box, hasCard),

    async plan(account, args, personId) {
      const { text, post_id: postId, ...wanted } = args as unknown as Post;
      const isAnswer = postId !== undefined;
      const lookupPass = await graph.passFor(personId, account, isAnswer ? PERMISSIONS_WITH_POST : CHANNEL_PERMISSIONS, 'Nothing was done.');
      const found = await findChannel(graph, lookupPass, wanted).catch((error: unknown) => {
        throw new ToolFailure('Looking the team and channel up at Microsoft did not finish. Nothing was done.', reasonOf(error));
      });
      if ('refused' in found) return found;

      const { team, channel } = found;
      const messages = `/teams/${encodeURIComponent(team.id)}/channels/${encodeURIComponent(channel.id)}/messages`;
      let about: Facts = [];
      if (isAnswer) {
        const post = await lookAtPost(graph, lookupPass, `${messages}/${postId}`).catch((error: unknown) => {
          throw new ToolFailure('Looking at the post at Microsoft did not finish. Nothing was done.', reasonOf(error));
        });
        if ('refused' in post) return post;
        about = post.facts;
      }

      // These count towards the exact action, so a name that leads elsewhere on the second call refuses the code.
      const itemIds = [team.id, channel.id];
      const place: Facts = [['Team', quoted(team.shown)], ['Channel', quoted(channel.shown)], ...about];
      const what = isAnswer ? 'answer' : 'message';
      const where = isAnswer ? 'under 1 post in 1 Teams channel' : 'in 1 Teams channel';
      return {
        itemIds,
        summary: `post 1 ${what} from "${account.alias}" ${where}`,
        microsoftText: `Team: ${team.shown}\nChannel: ${channel.shown}\n${about.map(([label, value]) => `${label}: ${value}\n`).join('')}Text:\n${text}`,
        shown: {
          action: `Post 1 ${what} from "${account.alias}" ${where}`,
          facts: place,
          text,
          onCard: { facts: [...place, ['People', 'everyone who can read this channel']] },
        },
        cardTitle: isAnswer ? 'Post this answer in Teams?' : 'Post this in Teams?',
        kind: 'message',
        async run() {
          const pass = await graph.passFor(personId, account, POSTING_PERMISSIONS, 'Nothing was done.');
          try {
            const path = isAnswer ? `${messages}/${postId}/replies` : messages;
            const posted = await graph.request(pass, 'POST', path, { body: { contentType: 'html', content: teamsHtml(text) } });
            return {
              itemIds: [...itemIds, await idOf(posted)],
              text: `Microsoft accepted the ${what} from "${account.alias}" ${where}. That does not mean it was read.`,
            };
          } catch (error) {
            throw new ToolFailure(
              'Posting did not finish. The message may or may not have gone: look in the channel in Teams before trying again.',
              reasonOf(error),
            );
          }
        },
      };
    },
  };
}
