import { html } from 'hono/html';
import { fileButtons, fileCardEnd, onThePage, runningTitle, whereToLook } from './guardrails/file-card.js';
import { doingButton, REQUEST_MINUTES, timeIn, unanswered, warningOf, type ChangeAsked, type PageRequest, type RequestKind, type RequestState } from './guardrails/requests.js';
import type { CardContent } from './guardrails/shown.js';
import { askedOf, card, factLine } from './pages.js';

const TITLES: Record<RequestKind, string> = { email: 'Send this email?', invite: 'Send this invite?', message: 'Send this message?' };

/**
 * What the page says once the request does not wait any more. The first sentence is its title. The words of `sending`
 * are not settled.
 */
const ENDS: Record<Exclude<RequestState, 'waiting'>, string> = {
  sending: 'Being sent. You pressed a button on this page already. This takes a moment.',
  sent: 'Sent. Microsoft accepted it. That does not mean it was delivered.',
  'not-sent': 'Not sent. Nothing was saved.',
  withdrawn: 'Not sent. This was called off in the chat.',
  expired: 'Not sent, and nothing was saved. The time was up. Ask Claude for it again if you still want it.',
  unsure: 'Sending did not finish. Look in Sent Items or the calendar before you try again.',
};
const GONE = 'This approval is not there any more. Ask Claude for it again if you still want it.';
const SIGN_IN = 'Sign in to see what is waiting for you. You come back here by yourself.';

function parted(words: string): [title: string, rest: string] {
  const at = words.indexOf('. ');
  return [words.slice(0, at), words.slice(at + 2)];
}

/** To someone who is not signed in. It is the same whether there is a request or not. */
export function requestSignInPage(copyLabel: string, link: string | undefined) {
  const [title, rest] = parted(SIGN_IN);
  const target = link === undefined ? '/accounts/link' : `/accounts/link?approval=${link}`;
  return card(copyLabel, title, html`<h1>${title}</h1>\n<p>${rest}</p>\n<div><a class="button primary" href="${target}">Sign in</a></div>`, false);
}

/** Where there is none for this person. The same words whatever the reason. */
export function requestGonePage(copyLabel: string) {
  const [title, rest] = parted(GONE);
  return card(copyLabel, title, html`<h1>${title}</h1>\n<p>${rest}</p>`);
}

/** From whom, in the word that the card has for it: nothing goes out from an account where files change. */
const fromLabel = ({ fileChange }: ChangeAsked) => (whereToLook(fileChange) === undefined ? 'Account' : 'From');

/** What became of a change, in the words of its card. Where the connector says more of it, that takes the place of them. */
function changeEnd({ fileChange, count }: ChangeAsked, { state, result }: PageRequest): { title: string; detail: string } {
  const end = (how: string) => fileCardEnd(fileChange, how, count);
  const instead = (how: string) => ({ ...end(how), ...(result?.onPage === undefined ? {} : { detail: result.onPage }) });
  switch (state) {
    case 'sending':
      return { title: runningTitle(fileChange), detail: 'You pressed a button on this page already. This takes a moment.' };
    case 'sent':
      return { ...end('sent'), detail: [onThePage(end('sent').detail), result?.onPage].filter(Boolean).join(' ') };
    case 'withdrawn':
      return { ...end('discarded'), detail: 'Nothing was done. This was called off in the chat.' };
    case 'expired':
      return { ...end('expired'), detail: 'Nothing was done. The time was up. Ask Claude for it again if you still want it.' };
    default:
      return instead(state === 'unsure' ? 'sending' : 'discarded');
  }
}

function endedChangePage(copyLabel: string, request: PageRequest, change: ChangeAsked) {
  const { title, detail } = changeEnd(change, request);
  return card(
    copyLabel,
    title,
    html`<h1>${title}</h1>
${factLine({ value: detail })}
${factLine({ label: fromLabel(change), value: request.sender })}`,
    true,
    request.state === 'sending',
  );
}

/** All that the card shows, from the same content and in the same order, with its two buttons. */
const changeAsked = (change: ChangeAsked, { from, people, warning, subject, facts, texts = [], files = [] }: CardContent, link: string) => {
  const { send, discard } = fileButtons(change.fileChange);
  return html`${warning ? factLine({ value: warning, isWarning: true }) : ''}
${factLine({ label: fromLabel(change), value: from })}
${people.map(({ label, list }) => factLine({ label: `${label} (${list.length})`, value: list.map(({ name, isOutside }) => `${name}${isOutside ? ' (outside)' : ''}`).join(', ') }))}
${subject === undefined ? '' : factLine({ label: 'Subject', value: subject || '(empty)' })}
${facts.map(([label, value]) => factLine({ label, value }))}
${texts.map(({ label, text }) => html`${factLine({ label, value: '' })}
<div class="panel email asis">${text || '(empty)'}</div>
`)}
${files.length === 0 ? '' : html`<p><strong>Files (${files.length})</strong></p>`}
${files.map(
  ({ name, size, source, address }) => html`<p style="overflow-wrap:anywhere"><strong>${name}</strong> ${size}, ${source}${address === undefined ? '' : html` <a href="${address}" target="_blank" rel="noopener noreferrer">Open</a>`}</p>
`,
)}
<form method="post" action="/approvals/${link}"><div class="actions"><button class="button primary" name="answer" value="send">${send}</button><button class="button" name="answer" value="dont-send">${discard}</button></div></form>`;
};

function endedPage(copyLabel: string, { state, sender, result }: PageRequest, usual: string) {
  const [title, rest] = parted(usual);
  // Where it was not sent for a reason of its own, that takes the place of the usual words: a draft may stay after all.
  // Not settled.
  const isInstead = state === 'not-sent' && result?.onPage !== undefined;
  return card(
    copyLabel,
    title,
    html`<h1>${title}</h1>
${isInstead ? '' : html`<p>${rest}</p>`}${result?.onPage === undefined ? '' : factLine({ value: result.onPage })}
${factLine({ label: 'From', value: sender })}`,
    true,
    state === 'sending',
  );
}

/**
 * The approval page: everything that would be sent, or what came of it. Names, subjects and texts are other
 * people's words and go in as text. Only `look` is HTML, which the connector made itself. No script: it loads itself anew.
 */
export function requestPage(copyLabel: string, request: PageRequest) {
  const { state, content, kind, change, link, until, zone } = request;
  if (state !== 'waiting') return change ? endedChangePage(copyLabel, request, change) : endedPage(copyLabel, request, ENDS[state]);
  if (!content) return requestGonePage(copyLabel);
  const title = change?.title ?? (kind ? TITLES[kind] : 'Send this?');
  const warning = warningOf(request);
  return card(
    copyLabel,
    title,
    html`<h1>${title}</h1>
<p class="lead">Claude prepared this. Nothing is ${change ? 'done' : 'sent'} until you press ${doingButton(request)}. It ends at ${timeIn(until, zone)}.</p>
<p>It is good for ${REQUEST_MINUTES} minutes. ${unanswered(request)}</p>
${warning === undefined ? '' : html`<p class="problem">${warning}</p>`}
${'from' in content ? change && changeAsked(change, content, link) : askedOf(content, link)}`,
    true,
    // With more than 1 MB of pictures it would load all of them anew each time.
    !('pictures' in content && content.pictures?.isTooLargeForCard),
  );
}
