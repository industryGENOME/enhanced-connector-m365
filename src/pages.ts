import { html, raw } from 'hono/html';
import type { LinkedAccount } from './accounts/store.js';
import { CONNECTOR_NAME, isFilesOnly, savesFiles, type Config } from './config.js';
import { isUsable, type Page } from './guardrails/approvals.js';
import type { Fact } from './guardrails/shown.js';
import { ownWords } from './guardrails/untrusted.js';

type Html = ReturnType<typeof html>;

// Words and look come from the signed-off Gate 2 board. Its web font is left out so these pages
// load nothing from another site, and there is no script: every control is a link or a form. The one page with a
// script of its own is the signature page.
// `reloads` is for the approval page of a copy with the card alone, while something is still to come.
export const layout = (copyLabel: string, title: string, main: Html, isSignedIn = true, reloads = false) => html`<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">${reloads ? html`<meta http-equiv="refresh" content="30">` : ''}
<title>${title}</title>
<style>
*{box-sizing:border-box}
body{margin:0;font-family:Inter,system-ui,sans-serif;color:#1F2328;background:#F6F7F9}
header{display:flex;flex-wrap:wrap;gap:8px;align-items:center;justify-content:space-between;padding:16px 48px;background:#FFF;border-bottom:1px solid #DDE1E6;font-size:13px;color:#57606A}
header b{font-size:15px;font-weight:600;color:#1F2328}
header b span{font-weight:400;color:#57606A}
main{padding:56px 16px;display:flex;justify-content:center}
.card{width:100%;max-width:560px;background:#FFF;border:1px solid #DDE1E6;border-radius:8px;padding:32px;display:flex;flex-direction:column;gap:20px}
h1{margin:0;font-size:24px;font-weight:700}
p{margin:0;font-size:14px;color:#57606A}
p.lead{font-size:15px;color:#424A53}
form{margin:0}
.account{display:flex;width:100%;align-items:center;gap:14px;min-height:64px;padding:12px 16px;border:1px solid #C9CED4;border-radius:8px;background:#FFF;color:#1F2328;font:inherit;text-align:left;cursor:pointer}
.account span{display:flex;flex-direction:column;gap:2px;flex:1;font-size:13px;color:#57606A}
.account strong{font-size:15px;font-weight:600;color:#1F2328}
.account em{font-style:normal;font-size:13px;font-weight:600;color:#1D4ED8}
.account em.linked{color:#1A7F37}
.button{display:inline-flex;align-items:center;min-height:44px;padding:0 20px;border-radius:6px;border:1px solid #C9CED4;background:#FFF;color:#1F2328;font-family:inherit;font-size:14px;font-weight:600;text-decoration:none;cursor:pointer}
.primary{background:#1D4ED8;border-color:#1D4ED8;color:#FFF}
.danger{background:#B42318;border-color:#B42318;color:#FFF}
.actions{display:flex;flex-wrap:wrap;gap:12px}
main.wide{display:block;padding:40px 48px;position:relative}
.stack{display:flex;flex-direction:column;gap:24px}
.wide h1{font-size:28px}
.top{display:flex;flex-wrap:wrap;gap:24px;align-items:flex-end;justify-content:space-between}
.top p{font-size:15px;max-width:720px;margin-top:8px}
.panel{background:#FFF;border:1px solid #DDE1E6;border-radius:8px;overflow-x:auto}
.empty{padding:48px;display:flex;flex-direction:column;align-items:center;gap:16px;text-align:center}
.empty strong{font-size:18px;font-weight:600}
.empty p{max-width:460px}
.panel:not(.email) table{width:100%;min-width:640px;border-collapse:collapse;table-layout:fixed;font-size:14px;text-align:left}
.panel:not(.email) th{padding:12px 20px;background:#F0F2F5;font-size:13px;font-weight:600;color:#424A53}
.panel:not(.email) td{padding:16px 20px;border-top:1px solid #E6E9ED;color:#424A53;overflow-wrap:anywhere}
.panel:not(.email) :is(th,td):last-child{text-align:right}
.who{display:flex;align-items:center;gap:12px}
.who span{display:flex;flex-direction:column;font-size:13px;color:#57606A}
.who strong{font-size:14px;color:#1F2328}
.switch{display:flex;align-items:center;gap:10px;min-height:44px;padding:0;border:0;background:none;color:#1F2328;font:inherit;cursor:pointer}
.switch i{width:22px;height:22px;border:1px solid #6E7781;border-radius:4px;background:#FFF;color:#FFF;font-style:normal;line-height:20px;text-align:center}
.switch[aria-checked=true] i{background:#1D4ED8;border-color:#1D4ED8}
.switch[aria-checked=true] i::before{content:"✓"}
.behind{opacity:.35}
.fields{display:flex;flex-direction:column;gap:16px}
.fields label{display:flex;flex-direction:column;gap:6px;flex:1;min-width:0;font-size:13px;font-weight:600;color:#424A53}
.fields label.check{flex-direction:row;align-items:center;min-height:44px}
.fields textarea,.fields .line{width:100%;min-height:44px;padding:10px 12px;border:1px solid #6E7781;border-radius:6px;background:#FFF;color:#1F2328;font-family:inherit;font-size:14px}
.pair{display:flex;gap:12px}
.problem{color:#B42318}
.email{padding:16px;color:#1F2328;font-size:14px;overflow-wrap:anywhere}
.email p{margin:1em 0;font-size:inherit;color:inherit}
.asis{white-space:pre-wrap}
.dialog{position:absolute;top:120px;left:0;right:0;margin:0 auto;width:calc(100% - 32px);max-width:520px;background:#FFF;border:1px solid #DDE1E6;border-radius:8px;box-shadow:0 12px 32px rgba(0,0,0,.18);padding:28px;display:flex;flex-direction:column;gap:16px}
.dialog h2{margin:0;font-size:20px;font-weight:700}
.dialog p{color:#424A53;overflow-wrap:anywhere}
.dialog .actions{justify-content:flex-end}
</style>
</head>
<body>
<header><b>${CONNECTOR_NAME} <span>· ${copyLabel}</span></b>${isSignedIn ? html`<span>Signed in as the Claude user linking accounts</span>` : ''}</header>
${main}
</body>
</html>`;

export const card = (copyLabel: string, title: string, content: Html, isSignedIn?: boolean, reloads?: boolean) =>
  layout(
    copyLabel,
    title,
    html`<main><div class="card">
${content}
</div></main>`,
    isSignedIn,
    reloads,
  );

const microsoftIcon = html`<svg width="20" height="20" viewBox="0 0 20 20" role="img" aria-label="Microsoft"><rect x="0" y="0" width="9" height="9" fill="#F25022"/><rect x="11" y="0" width="9" height="9" fill="#7FBA00"/><rect x="0" y="11" width="9" height="9" fill="#00A4EF"/><rect x="11" y="11" width="9" height="9" fill="#FFB900"/></svg>`;

/**
 * Board screen 2. `redirectHost` is where Claude's request returns to; the line naming it is left out when
 * the person came from the Linked accounts page, because Claude is then not asking.
 */
export const chooseAccountPage = (config: Config, redirectHost: string | undefined, linkedAliases: string[]) =>
  card(
    config.copyLabel,
    'Link a Microsoft account',
    html`<h1>Link a Microsoft account</h1>
${redirectHost ? html`<p class="lead">Claude is asking to connect. When you finish, you return to <strong>${redirectHost}</strong>.</p>` : ''}
<p>Choose the account to link. Each account keeps its own name, which Claude uses in every request.</p>
${config.accounts.map(
  ({ alias, label }) => html`<form method="post" action="/connect/sign-in"><button class="account" name="alias" value="${alias}">${microsoftIcon}
<span><strong>${label}</strong>Name in Claude: ${alias}</span>${
    linkedAliases.includes(alias) ? html`<em class="linked">Linked · sign in again</em>` : html`<em>Link</em>`
  }</button></form>`,
)}
<p>Next you sign in on Microsoft's own page. Microsoft asks you to approve what the connector may do for this account.</p>
<div><a class="button" href="/connect/cancel">Cancel</a></div>`,
  );

/** Board screen 6, first card. */
export const wrongAccountPage = (copyLabel: string) =>
  card(
    copyLabel,
    "This account can't be linked",
    html`<h1>This account can't be linked</h1>
<p>The personal Microsoft account you signed in with is not the one set up for this connector. No account was linked.</p>
<div class="actions"><a class="button primary" href="/connect">Try another account</a><a class="button" href="/accounts">Back to linked accounts</a></div>`,
  );

/** Board screen 6, second card. The button is left out only when no request is left to retry. */
export const notFinishedPage = (copyLabel: string, canRetry: boolean) =>
  card(
    copyLabel,
    'Sign-in did not finish',
    html`<h1>Sign-in didn't finish</h1>
<p>Microsoft didn't complete the sign-in, or you cancelled it. No account was linked. Return to Claude and press Connect to try again.</p>
${canRetry ? html`<div><a class="button primary" href="/connect">Try again</a></div>` : ''}`,
  );

/** Board screen 7. */
export const refusedRequestPage = (copyLabel: string) =>
  card(
    copyLabel,
    "This request can't be used",
    html`<h1>This request can't be used</h1>
<p>It has expired, or it didn't come from Claude in the expected form. No account was linked. Return to Claude and press Connect to try again.</p>`,
  );

/** The full page to someone who is not signed in. It says nothing of what the link was for. */
export const approvalSignInPage = (copyLabel: string) =>
  card(
    copyLabel,
    'Sign in first',
    html`<h1>Sign in first</h1>
<p>Sign in with a linked Microsoft account to use this page. Then open the link in Claude again.</p>
<div><a class="button primary" href="/accounts/link">Sign in</a></div>`,
  );

/** After Sign out. The button leads on to Microsoft; the page does not go there by itself. */
export const signedOutPage = (copyLabel: string) =>
  card(
    copyLabel,
    'You are signed out',
    html`<h1>You are signed out</h1>
<p>This browser can no longer open your linked accounts. Nothing was unlinked: your accounts, signatures and read-only settings are as they were, and Claude goes on working.</p>
<div><a class="button primary" href="/accounts/link">Sign in</a></div>`,
    false,
  );

/** When the vault does not delete the sign-in of an account that was to be unlinked. */
export const stillLinkedPage = (copyLabel: string, alias: string) =>
  card(
    copyLabel,
    'The account is still linked',
    html`<h1>The account is still linked</h1>
<p>The place where its sign-in is kept did not answer, so "${alias}" was not unlinked. Its signatures and settings are as they were. Try again in a few minutes.</p>
<div><a class="button primary" href="/accounts">Back to Linked accounts</a></div>`,
  );

/** The full page where there is none for this person. The same words whatever the reason. */
export const noApprovalPage = (copyLabel: string) =>
  card(
    copyLabel,
    "This page can't be used",
    html`<h1>This page can't be used</h1>
<p>It has ended, or it isn't yours. Return to Claude and ask again if you still want this done.</p>`,
  );

const approvalResult = ({ status, result }: Page): { title: string; text: string; named?: string } => {
  if (status === 'sending') return { title: 'Being sent', text: 'You pressed a button on this page already. This takes a moment.' };
  if (!result) return { title: 'This page has expired', text: 'Nothing was sent. Return to Claude and ask again if you still want this done.' };
  if (result.outcome === 'declined') return { title: 'Not sent', text: 'Nothing was sent and nothing was saved.' };
  return { title: result.outcome === 'done' ? 'Sent' : 'This did not finish', text: ownWords(result.text), named: result.named };
};

export const factLine = ({ label, value, isWarning = false }: Fact) =>
  html`<p${isWarning ? raw(' class="problem"') : ''} style="overflow-wrap:anywhere">${label ? html`<strong>${label}:</strong> ` : ''}${value}</p>`;

/** Everything that a Send covers, with its buttons: the same on both approval pages. `id` is what the page's address ends with. */
export const askedOf = ({ facts, text, look, note, earlier, written }: Omit<NonNullable<Page['asks']>, 'args'>, id: string) =>
  html`${facts.map(factLine)}
${look === undefined ? html`<div class="panel email asis">${text}</div>` : html`<div class="panel email">${raw(look)}</div>`}${note === undefined ? '' : html`\n<p>${note}</p>`}
${
  earlier === undefined
    ? ''
    : html`<p>Below that goes the earlier message, shown here as text only:</p>
<div class="panel email asis">${earlier}</div>`
}
${written.map(
  (file) => html`<p style="overflow-wrap:anywhere"><strong>${file.name}</strong>, a file that Claude wrote:</p>
<div class="panel email asis">${file.text}</div>
`,
)}
<form method="post" action="/approvals/${id}"><div class="actions"><button class="button primary" name="answer" value="send">Send</button><button class="button" name="answer" value="dont-send">Don't send</button></div></form>`;

/**
 * The full page for a message too long for the box, or with a text file that Claude wrote: everything the box would
 * show and the whole text of each such file, or what came of it.
 */
export function approvalPage(copyLabel: string, page: Page) {
  if (!isUsable(page) || !page.asks) {
    const { title, text, named } = approvalResult(page);
    return card(copyLabel, title, html`<h1>${title}</h1>\n${factLine({ label: 'From', value: page.sender })}\n<p>${text}</p>${named === undefined ? '' : factLine({ value: named })}`);
  }
  return card(
    copyLabel,
    'Send this?',
    html`<h1>Send this?</h1>
<p class="lead">Claude is asking to do this. Nothing is sent until you press Send.</p>
${askedOf(page.asks, page.id)}`,
  );
}

/** The signature column is there only where emails can be sent, and its button only for an account that can send. */
const accountTable = (config: Config, accounts: LinkedAccount[]) => html`<div class="panel"><table>
<thead><tr><th scope="col">Account</th><th scope="col">Microsoft sign-in</th><th scope="col">Changes allowed</th>${config.sendEnabled ? html`<th scope="col">Signatures</th>` : ''}<th scope="col">Remove</th></tr></thead>
<tbody>${accounts.map(
  ({ alias, type, signInName, readOnly }) => html`<tr>
<td><div class="who">${microsoftIcon}<span><strong>${alias}</strong>${type === 'work' ? 'Work account' : 'Personal account'}${isFilesOnly(config, alias) ? ' · OneDrive files only' : ''}</span></div></td>
<td>${signInName}</td>
<td><form method="post" action="/accounts/read-only"><input type="hidden" name="alias" value="${alias}"><button class="switch" role="switch" aria-checked="${readOnly ? 'true' : 'false'}" name="readOnly" value="${readOnly ? 'off' : 'on'}"><i aria-hidden="true"></i>Read-only ${readOnly ? 'on' : 'off'}</button></form></td>
${config.sendEnabled ? html`<td>${isFilesOnly(config, alias) ? 'Not used' : html`<a class="button" href="/accounts/signature?alias=${encodeURIComponent(alias)}">Set or change</a>`}</td>` : ''}<td><a class="button" href="/accounts/unlink?alias=${encodeURIComponent(alias)}">Unlink</a></td>
</tr>`,
)}</tbody>
</table></div>`;

const signOut = (config: Config) =>
  savesFiles(config) ? html`<form method="post" action="/accounts/sign-out"><button class="button">Sign out</button></form>` : '';

/** Board screen 3, and screen 5 when nothing is linked. */
export const linkedAccountsPage = (config: Config, accounts: LinkedAccount[]) =>
  layout(
    config.copyLabel,
    'Linked accounts',
    accounts.length === 0
      ? html`<main class="wide"><div class="stack">
<h1>Linked accounts</h1>
<div class="panel empty"><strong>No accounts linked yet</strong>
<p>Link an account so Claude can work with it. Every tool except the account list refuses until an account is linked.</p>
<a class="button primary" href="/accounts/link">Link an account</a>${signOut(config)}</div>
</div></main>`
      : html`<main class="wide"><div class="stack">
<div class="top"><div><h1>Linked accounts</h1>
<p>Claude reaches these accounts through this connector. Read-only stops every change for that account. Only you can switch it here; Claude cannot.</p></div>
${savesFiles(config) ? html`<div class="actions"><a class="button primary" href="/accounts/link">Link another account</a>${signOut(config)}</div>` : html`<a class="button primary" href="/accounts/link">Link another account</a>`}</div>
${accountTable(config, accounts)}
<p>Names are set when an account is linked and cannot be renamed. This copy offers ${config.accounts.map(({ alias }) => alias).join(' and ')}.</p>
</div></main>`,
  );

const signInGone = ({ signInPurgedAfterDays: days }: Config) =>
  days ? `The stored sign-in is removed now and purged after ${days} days.` : 'The stored sign-in is deleted.';

/** Board screen 4: the confirm, over the page it was opened from, which cannot be used meanwhile. */
export const unlinkPage = (config: Config, accounts: LinkedAccount[], { alias, signInName }: LinkedAccount) =>
  layout(
    config.copyLabel,
    `Unlink "${alias}"?`,
    html`<main class="wide">
<div class="stack behind" inert aria-hidden="true"><h1>Linked accounts</h1>
${accountTable(config, accounts)}</div>
<div class="dialog" role="dialog" aria-labelledby="unlink-title"><h2 id="unlink-title">Unlink "${alias}"?</h2>
<p>Claude will no longer reach ${signInName}. ${signInGone(config)} ${config.sendEnabled ? 'Its signatures are deleted. ' : ''}Nothing in the mailbox changes. You can link it again later.</p>
<div class="actions"><a class="button" href="/accounts">Keep it</a><form method="post" action="/accounts/unlink"><button class="button danger" name="alias" value="${alias}">Unlink</button></form></div></div>
</main>`,
  );
