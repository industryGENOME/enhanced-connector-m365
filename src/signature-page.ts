import { html, raw } from 'hono/html';
import { warningAbout } from './accounts/clean-signature.js';
import { numberedHtml, picturePlaces } from './accounts/picture-places.js';
import { SIGNATURE_SCRIPT } from './accounts/signature-script.js';
import type { Signature } from './accounts/signature.js';
import { MAX_NAME, type Days, type SavedSignature } from './accounts/signatures.js';
import type { LinkedAccount } from './accounts/store.js';
import { EMAIL_STYLE } from './microsoft/mail-body.js';
import { card, layout } from './pages.js';

/** The signature that is open on the page, saved or not. */
export interface OpenSignature {
  name: string;
  /** The name it is saved under now. Without it, it is a new one. */
  replaces?: string;
  signature?: Signature;
  /** Links of pictures that were refused, by the number of the picture. They stay in their fields. */
  refusedLinks?: ReadonlyMap<number, string>;
  /** As they were saved or typed: they can be wrong still. */
  days?: Days;
}

/** What the page tells the person about what they just did. */
export interface Said {
  /** Why nothing was saved or changed. */
  problem?: string;
  /** Why it cannot be saved as it is, where that was not asked yet. */
  notYet?: string;
  removed?: string[];
  /** One of the words of `DONE`. */
  done?: string;
}

const DONE: Record<string, string> = {
  saved: 'Saved.',
  default: 'The default was changed.',
  removed: 'The signature was removed.',
  copied: 'The signature was copied, without any days.',
};

const pageOf = (alias: string, rest = '') => `/accounts/signature?alias=${encodeURIComponent(alias)}${rest}`;

const saidOf = ({ problem, notYet, removed = [], done = '' }: Said) => html`${
  Object.hasOwn(DONE, done) ? html`<p class="lead" role="status"><strong>${DONE[done]}</strong></p>` : ''
}${problem === undefined ? '' : html`<p class="problem" role="alert"><strong>Nothing was saved.</strong> ${problem}</p>`}${
  notYet === undefined ? '' : html`<p class="problem" role="alert"><strong>This cannot be saved yet.</strong> ${notYet}</p>`
}${
  removed.length === 0
    ? ''
    : html`<div class="taken" role="status"><p>Not allowed in a signature, and taken out:</p>
<ul>${removed.map((name) => html`<li>${name}</li>`)}</ul></div>`
}`;

const usedWhen = ({ isDefault, days }: Pick<SavedSignature, 'isDefault' | 'days'>, list: readonly SavedSignature[]) => {
  if (days) return `From ${days.first} to ${days.last} (${days.zone})`;
  if (!isDefault) return 'Only when chosen';
  return list.some((each) => each.days) ? 'Default: goes with every new email, except on the days of another' : 'Default: goes with every new email';
};

const listOf = (alias: string, list: readonly SavedSignature[]) => html`<div class="panel"><table>
<thead><tr><th scope="col">Signature</th><th scope="col">Used</th><th scope="col">Change</th></tr></thead>
<tbody>${list.map(
  ({ name, isDefault, days }, _, all) => html`<tr>
<td><strong>${name}</strong></td>
<td>${usedWhen({ isDefault, days }, all)}</td>
<td><form method="post" action="/accounts/signature" enctype="multipart/form-data"><input type="hidden" name="alias" value="${alias}"><input type="hidden" name="name" value="${name}"><div class="actions end"><a class="button" href="${pageOf(alias, `&name=${encodeURIComponent(name)}`)}">Open</a>${
    isDefault || days ? '' : html`<button class="button" name="answer" value="default">Make default</button>`
  }<button class="button" name="answer" value="remove" data-ask="Remove the signature &quot;${name}&quot; for good?">Remove</button></div></form></td>
</tr>`,
)}</tbody>
</table></div>`;

const copyForm = (alias: string, copies: readonly { alias: string; name: string }[]) => html`<form class="fields" method="post" action="/accounts/signature" enctype="multipart/form-data"><input type="hidden" name="alias" value="${alias}">
<div class="pair"><label>A signature of another account<select class="line" name="from">${copies.map(
  (each) => html`<option value="${each.alias}:${each.name}">${each.alias}: ${each.name}</option>`,
)}</select></label><button class="button low" name="answer" value="copy">Copy to "${alias}"</button></div></form>`;

const pictureFields = (signature: Signature, refusedLinks?: ReadonlyMap<number, string>) =>
  picturePlaces(signature).map(({ description, link, isThere }, index) => {
    const number = index + 1;
    return html`<fieldset><legend>Picture ${number}${isThere ? '' : html` <span class="problem">did not come along: choose a file for it, or take it out</span>`}</legend>
<div class="pair"><label>Description<input class="line" name="alt${number}" value="${description}" maxlength="300"></label><label>Link<input class="line" name="link${number}" value="${refusedLinks?.get(number) ?? link}" placeholder="https://"></label></div>
<div class="pair"><label>${isThere ? 'Another file for this place' : 'File for this place'}, PNG or JPG<input type="file" name="file${number}" accept="image/png,image/jpeg"></label><label class="check"><input type="checkbox" name="out${number}">Take this picture out</label></div></fieldset>`;
  });

const editor = (alias: string, { name, replaces, signature, refusedLinks, days }: OpenSignature, said: Said) => {
  const warning = signature && warningAbout(signature);
  return html`<form id="edit" class="fields" method="post" action="/accounts/signature#edit" enctype="multipart/form-data"><input type="hidden" name="alias" value="${alias}">${
    replaces === undefined ? '' : html`<input type="hidden" name="replaces" value="${replaces}">`
  }<textarea id="html" name="html" hidden></textarea>
<h2>${replaces === undefined ? 'New signature' : `Signature "${replaces}"`}</h2>
${saidOf(said)}
${warning === undefined ? '' : html`<p class="problem">${warning}</p>`}
<p id="note" class="problem" role="alert"></p>
<noscript><p class="problem">This page needs its own script to take a signature. Allow scripts for this address.</p></noscript>
<label>Name, at most ${MAX_NAME} characters<input class="line" name="name" value="${name}" maxlength="${MAX_NAME}"></label>
<div class="pair"><label>First day, for a promotional signature<input class="line" type="date" name="first" value="${days?.first ?? ''}"></label><label>Last day<input class="line" type="date" name="last" value="${days?.last ?? ''}"></label></div><input type="hidden" id="zone" name="zone" value="${days?.zone ?? ''}">
<p>From the first day to the last, both included, it goes out by itself in place of the default. The days are in this browser's time zone. Leave both empty for the default, and for one that is only used when chosen.</p>
<p id="hint">Paste the signature here, for example from Outlook. Then change the text in the box if you want to.</p>
<div class="panel email mail"><div id="box" contenteditable="true" role="textbox" aria-multiline="true" aria-label="Signature" aria-describedby="hint">${raw(signature ? numberedHtml(signature) : '')}</div>
</div>
${signature ? pictureFields(signature, refusedLinks) : ''}
<p>This is how it looks below an email:</p>
<div class="panel email mail"><div>The text of your email</div><br><div id="preview" inert></div></div>
<div class="actions"><button class="button primary" name="answer" value="save">Save</button><button class="button" id="look" name="answer" value="look">Check without saving</button><a class="button" href="${pageOf(alias)}">Leave without saving</a></div></form>`;
};

/** The signatures of one account, and the one that is open. It is the only page with a script. */
export function signaturePage(
  copyLabel: string,
  { alias, signInName }: LinkedAccount,
  {
    list,
    copies,
    open,
    said,
  }: { list: readonly SavedSignature[]; copies: readonly { alias: string; name: string }[]; open?: OpenSignature; said: Said },
) {
  return layout(
    copyLabel,
    `Signatures of "${alias}"`,
    html`<style>
.mail{${raw(EMAIL_STYLE)}}
.mail *{box-sizing:content-box}
#box{min-height:120px;outline-offset:8px}
#box img:not([src]){display:inline-block;min-width:80px;min-height:40px;outline:2px dashed #B42318}
h2{margin:0;font-size:20px;font-weight:700}
.taken ul{margin:4px 0 0;font-size:14px;color:#424A53;overflow-wrap:anywhere}
fieldset{margin:0;padding:12px 16px;border:1px solid #DDE1E6;border-radius:8px;display:flex;flex-direction:column;gap:12px;min-width:0}
legend{font-size:14px;font-weight:600}
.pair{flex-wrap:wrap;align-items:flex-end}
.pair label{min-width:220px}
.end{justify-content:flex-end}
</style>
<main class="wide"><div class="stack">
<div class="top"><div><h1>Signatures of "${alias}"</h1>
<p>The connector adds one to every new email it sends from ${signInName}: the default, or one with days on its days. A reply or a forward starts without one where the approval card shows it. Only you can change signatures here; Claude cannot, and it cannot read what is in them.</p></div>
<div class="actions">${list.length > 0 ? html`<a class="button" href="${pageOf(alias, '&new')}">New signature</a>` : ''}<a class="button" href="/accounts">Back to linked accounts</a></div></div>
${open ? '' : saidOf(said)}
${list.length > 0 ? listOf(alias, list) : html`<p>This account has no signature yet.</p>`}
${copies.length > 0 ? copyForm(alias, copies) : ''}
${open ? editor(alias, open, said) : ''}
</div></main>
<script>${raw(SIGNATURE_SCRIPT)}</script>`,
  );
}

/** Where a request to the page is larger than the connector takes. */
export const signatureTooLargePage = (copyLabel: string) =>
  card(
    copyLabel,
    'This is too large',
    html`<h1>This is too large</h1>
<p>Nothing was saved. Go back in the browser and use smaller pictures: at most 500 KB together.</p>`,
  );
