import { Hono } from 'hono';
import { isFilesOnly, type Config } from '../config.js';
import { signaturePage, type OpenSignature, type Said } from '../signature-page.js';
import { cleaned, problemWithCleaned } from './clean-signature.js';
import { withPictureChanges, type PictureChange } from './picture-places.js';
import type { BrowserSession } from './session.js';
import { asSignature, pictureData, signatureHtml } from './signature.js';
import { DEFAULT_NAME, MAX_NAME } from './signatures.js';
import type { AccountStore, LinkedAccount } from './store.js';

export const SIGNATURE_PATH = '/accounts/signature';

/**
 * Where the signature page of this account is, or undefined where it has none: with sending off, for an account for
 * files alone, and for any name that is not an account of this copy. The links in the chat and the way there after a
 * sign-in come from here.
 */
export const signaturePathOf = ({ accounts, sendEnabled }: Pick<Config, 'accounts' | 'sendEnabled'>, alias: string): string | undefined =>
  sendEnabled && accounts.some((account) => account.alias === alias && !account.filesOnly)
    ? `${SIGNATURE_PATH}?alias=${encodeURIComponent(alias)}`
    : undefined;

/** The signature page: the only place a signature is seen, set or removed. */
export function signatureRoutes(config: Config, accounts: AccountStore, session: BrowserSession): Hono {
  const { copyLabel } = config;
  const app = new Hono();

  app.on(['GET', 'POST'], SIGNATURE_PATH, async (c) => {
    const person = await session.personOf(c);
    const isPost = c.req.method === 'POST';
    if (!person) {
      // The name alone goes along, so that the sign-in can lead back here.
      const wanted = isPost ? '' : (c.req.query('alias') ?? '');
      return c.redirect(signaturePathOf(config, wanted) ? `/accounts/link?signature=${encodeURIComponent(wanted)}` : '/accounts/link', 303);
    }
    const form: Record<string, unknown> = isPost ? await c.req.parseBody() : {};
    const field = (name: string) => (typeof form[name] === 'string' ? form[name] : '');
    const alias = isPost ? form.alias : c.req.query('alias');
    const linked = accounts.list(person);
    const account = linked.find((candidate) => candidate.alias === alias);
    // An account for files alone sends nothing, so it has no use for one. What is stored for it stays.
    if (!account || isFilesOnly(config, account.alias)) return c.redirect('/accounts', 303);

    const others = linked.filter((other) => other !== account);
    const storedAs = (of: LinkedAccount, name: string | undefined) => accounts.signaturesOf(of).find((each) => each.name === name);
    const show = (open?: OpenSignature, said: Said = {}) => {
      const list = accounts.signaturesOf(account);
      const copies = others.flatMap((other) => accounts.signaturesOf(other).map(({ name }) => ({ alias: other.alias, name })));
      const first: OpenSignature | undefined = list.length === 0 ? { name: DEFAULT_NAME } : undefined;
      return c.html(signaturePage(copyLabel, account, { list, copies, open: open ?? first, said }), said.problem === undefined ? 200 : 400);
    };
    const opened = (name: string | undefined): OpenSignature | undefined => {
      const found = storedAs(account, name);
      return found && { name: found.name, replaces: found.name, signature: asSignature(found.content), days: found.days };
    };

    if (!isPost) {
      const open = opened(c.req.query('name')) ?? (c.req.query('new') === undefined ? undefined : { name: '' });
      return show(open, { done: c.req.query('done') });
    }

    const back = (done: string, name?: string) => {
      const opening = name === undefined ? '' : `&name=${encodeURIComponent(name)}`;
      return c.redirect(`${SIGNATURE_PATH}?alias=${encodeURIComponent(account.alias)}${opening}&done=${done}`, 303);
    };
    const name = field('name');
    switch (form.answer) {
      case 'default': {
        const problem = await accounts.setDefaultSignature(person, account, name);
        return problem === undefined ? back('default') : show(undefined, { problem });
      }
      case 'remove': {
        const problem = await accounts.removeSignature(person, account, name);
        return problem === undefined ? back('removed') : show(undefined, { problem });
      }
      case 'copy': {
        const [from = '', ...rest] = field('from').split(':');
        const other = others.find((each) => each.alias === from);
        const found = other && storedAs(other, rest.join(':'));
        if (!found) return show(undefined, { problem: 'That signature is no longer there.' });
        const signature = asSignature(found.content);
        const html = signatureHtml(signature, pictureData(signature));
        // Mostly both are called "Default". Another name that is taken is refused, as for a new one.
        const suffix = ` (${from})`;
        const short = [...found.name].slice(0, MAX_NAME - suffix.length).join('').trimEnd();
        const free = storedAs(account, found.name) ? short + suffix : found.name;
        // Without its days, so that it does not start to go out by itself from this account as well.
        const copied = await accounts.saveSignature(person, account, { name: free, html });
        return 'problem' in copied ? show(undefined, copied) : back('copied');
      }
      case 'look':
      case 'save':
        break;
      default:
        return show(undefined, { problem: 'Press one of the buttons on this page.' });
    }

    // Cleaned when it is pasted and again when it is saved, whatever was done with it in between.
    const changes = new Map<string, PictureChange>();
    for (const key of Object.keys(form)) {
      const mark = /^alt(\d{1,4})$/.exec(key)?.[1];
      if (mark === undefined) continue;
      const file = form[`file${mark}`];
      changes.set(mark, {
        description: field(`alt${mark}`),
        link: field(`link${mark}`),
        isOut: form[`out${mark}`] !== undefined,
        // A browser sends an empty file where none was chosen.
        ...(file instanceof File && file.size > 0 ? { file: Buffer.from(await file.arrayBuffer()) } : {}),
      });
    }
    const pasted = cleaned(field('html'));
    const { html, problems, refusedLinks } = withPictureChanges(pasted, (mark) => changes.get(mark));
    const problem = problems.length > 0 ? problems.join(' ') : undefined;
    const clean = cleaned(html);
    const removed = [...new Set([...pasted.removed, ...clean.removed])];
    const replaces = field('replaces') || undefined;
    const days = { first: field('first'), last: field('last'), zone: field('zone') };
    const open: OpenSignature = { name, replaces, signature: clean.signature, refusedLinks, days };
    if (form.answer === 'look') {
      return show(open, { removed, notYet: problem ?? problemWithCleaned(clean) });
    }
    if (problem !== undefined) return show(open, { removed, problem });
    const done = await accounts.saveSignature(person, account, { name, replaces, html, days });
    if ('problem' in done) return show(open, { removed, problem: done.problem });
    // Something went on saving that was not named before, or the person is told once more.
    return removed.length > 0 ? show(opened(done.name), { removed, done: 'saved' }) : back('saved', done.name);
  });

  return app;
}
