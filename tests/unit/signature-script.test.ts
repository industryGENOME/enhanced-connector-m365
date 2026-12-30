import { runInNewContext } from 'node:vm';
import { expect, test } from 'vitest';
import { SIGNATURE_SCRIPT } from '../../src/accounts/signature-script.js';

type Listener = (event: FakeEvent) => unknown;
class FakeEvent {
  isStopped = false;
  get defaultPrevented() {
    return this.isStopped;
  }
  constructor(readonly clipboardData?: object) {}
  preventDefault() {
    this.isStopped = true;
  }
}

/** Just enough of a browser for the page's own script. The box keeps its page code as text, and throws when it is given any. */
class Part {
  value = '';
  textContent = '';
  dataset: Record<string, string> = {};
  shown: unknown[] = [];
  childNodes: { cloneNode: () => string }[] = [];
  readonly listeners = new Map<string, Listener>();
  constructor(public code = '') {}
  get innerHTML() {
    return this.code;
  }
  set innerHTML(_: string) {
    throw new Error('The page must not write page code');
  }
  addEventListener(type: string, listener: Listener) {
    this.listeners.set(type, listener);
  }
  replaceChildren(...children: unknown[]) {
    this.shown = children;
  }
  contains() {
    return true;
  }
  focus() {
    return undefined;
  }
  scrollIntoView() {
    return undefined;
  }
}

interface Selected {
  /** Where the caret is in the page code of the box. Without it nothing is selected. */
  at?: number;
  /** Where the selection ends. */
  to?: number;
  isAll?: boolean;
  confirms?: boolean;
}

function openPage(code: string, { at, to = at, isAll = false, confirms = true }: Selected = {}) {
  const box = new Part(code);
  const parts: Record<string, Part> = { box, preview: new Part(), html: new Part(), note: new Part(), look: new Part(), zone: new Part() };
  const files = [new Part()];
  const remove = new Part();
  remove.dataset = { ask: 'Remove it?' };
  const submitted: string[] = [];
  const submit = () => {
    const event = new FakeEvent();
    form.listeners.get('submit')?.(event);
    // The days of a signature are in the time zone of this browser.
    expect(parts.zone?.value).toBe(Intl.DateTimeFormat().resolvedOptions().timeZone);
    if (!event.isStopped) submitted.push(parts.html?.value ?? '');
  };
  const form = Object.assign(new Part(), { requestSubmit: submit, querySelectorAll: () => files });
  parts.edit = form;
  let whole = false;
  const range = {
    commonAncestorContainer: box,
    selectNodeContents: () => (whole = true),
    deleteContents: () => (box.code = whole ? '' : box.code.slice(0, at) + box.code.slice(to)),
    insertNode: ({ words }: { words: string }) => {
      const start = whole ? 0 : (at ?? 0);
      box.code = whole ? words : box.code.slice(0, start) + words + box.code.slice(start);
    },
  };
  box.childNodes = [{ cloneNode: () => `copy of ${box.code}` }];
  // It is given back copies of its own parts, never page code.
  box.replaceChildren = (...copies) => (box.code = copies.join('').replace('copy of ', ''));
  box.textContent = 'all words';
  runInNewContext(SIGNATURE_SCRIPT, {
    document: {
      getElementById: (id: string) => parts[id] ?? null,
      querySelectorAll: () => [remove],
      createTextNode: (words: string) => ({ words, remove: () => (box.code = box.code.replace(words, '')) }),
    },
    getSelection: () => ({ rangeCount: at === undefined ? 0 : 1, getRangeAt: () => range, toString: () => (isAll ? 'all words' : '') }),
    confirm: () => confirms,
    Blob,
    FormData: class {
      *[Symbol.iterator]() {
        yield ['html', parts.html?.value ?? ''];
      }
    },
    FileReader: class {
      result = '';
      onload = () => undefined;
      readAsDataURL({ name }: { name: string }) {
        this.result = `data:image/png;base64,${name}`;
        setTimeout(() => this.onload());
      }
    },
  });
  const paste = async (html: string, pasted: { name: string; type: string }[] = [], type = 'paste') => {
    const event = new FakeEvent({ files: pasted, getData: (kind: string) => (kind === 'text/html' ? html : '') });
    await box.listeners.get(type)?.(event);
    return event.isStopped;
  };
  return { box, parts, submitted, submit, paste, remove, file: files[0] };
}

test('J5-1: what is pasted goes to the connector as it is, at the place of the caret, and is never drawn by the page', async () => {
  const page = openPage('<p>one two</p>', { at: 7 });
  expect(await page.paste('<b onclick="x">$& new</b>')).toBe(true);
  expect(page.submitted).toEqual(['<p>one <b onclick="x">$& new</b>two</p>']);
  const none = openPage('<p>one</p>');
  await none.paste('<i>two</i>');
  expect(none.submitted).toEqual(['<p>one</p><i>two</i>']);
  const all = openPage('<table>old</table>', { at: 7, isAll: true });
  await all.paste('<i>new</i>');
  expect(all.submitted).toEqual(['<i>new</i>']);
});

test('J5-1: plain words are left to the browser, and nothing can be dropped in', async () => {
  const page = openPage('<p>one</p>', { at: 3 });
  expect(await page.paste('')).toBe(false);
  expect(await page.paste('<b>x</b>', [], 'drop')).toBe(true);
  expect(page.submitted).toEqual([]);
  expect(page.parts.note?.textContent).toContain('paste');
});

test('J5-1: a picture the browser hands over as a file goes along', async () => {
  const file = [{ name: 'AAAA', type: 'image/png' }];
  const alone = openPage('');
  await alone.paste('', file);
  expect(alone.submitted).toEqual(['<img src="data:image/png;base64,AAAA">']);
  const copied = openPage('');
  await copied.paste('<!--StartFragment--><img src="https://x.sample.test/a.png" alt="a"><!--EndFragment-->', file);
  expect(copied.submitted).toEqual(['<!--StartFragment--><img src="data:image/png;base64,AAAA" alt="a"><!--EndFragment-->']);
  // Beside words it may be a picture of the whole, which belongs in no place.
  const beside = openPage('');
  await beside.paste('words <img src="https://x.sample.test/a.png">', file);
  expect(beside.submitted).toEqual(['words <img src="https://x.sample.test/a.png">']);
});

test('J5-1: the preview follows every change, and saving sends what is in the box now', () => {
  const page = openPage('<p>one</p>');
  expect(page.parts.preview?.shown).toEqual(['copy of <p>one</p>']);
  page.box.code = '<p>changed</p>';
  page.box.listeners.get('input')?.(new FakeEvent());
  expect(page.parts.preview?.shown).toEqual(['copy of <p>changed</p>']);
  page.submit();
  expect(page.submitted).toEqual(['<p>changed</p>']);
  // A file chosen for a place is shown at once.
  page.file?.listeners.get('change')?.(new FakeEvent());
  expect(page.submitted).toHaveLength(2);
});

test('J5-2: what is too large for the connector is not sent, and the box stays as it was', async () => {
  const page = openPage('<p>one</p>', { at: 3 });
  await page.paste('x'.repeat(2 * 1024 * 1024));
  expect(page.submitted).toEqual([]);
  expect(page.box.code).toBe('<p>one</p>');
  expect(page.parts.note?.textContent).toContain('too large');
  page.submit();
  expect(page.submitted).toEqual(['<p>one</p>']);
});

test('J5-2: what a paste that is too large would have replaced is put back', async () => {
  for (const selected of [{ at: 3, to: 6 }, { at: 3, isAll: true }]) {
    const page = openPage('<p>one two</p>', selected);
    await page.paste('x'.repeat(2 * 1024 * 1024));
    expect(page.submitted).toEqual([]);
    expect(page.box.code).toBe('<p>one two</p>');
    expect(page.parts.preview?.shown).toEqual(['copy of <p>one two</p>']);
  }
});

test('J5-1: a picture copied on the page does not bring along a number that is in use', async () => {
  const copied = '<img data-place="1" alt="b">';
  const page = openPage('<img data-place="1" alt="a">');
  await page.paste(copied);
  expect(page.submitted).toEqual(['<img data-place="1" alt="a"><img alt="b">']);
  // One that was cut out and is put back keeps it.
  const moved = openPage('<p>one</p>');
  await moved.paste(copied);
  expect(moved.submitted).toEqual([`<p>one</p>${copied}`]);
});

test('J5-1: removing asks first', () => {
  for (const confirms of [true, false]) {
    const event = new FakeEvent();
    openPage('', { confirms }).remove.listeners.get('click')?.(event);
    expect(event.isStopped).toBe(!confirms);
  }
});
