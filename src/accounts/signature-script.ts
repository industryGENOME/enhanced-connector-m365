import { createHash } from 'node:crypto';

/** The most a request to the signature page may hold. Every other address keeps the usual cap. */
export const MAX_SIGNATURE_REQUEST = 2 * 1024 * 1024;

/**
 * The one script of the connector's web pages, for the signature page alone. It hands what is pasted to the
 * connector, which cleans it and draws the page anew. It never writes page code itself, and calls no address: all it
 * can do is press the page's own buttons.
 */
export const SIGNATURE_SCRIPT = `'use strict';
const at = (id) => document.getElementById(id);
for (const button of document.querySelectorAll('[data-ask]')) {
  button.addEventListener('click', (event) => { if (!confirm(button.dataset.ask)) event.preventDefault(); });
}
const form = at('edit'), box = at('box');
if (form && box) {
  let pasted, mark, before;
  const say = (words) => { at('note').textContent = words; };
  const draw = () => at('preview').replaceChildren(...Array.from(box.childNodes, (node) => node.cloneNode(true)));
  const look = () => form.requestSubmit(at('look'));
  const bare = (words) => words.replace(/\\s+/g, '');
  const sizeOf = (value) => (typeof value === 'string' ? new Blob([value]).size : value.size);
  const read = (file) => new Promise((done, failed) => {
    const reader = new FileReader();
    reader.onload = () => done(reader.result);
    reader.onerror = failed;
    reader.readAsDataURL(file);
  });
  form.addEventListener('submit', (event) => {
    at('html').value = pasted ?? box.innerHTML;
    at('zone').value = Intl.DateTimeFormat().resolvedOptions().timeZone;
    let size = 20000;
    for (const [, value] of new FormData(form)) size += sizeOf(value) + 200;
    if (size > ${MAX_SIGNATURE_REQUEST}) {
      event.preventDefault();
      say('This is too large. Nothing was sent or saved. Use smaller pictures.');
    }
    if (mark) mark.remove();
    if (event.defaultPrevented && before) {
      box.replaceChildren(...before);
      draw();
    }
    pasted = mark = before = undefined;
  });
  box.addEventListener('input', draw);
  box.addEventListener('drop', (event) => {
    event.preventDefault();
    say('Nothing can be dropped here. Copy it and paste it instead.');
  });
  box.addEventListener('paste', async (event) => {
    const files = Array.from(event.clipboardData.files).filter(({ type }) => type.startsWith('image/'));
    let html = event.clipboardData.getData('text/html');
    // Plain words the browser puts in by itself.
    if (!html && files.length === 0) return;
    event.preventDefault();
    try {
      if (!html) {
        html = (await Promise.all(files.map(read))).map((source) => '<img src="' + source + '">').join('');
      } else if (files.length === 1 && html.match(/<img\\b/gi)?.length === 1 && !bare(html.replace(/<[^>]*>/g, ''))) {
        // One picture that was copied by itself: the file is that picture.
        const source = await read(files[0]);
        html = html.replace(/(<img\\b[^>]*?\\ssrc=)(?:"[^"]*"|'[^']*')/i, (all, start) => start + '"' + source + '"');
      }
    } catch {
      say('The picture could not be read. Nothing was pasted.');
      return;
    }
    // A picture copied on this page brings its number along, which stands for another picture here.
    const now = box.innerHTML;
    html = html.replace(/\\sdata-place="\\d+"/g, (number) => (now.includes(number.trim()) ? '' : number));
    const selection = getSelection();
    const range = selection.rangeCount > 0 ? selection.getRangeAt(0) : undefined;
    if (range && box.contains(range.commonAncestorContainer)) {
      before = Array.from(box.childNodes, (node) => node.cloneNode(true));
      const chosen = bare(selection.toString());
      if (chosen && chosen === bare(box.textContent)) range.selectNodeContents(box);
      const words = 'pasted-here-' + Math.random();
      mark = document.createTextNode(words);
      range.deleteContents();
      range.insertNode(mark);
      pasted = box.innerHTML.replace(words, () => html);
    } else {
      pasted = box.innerHTML + html;
    }
    look();
  });
  // A file for a picture is checked and shown at once.
  for (const chosen of form.querySelectorAll('input[type=file]')) chosen.addEventListener('change', look);
  draw();
}
`;

/** Lets this script run and no other. */
export const SIGNATURE_SCRIPT_SOURCE = `'sha256-${createHash('sha256').update(SIGNATURE_SCRIPT).digest('base64')}'`;
