import { createHash } from 'node:crypto';
import { ATTRIBUTE_NAMES, STYLE_NAMES, TAGS } from './accounts/clean-signature.js';

export const CARD_TYPE = 'text/html;profile=mcp-app';
/** Where the card finds its one-time value: in the part of the answer that is not meant for Claude. */
export const KEY_FIELD = 'cec/key';
export const CARD_SHOW = 'cec_card_show';
export const CARD_PRESS = 'cec_card_press';
/** Names every place: what the card was about is not kept. */
export const WHERE_TO_LOOK =
  'Check Sent Items and Drafts for an email, the calendar for an invite, or Teams for a message, before you try again.';

/** Stands in the page for its own mark. */
const MARK_PLACE = '(mark)';

/**
 * The approval card before its mark is put in: one page with no outside part, which Claude's app draws in the chat. It speaks the MCP Apps
 * protocol (2026-01-26) directly, and is the same for everyone: what it shows it asks the connector for.
 *
 * Its script could press Send, so nothing that comes in may ever become page code: `el` below is the only way anything
 * is drawn, with tag and class names written here or, for a signature, in the lists it was cleaned with. Everything
 * else goes in as text.
 */
export const CARD_PAGE = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Approval card</title>
<style>
:root{color-scheme:light dark;--bg:var(--color-background-primary,light-dark(#fff,#30302e));--soft:var(--color-background-secondary,light-dark(#f5f4ed,#262624));--ink:var(--color-text-primary,light-dark(#141413,#faf9f5));--dim:var(--color-text-secondary,light-dark(#3d3d3a,#c2c0b6));--line:var(--color-border-tertiary,light-dark(#dedcd1,#4a4a46));--warn:var(--color-text-warning,light-dark(#5a4815,#d1a041));--warnbg:var(--color-background-warning,light-dark(#f6eedf,#483a0f))}
*{box-sizing:border-box}
body{margin:0;background:transparent;color:var(--ink);font:15px/1.5 var(--font-sans,system-ui),system-ui,sans-serif}
main{background:var(--bg);border:1px solid var(--line);border-radius:12px;overflow:hidden}
section{padding:14px 18px;border-top:1px solid var(--line)}section:first-child{border-top:0}
h1{font-size:17px;line-height:1.3;margin:0}p{margin:8px 0 0}
dl{margin:0;display:grid;grid-template-columns:84px minmax(0,1fr);gap:4px 10px;font-size:14px}dt{color:var(--dim)}dd{margin:0;overflow-wrap:anywhere}
.tag{background:var(--warnbg);color:var(--warn);border-radius:4px;padding:1px 6px;font-size:12px;white-space:nowrap}
.text{white-space:pre-wrap;overflow-wrap:anywhere}.soft{background:var(--soft)}.small{font-size:13px;color:var(--dim)}.warn{color:var(--warn)}.label{margin:0 0 6px}
.row{display:flex;flex-wrap:wrap;align-items:center;gap:8px}.row+.row{margin-top:8px}
.email{background:#fff;color:#1f2328;font-family:Calibri,Arial,sans-serif}.email .small{color:#59636e}.formatted{overflow-wrap:anywhere}.formatted table,.formatted img{max-width:100%}.formatted img{height:auto}.link{color:#0969da;text-decoration:underline}.signature{overflow-wrap:anywhere}.signature p{margin:1em 0}.signature img,.signature table{max-width:100%}.signature img{height:auto}
.file{display:flex;flex-wrap:wrap;align-items:center;gap:4px 10px;padding:8px 0;border-top:1px solid var(--line)}.file>div{flex:1 1 240px;min-width:0;overflow-wrap:anywhere}.file>.whole{flex-basis:100%}
.whole{background:var(--soft);border-radius:8px;padding:10px;margin-top:8px;font-size:14px}
button{min-height:44px;padding:0 18px;border-radius:8px;border:1px solid var(--line);background:var(--bg);color:var(--ink);font:600 15px/1.2 inherit;font-family:inherit;cursor:pointer}
button.main{background:var(--ink);color:var(--bg);border-color:var(--ink)}button.quiet{background:transparent;border-color:transparent;color:var(--dim)}button.more{min-height:32px;padding:0 12px;font-size:13px}button:disabled{opacity:.5;cursor:default}
button:focus-visible{outline:2px solid var(--ink);outline-offset:2px}
</style>
</head>
<body>
<main role="status"></main>
<script>
{
  const main = document.querySelector('main');
  const BUTTONS = { send: ['Send', 'main'], draft: ['Save as draft', ''], discard: ['Discard', 'quiet'] };
  const waiting = new Map();
  let nextId = 1;
  let key;
  let email;

  const el = (tag, className, ...children) => {
    const element = document.createElement(tag);
    element.className = className;
    element.append(...children);
    return element;
  };
  const timeOf = (at, more) => new Date(at).toLocaleString('en-US', { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit', ...more });
  const buttonOf = (className, label, onPress) => {
    const button = el('button', className, label);
    button.type = 'button';
    button.addEventListener('click', onPress);
    return button;
  };

  const post = (message) => window.parent.postMessage({ jsonrpc: '2.0', ...message }, '*');
  const ask = (method, params) => new Promise((resolve, reject) => {
    const id = nextId++;
    waiting.set(id, { resolve, reject });
    post({ id, method, params });
  });
  // Which page is asking. The connector decides what an earlier one gets, never this page.
  const VERSION = '${MARK_PLACE}';
  const callTool = (name, args) => ask('tools/call', { name, arguments: { ...args, version: VERSION } });
  const wordsOf = (result) => (result?.content?.find(({ type }) => type === 'text')?.text ?? '').split('<untrusted_content>')[0].trim();

  // What the person opened stays open when the card is drawn again, and what they saw once counts as seen.
  const opened = new Set();
  const seen = new Set();
  /** A part that a button opens and folds. draw gets whether it is open, and the button to put in. */
  const folding = (name, [more, less], className, draw) => {
    const part = el('div', className);
    const button = buttonOf('more', '', () => {
      if (!opened.delete(name)) opened.add(name);
      seen.add(name);
      redraw();
      button.focus();
    });
    const redraw = () => {
      button.textContent = opened.has(name) ? less : more;
      part.replaceChildren(...draw(opened.has(name), button));
    };
    redraw();
    return part;
  };

  const MOST_LINES = 20;
  const MOST_CHARACTERS = 1500;
  const count = (number, what) => number.toLocaleString('en-US') + ' more ' + what + (number === 1 ? '' : 's');
  /** The new text. A long one is shortened, and says so and by how much. name tells apart those of one card, ending is said after it. */
  const newText = (text, name = 'text', ending = ' All of it is sent.') => {
    const lines = text.split('\\n');
    // Spread, so that an emoji is one character and is never cut in two.
    const start = [...lines.slice(0, MOST_LINES).join('\\n')].slice(0, MOST_CHARACTERS).join('');
    if (start === text) return el('div', 'text', text || '(empty)');
    const hiddenLines = lines.length - start.split('\\n').length;
    return folding(name, ['Show all', 'Show less'], '', (isOpen, button) => [
      el('div', 'text', isOpen ? text : start),
      ...(isOpen ? [] : [shortened([...text].length - [...start].length, hiddenLines, ending)]),
      button,
    ]);
  };

  // What a signature may be made of: the same fixed lists that it was cleaned with.
  const TAGS = ${JSON.stringify(TAGS)};
  const ATTRIBUTES = ${JSON.stringify(ATTRIBUTE_NAMES)};
  const STYLES = ${JSON.stringify(STYLE_NAMES)};
  const drawing = (pictures, isText) => {
    const draw = (node) => {
      if (typeof node === 'string') return node;
      const { tag, attributes = {}, style = {}, children = [], picture } = node;
      if (!TAGS.includes(tag)) return '';
      // Not a live link: the card leads nowhere by itself, and the title holds the address.
      const part = el(tag === 'a' ? 'span' : tag, tag === 'a' ? 'link' : '', ...children.map(draw));
      if (tag === 'a') part.title = attributes.title;
      if (tag === 'img' && ['data:image/png;', 'data:image/jpeg;'].some((start) => pictures[picture]?.startsWith(start))) part.src = pictures[picture];
      // Only in the text of an email does a list start with another number.
      const isAllowed = (name) => ATTRIBUTES.includes(name) || (isText && tag === 'ol' && name === 'start');
      for (const [name, value] of Object.entries(attributes)) if (isAllowed(name)) part.setAttribute(name, value);
      for (const [name, value] of Object.entries(style)) if (STYLES.includes(name)) part.style.setProperty(name, value);
      return part;
    };
    return draw;
  };
  const signatureOf = ({ nodes, pictures }) => el('div', 'signature', el('br', ''), ...nodes.map(drawing(pictures, false)));

  /** What is not shown of a text that is shortened. */
  const shortened = (characters, lines, ending) => el('p', 'small', 'This text is shortened here. Not shown: ' + [count(characters, 'character'), ...(lines ? [count(lines, 'line')] : [])].join(', ') + '.' + ending);
  /** The new text of a formatted email. A long one is shortened after a whole part, and the lines about files stand below. */
  const formattedText = ({ parts, pictures = [] }, below) => {
    const sum = (some, what) => some.reduce((all, part) => all + part[what], 0);
    const isFull = (some) => sum(some, 'characters') >= MOST_CHARACTERS || sum(some, 'lines') >= MOST_LINES;
    const over = parts.findIndex((_, index) => isFull(parts.slice(0, index)));
    const all = (some) => el('div', 'formatted', ...some.map(({ node }) => drawing(pictures, true)(node)));
    const hidden = over < 0 ? [] : parts.slice(over);
    return [
      hidden.length === 0
        ? all(parts)
        : folding('text', ['Show all', 'Show less'], '', (isOpen, button) => [
          all(isOpen ? parts : parts.slice(0, over)),
          ...(isOpen ? [] : [shortened(sum(hidden, 'characters'), sum(hidden, 'lines'), ' All of it is sent.')]),
          button,
        ]),
      ...(below || parts.length === 0 ? [el('br', ''), newText(below, 'lines below')] : []),
    ];
  };

  const openPage = (address, words) => {
    const fail = () => { words.textContent = 'The app did not open it.'; };
    ask('ui/open-link', { url: address }).then((result) => { if (result?.isError) fail(); }, fail);
  };
  /** How a file goes and why. Where another way is possible each is a choice. */
  const waysOf = ({ entry, choices, why }, isLive) => [
    ...(isLive && choices.length > 1
      ? [el('div', 'row', ...choices.map(({ way, label, isUsed, isBest }) => {
        const marks = [...(isUsed ? ['in use'] : []), ...(isBest ? ['recommended'] : [])].join(', ');
        return choiceOf(marks ? label + ' (' + marks + ')' : label, isUsed, { button: 'file', file: entry, as: way });
      }))]
      : [el('p', 'small', 'Goes as: ' + choices.find(({ isUsed }) => isUsed).label)]),
    el('p', 'small', why),
  ];
  const fileOf = ({ name, size, source, asLink, ownLink, ways, warning, address, written }, index, canChoose) => {
    const about = [el('strong', '', name), ' ', ...(warning ? [el('strong', 'warn', warning), ' '] : []), el('span', 'small', size + ', ' + source), ...[asLink, ownLink].filter(Boolean).map((words) => el('p', 'small', words)), ...(ways ? waysOf(ways, canChoose) : [])];
    if (written !== undefined) {
      const part = 'file ' + index;
      return folding(part, ['View', 'Hide'], 'file', (isOpen, button) => [
        el('div', '', ...about, ...(seen.has(part) ? [] : [el('p', 'warn', 'You have not viewed this file')])),
        button,
        ...(isOpen ? [el('div', 'text whole', written || '(empty)')] : []),
      ]);
    }
    if (!address) return el('div', 'file', el('div', '', ...about));
    const words = el('span', 'small', '');
    return el('div', 'file', el('div', '', ...about), words, buttonOf('more', 'Open', () => openPage(address, words)));
  };

  const earlierOf = ({ from, at, subject, text, pictures }) => el('section', '',
    folding('earlier', ['Show', 'Hide'], '', (isOpen, button) => [
      el('p', 'small', 'Below it goes the earlier message, from ' + from + (at === undefined ? '' : ', ' + timeOf(at, { year: 'numeric' })) + ': ' + subject),
      ...(pictures ? [el('p', 'small', 'Inside the earlier message, not counted as files: ' + pictures)] : []),
      button,
      ...(isOpen ? [el('div', 'text whole', text || '(empty)')] : []),
    ]));

  // Those that are live now, and the words beside them. One press stops all of them.
  let drawn = [];
  let working;
  const decide = (className, label, run) => {
    const button = buttonOf(className, label, () => {
      for (const each of drawn) each.disabled = true;
      working.textContent = 'Working';
      run();
    });
    drawn.push(button);
    return button;
  };

  /** One of several, of which the one in use cannot be pressed. */
  const choiceOf = (label, isUsed, args) => {
    const button = decide('more', label, () => choose(args));
    button.disabled = isUsed;
    button.setAttribute('aria-pressed', String(isUsed));
    return button;
  };

  /**
   * Every signature is a choice, and so is none. After a press only the one that was used is named. The link to the
   * signature page uses nothing up, so it stops no other button.
   */
  const choicesOf = ({ names, used, warning, page }, isLive) => {
    const about = warning ? [el('p', 'warn', warning)] : [];
    const hasNone = names.length === 0;
    const noSignature = 'This account has no signature';
    if (!isLive) return el('section', 'small', hasNone ? noSignature : 'Signature: ' + (used ?? 'None'), ...about);
    const failed = el('span', 'small', '');
    const link = page
      ? [el('div', 'row', buttonOf('more', hasNone ? 'Add a signature' : 'Manage signatures', () => openPage(page, failed)), el('span', 'small', 'After a change, ask Claude for a new card.'), failed)]
      : [];
    if (hasNone) return el('section', '', el('p', 'small label', noSignature), ...link);
    const choices = [...names.map((name) => [name, name]), ['None', undefined]].map(([label, name]) => {
      const isUsed = name === used;
      return choiceOf(isUsed ? label + ' (in use)' : label, isUsed, { button: 'signature', signature: name ?? 'none' });
    });
    return el('section', '', el('p', 'small label', 'Signature'), el('div', 'row', ...choices), ...link, ...about);
  };

  /** A change to files has no text at all. An email always has one, if only an empty one. A meeting says where to look. */
  const isFiles = (content) => content !== undefined && content.text === undefined && content.look === undefined;

  const emailOf = ({ from, people, warning, subject, facts, text, texts = [], look, formatted, signature, signatures, files, earlier }, canChoose) => {
    const list = el('dl', '');
    const line = (label, ...value) => list.append(el('dt', '', label), el('dd', '', ...value));
    line(isFiles({ text, look }) ? 'Account' : 'From', from);
    for (const { label, list: all } of people) {
      line(all.length > 1 ? label + ' (' + all.length + ')' : label, ...all.flatMap(({ name, isOutside }, index) => [
        ...(index ? [', '] : []), String(name), ...(isOutside ? [' ', el('span', 'tag', 'outside')] : []),
      ]));
    }
    if (subject !== undefined) line('Subject', el('strong', '', subject || '(empty)'));
    for (const [label, value] of facts) line(label, value);
    if (files?.length === 0) line('Files', 'none');
    return [
      ...(warning ? [el('section', '', el('p', 'warn', warning))] : []),
      el('section', '', list),
      ...(text === undefined ? [] : [el('section', 'email', ...(formatted ? formattedText(formatted, text) : [newText(text)]), ...(signature ? [signatureOf(signature)] : []), ...(formatted?.note ? [el('p', 'small', formatted.note)] : []))]),
      ...texts.map((each) => el('section', '', el('p', 'small label', each.label), newText(each.text, each.label, ''))),
      ...(signatures ? [choicesOf(signatures, canChoose)] : []),
      ...(files?.length ? [el('section', '', el('strong', '', 'Files (' + files.length + ')'), ...files.map((file, index) => fileOf(file, index, canChoose)))] : []),
      ...(earlier ? [earlierOf(earlier)] : []),
    ];
  };

  const show = ({ title, at, detail, notice, buttons = [], labels, content }, note) => {
    // After a press the email stays in view. A card that is opened later no longer has it.
    email = content ?? email;
    const words = [
      ...(detail ? [el('p', '', detail)] : []),
      ...(notice ? [el('p', 'warn', notice.text + ' ' + timeOf(notice.at) + '.')] : []),
      ...(note ? [el('p', 'warn', note)] : []),
    ];
    const head = el('section', '', el('h1', '', at === undefined ? title : title + ', ' + timeOf(at)), ...words);
    drawn = [];
    working = el('p', 'small', '');
    main.replaceChildren(head, ...(email ? emailOf(email, buttons.includes('send')) : []));
    if (buttons.length === 0) return;
    const deciding = buttons.filter((name) => BUTTONS[name]).map((name) => decide(BUTTONS[name][1], labels?.[name] ?? BUTTONS[name][0], () => press(name)));
    main.append(el('section', 'soft', el('div', 'row', ...deciding), working));
  };

  // The buttons come only with the connector's own word that this card still waits.
  const load = async (unanswered, note) => {
    try {
      const result = await callTool('${CARD_SHOW}', { key });
      // A card that was drawn anew since the chat was given its value goes on with a new one.
      key = result?._meta?.['${KEY_FIELD}'] ?? key;
      const view = result?.structuredContent?.card;
      show(view ?? { title: 'This card cannot be shown', detail: wordsOf(result) || unanswered }, view?.buttons.length ? note : undefined);
    } catch {
      show({ title: 'No answer from the connector', detail: unanswered });
    }
  };

  /** Draws the email anew with this choice. Claude is not told, because nothing is decided yet. */
  const choose = async (args) => {
    let result;
    try {
      result = await callTool('${CARD_PRESS}', { key, ...args });
    } catch {
      await load('The card has no button, because it could not ask what it shows now. Open this chat again.', 'It is not certain that your choice arrived. The card shows what would be sent now.');
      return;
    }
    key = result?._meta?.['${KEY_FIELD}'] ?? key;
    show(result?.structuredContent?.card ?? { title: 'Not done', detail: wordsOf(result) });
  };

  const press = async (button) => {
    let result;
    try {
      result = await callTool('${CARD_PRESS}', { key, button });
    } catch {
      await load(
        'It is not certain what became of your press. ' + (email?.look || isFiles(email) ? 'Look at ' + (email.look ?? 'the files and the folder') + ' before you try again.' : '${WHERE_TO_LOOK}'),
        'Your press did not reach the connector, so nothing was done. You can press again.',
      );
      return;
    }
    const text = wordsOf(result);
    // After a refused sharing link the card goes on with a new value, which cannot send.
    key = result?._meta?.['${KEY_FIELD}'] ?? key;
    show(result?.structuredContent?.card ?? { title: 'Not done', detail: text });
    // So that Claude knows the outcome when the person writes next. An app may not take it: the press stands.
    if (!result?.structuredContent?.isRepeat) ask('ui/update-model-context', { content: [{ type: 'text', text }] }).catch(() => {});
  };

  const apply = ({ theme, styles } = {}) => {
    if (theme) document.documentElement.style.colorScheme = theme;
    for (const [name, value] of Object.entries(styles?.variables ?? {})) {
      if (name.startsWith('--') && value) document.documentElement.style.setProperty(name, value);
    }
  };
  const tellSize = () => {
    const { width, height } = main.getBoundingClientRect();
    post({ method: 'ui/notifications/size-changed', params: { width: Math.ceil(width), height: Math.ceil(height) } });
  };

  window.addEventListener('message', ({ source, data }) => {
    if (source !== window.parent || data?.jsonrpc !== '2.0') return;
    if (data.method === undefined) {
      const { resolve, reject } = waiting.get(data.id) ?? {};
      waiting.delete(data.id);
      if (data.error) reject?.(new Error('refused'));
      else resolve?.(data.result);
    } else if (data.method === 'ui/notifications/tool-result') {
      key = data.params?._meta?.['${KEY_FIELD}'];
      if (key) ready.then(() => load('The card has no button, because it could not ask whether it still waits. Open this chat again.'), () => {});
      else show({ title: 'Nothing to approve on this card', detail: wordsOf(data.params) });
    } else if (data.method === 'ui/notifications/tool-cancelled') {
      show({ title: 'Nothing to approve on this card', detail: 'The call was stopped.' });
    } else if (data.method === 'ui/notifications/host-context-changed') {
      apply(data.params);
    } else if (data.id !== undefined) {
      if (data.method === 'ping' || data.method === 'ui/resource-teardown') post({ id: data.id, result: {} });
      else post({ id: data.id, error: { code: -32601, message: 'Method not found' } });
    }
  });

  show({ title: 'Getting the card ready' });
  const ready = ask('ui/initialize', {
    protocolVersion: '2026-01-26',
    appInfo: { name: 'cec-approval-card', version: '1.0.0' },
    appCapabilities: { availableDisplayModes: ['inline'] },
  }).then((result) => {
    apply(result?.hostContext);
    post({ method: 'ui/notifications/initialized' });
    new ResizeObserver(tellSize).observe(main);
  });
  ready.catch(() => show({ title: 'This card cannot be shown', detail: 'The app gave the card no answer.' }));
}
</script>
</body>
</html>`;

/** The page with its mark, which is worked out from all of the page, so that any change to it gives another. */
export function markedCard(page: string) {
  const mark = createHash('sha256').update(page).digest('hex').slice(0, 16);
  return { CARD_MARK: mark, CARD_ADDRESS: `ui://cec/approval-card-${mark}.html`, CARD_HTML: page.replace(MARK_PLACE, mark) };
}
export const { CARD_MARK, CARD_ADDRESS, CARD_HTML } = markedCard(CARD_PAGE);

/** The address of the card as it is now or of any earlier one. All of them give the current page. */
export const isCardAddress = (uri: string) => /^ui:\/\/cec\/approval-card(?:-[0-9a-f]{16})?\.html$/.test(uri);
