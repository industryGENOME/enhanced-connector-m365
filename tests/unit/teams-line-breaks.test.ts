import { parseFragment, type DefaultTreeAdapterTypes } from 'parse5';
import { afterEach, beforeEach, expect, test, vi } from 'vitest';
import { teamsHtml } from '../../src/microsoft/mail-body.js';
import { wrapped } from '../sample-reading.js';
import { channelPost, chatMessage, connectedChats, inTime } from '../sample-teams.js';

// Between two requests for the same chat or channel a second passes. No test waits for it by the real clock.
beforeEach(() => {
  vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'], now: Date.parse('2026-11-02T09:00:00Z') });
});
afterEach(() => {
  vi.useRealTimers();
});

test.each([
  ['tags', '<b>bold</b><div style="x">y</div>', '&lt;b&gt;bold&lt;/b&gt;&lt;div style=&quot;x&quot;&gt;y&lt;/div&gt;'],
  ['a script', '<script>alert(1)</script>', '&lt;script&gt;alert(1)&lt;/script&gt;'],
  ['a mention', '<at id="0">Sample First</at>', '&lt;at id=&quot;0&quot;&gt;Sample First&lt;/at&gt;'],
  ['an attachment', '<attachment id="f1"></attachment>', '&lt;attachment id=&quot;f1&quot;&gt;&lt;/attachment&gt;'],
  ['entities that are escaped already', '&lt;b&gt; &amp;amp; &nbsp;', '&amp;lt;b&amp;gt; &amp;amp;amp; &amp;nbsp;'],
  ['a javascript address', 'javascript:alert(1) data:text/html,x', 'javascript:alert(1) data:text/html,x'],
  [
    'a link that tries to break out',
    `https://sample.test/x"onclick="y'z>q`,
    '<a href="https://sample.test/x">https://sample.test/x</a>&quot;onclick=&quot;y&#39;z&gt;q',
  ],
  [
    'a link with a quote, brackets and odd characters',
    "https://sample.test/a'b(c)[d]{e}`\\é&f=1;",
    '<a href="https://sample.test/a&#39;b(c)[d]{e}`\\é&amp;f=1">https://sample.test/a&#39;b(c)[d]{e}`\\é&amp;f=1</a>;',
  ],
  [
    'page code for a link',
    '<a href="https://evil.test/">https://good.test/</a>',
    '&lt;a href=&quot;<a href="https://evil.test/">https://evil.test/</a>&quot;&gt;<a href="https://good.test/">https://good.test/</a>&lt;/a&gt;',
  ],
])('T-L2: %s arrives as plain words', (_what, text, expected) => {
  const html = teamsHtml(text);
  expect(html).toBe(expected);
  for (const node of parseFragment(html).childNodes) {
    if (node.nodeName === '#text') continue;
    // The only element is a link with nothing but its address, and that is the text that is shown.
    const { tagName, attrs, childNodes } = node as DefaultTreeAdapterTypes.Element;
    expect(tagName).toBe('a');
    expect(childNodes).toHaveLength(1);
    expect(attrs).toEqual([{ name: 'href', value: (childNodes[0] as DefaultTreeAdapterTypes.TextNode).value }]);
    expect(attrs[0]?.value).toMatch(/^https?:\/\//);
  }
});

test('T-L2: spaces at the start of a line and after another one are kept, and no link’s address gets any', () => {
  expect(teamsHtml(' a b  c   d\n  e\r f\r\n g')).toBe('\u00a0a b \u00a0c \u00a0\u00a0d<br>\u00a0\u00a0e<br>\u00a0f<br>\u00a0g');
  expect(teamsHtml('\ta\tb \tc')).toBe('\u00a0\u00a0\u00a0\u00a0a \u00a0\u00a0\u00a0b \u00a0\u00a0\u00a0\u00a0c');
  expect(teamsHtml('  https://sample.test/a  \thttp://sample.test/b')).toBe(
    '\u00a0\u00a0<a href="https://sample.test/a">https://sample.test/a</a> \u00a0\u00a0\u00a0\u00a0\u00a0<a href="http://sample.test/b">http://sample.test/b</a>',
  );
});

test('T-L5: a message sent this way is read back with the same lines and ordinary spaces', async () => {
  const text = '  First  paragraph.\r\n\r\n\r\nSecond:\n1. one\n   - <b>two</b> &nbsp;\n\tthree\nhttps://sample.test/a?b=1&c=2';
  const lines = ['  First  paragraph.', '', '', 'Second:', '1. one', '   - <b>two</b> &nbsp;', '    three', 'https://sample.test/a?b=1&c=2'];
  const marked = lines.map((line) => `| ${line}`).join('\n');
  const fields = { body: { contentType: 'html', content: teamsHtml(text) } };
  const { read, readChannel } = await connectedChats({
    messages: [chatMessage(1, fields)],
    posts: [channelPost(1, [chatMessage(2, fields)], fields)],
  });
  const chat = wrapped((await inTime(read())).text);
  expect(chat).toContain(`Text:\n${marked}`);
  const channel = wrapped((await inTime(readChannel())).text);
  // The post and the answer under it.
  expect(channel.split(`Text:\n${marked}`)).toHaveLength(3);
  expect(chat + channel).not.toContain('\u00a0');
});
