/** One text with every kind of markup there is. */
export const MARKUP = [
  '# Main heading',
  'Dear **first** and *second*, ***both***,',
  'see [our **site**](https://site.sample.test/?a=1&b=2) or https://plain.sample.test/x.',
  '',
  '## Middle heading',
  '',
  '- one',
  '- two **bold *inside* it**',
  '  - inner',
  '    1. deep',
  '    2. deeper',
  '',
  '  * other',
  '- three',
  '',
  '### Small heading',
  '3. third',
  '4. fourth',
  '',
  '| Name | Count | Note |',
  '|:-----|:---:|---:|',
  '| a | **1** |',
  '| b \\| c | 2 | <b>x</b> |',
  '',
  '\\*no stars\\* and C:\\dir <i>html</i> &amp; ![p](https://pic.sample.test/p.png)',
].join('\n');

const LEFT = 'style="border:1px solid #bfbfbf;padding:3pt 6pt;text-align:left"';
const MIDDLE = 'style="border:1px solid #bfbfbf;padding:3pt 6pt;text-align:center"';
const RIGHT = 'style="border:1px solid #bfbfbf;padding:3pt 6pt;text-align:right"';

/** What stands after the words of the one link whose words are not its address, for the person alone. */
export const BESIDE = ' <span style="font-size:9pt;font-weight:normal;font-style:normal;color:#59636e">(https://site.sample.test/?a=1&amp;b=2)</span>';

/** The same as HTML. Written out by hand, never worked out with the code under test. `beside` stands after the link. */
export const markupHtml = (beside = '') =>
  [
    '<p style="margin:0;font-size:18pt"><strong>Main heading</strong></p>',
    '<p style="margin:0">Dear <strong>first</strong> and <em>second</em>, <em><strong>both</strong></em>,<br>',
    `see <a href="https://site.sample.test/?a=1&amp;b=2">our <strong>site</strong></a>${beside} or <a href="https://plain.sample.test/x">https://plain.sample.test/x</a>.</p>`,
    '<p style="margin:11pt 0 0;font-size:15pt"><strong>Middle heading</strong></p>',
    '<ul style="margin:11pt 0 0 24pt;padding:0"><li>one</li><li>two <strong>bold <em>inside</em> it</strong>',
    '<ul style="margin:0 0 0 24pt;padding:0"><li>inner<ol style="margin:0 0 0 24pt;padding:0"><li>deep</li><li>deeper</li></ol></li><li>other</li></ul>',
    '</li><li>three</li></ul>',
    '<p style="margin:11pt 0 0;font-size:13pt"><strong>Small heading</strong></p>',
    '<ol start="3" style="margin:0 0 0 24pt;padding:0"><li>third</li><li>fourth</li></ol>',
    '<div style="margin:11pt 0 0"><table style="border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:11pt"><tbody>',
    `<tr><th ${LEFT}>Name</th><th ${MIDDLE}>Count</th><th ${RIGHT}>Note</th></tr>`,
    `<tr><td ${LEFT}>a</td><td ${MIDDLE}><strong>1</strong></td><td ${RIGHT}></td></tr>`,
    `<tr><td ${LEFT}>b | c</td><td ${MIDDLE}>2</td><td ${RIGHT}>&lt;b&gt;x&lt;/b&gt;</td></tr>`,
    '</tbody></table></div>',
    '<p style="margin:11pt 0 0">*no stars* and C:\\dir &lt;i&gt;html&lt;/i&gt; &amp;amp; ![p](https://pic.sample.test/p.png)</p>',
  ].join('');

export const OPENS = '<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt"><div>';
