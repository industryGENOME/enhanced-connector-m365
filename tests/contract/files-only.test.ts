import { expect, test } from 'vitest';
import { filesOnlyConfig } from '../helpers.js';
import { connectedMailBox, LONG_BODY, pathOfPage } from '../sample-box.js';
import { callCard, connectedCard, keyOf, textOf } from '../sample-card.js';
import { auditRows } from '../sample-tools.js';

/** The copy from before the change, and the change itself, which reaches what waits by then. */
function changing() {
  const config = filesOnlyConfig();
  const personal = config.accounts.find(({ alias }) => alias === 'personal');
  if (!personal) throw new Error('no personal account');
  personal.filesOnly = false;
  const change = () => {
    personal.filesOnly = true;
  };
  return { config, change };
}
const FOR_FILES = '"personal" is linked for OneDrive files only';
const ROW = { alias: 'personal', itemIds: [], outcome: 'refused-files-only', approval: 'none' };

test('T-U2: a card that waits for the personal account sends and saves nothing when it is pressed after the change', async () => {
  for (const button of ['send', 'draft']) {
    const { config, change } = changing();
    const { h, setReadOnly, prepare, press, show } = await connectedCard({ config });
    await setReadOnly('personal', 'off');
    const key = keyOf(await prepare({ alias: 'personal' }));
    expect((await show(key)).structuredContent?.card?.buttons).toContain(button);
    h.calls.length = 0;
    h.vaultCalls.length = 0;
    change();
    const pressed = await press(key, button);
    expect(pressed.isError, button).toBe(true);
    expect(textOf(pressed), button).toContain(FOR_FILES);
    expect(pressed.structuredContent?.card?.detail, button).toContain(FOR_FILES);
    expect(pressed.structuredContent?.card?.buttons, button).toEqual([]);
    expect(auditRows(h).at(-1), button).toMatchObject({ tool: 'cec_card_press', ...ROW });
    // The press used it up, so another one does nothing either.
    expect((await press(key, button)).isError, button).toBe(true);
    expect(h.calls, button).toEqual([]);
    expect(h.vaultCalls, button).toEqual([]);
  }
});

test('T-U2: another choice on such a card is refused, and the card gets no new value', async () => {
  const { config, change } = changing();
  const { h, token, setReadOnly, prepare } = await connectedCard({ config });
  await setReadOnly('personal', 'off');
  const key = keyOf(await prepare({ alias: 'personal' }));
  h.calls.length = 0;
  change();
  const chosen = await callCard(h, token, 'cec_card_press', { key, button: 'signature', signature: 'none' });
  expect(chosen.isError).toBe(true);
  expect(keyOf(chosen)).toBe('no-key');
  expect(textOf(chosen)).toContain(FOR_FILES);
  expect(h.calls).toEqual([]);
});

test('T-U2: a box that waits for the personal account sends and saves nothing, whatever the answer', async () => {
  for (const action of ['accept', 'cancel', 'decline']) {
    const { config, change } = changing();
    const { h, setReadOnly, call } = await connectedMailBox({ config });
    await setReadOnly('personal', 'off');
    const { request, state } = await call({ alias: 'personal' });
    expect(request?.mode).toBe('form');
    h.calls.length = 0;
    change();
    const answered = await call({ alias: 'personal' }, { action, state });
    expect(answered, action).toMatchObject({ isError: true, request: undefined });
    expect(answered.text, action).toContain(FOR_FILES);
    expect(auditRows(h).at(-1), action).toMatchObject({ tool: 'cec_send_mail', ...ROW });
    expect(h.calls, action).toEqual([]);
  }
});

test('T-U2: a full page that waits for the personal account sends nothing when Send is pressed on it, and says why', async () => {
  const { config, change } = changing();
  const { h, browser, setReadOnly, call } = await connectedMailBox({ config });
  await setReadOnly('personal', 'off');
  const args = { alias: 'personal', body: LONG_BODY };
  const asked = await call(args);
  expect(asked.request?.mode).toBe('url');
  h.calls.length = 0;
  change();
  const path = pathOfPage(asked);
  await browser.post(path, { answer: 'send' });
  const page = (await (await browser.get(path)).text()).replaceAll('&quot;', '"');
  expect(page).toContain('<h1>This did not finish</h1>');
  expect(page).toContain(FOR_FILES);
  expect(auditRows(h).at(-1)).toMatchObject({ tool: 'cec_send_mail', ...ROW });
  // Claude's own call about it is refused as well, and starts nothing anew.
  expect(await call(args, { action: 'accept', state: asked.state })).toMatchObject({ isError: true, request: undefined });
  expect(h.calls).toEqual([]);
});
