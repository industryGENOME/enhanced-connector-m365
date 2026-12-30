import { afterEach, expect, test, vi } from 'vitest';
import { connectedBoxes, idsOf, mails } from '../sample-mailbox.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const moved = (count: number) => idsOf(mails(count)).map((id) => ({ what: `POST /me/messages/${id}/move`, body: { destinationId: 'f-customers' } }));

test('T-N1: 11 emails on the card are looked at and moved, where Microsoft refuses a fifth request at once', async () => {
  const { h, fileMany, open, changes } = await connectedBoxes({ messages: mails(11) });
  const card = await open(await fileMany());
  expect(card.text()).toMatch(/^Move these 11 emails\?/);
  await card.press('Move');
  expect(card.text()).toMatch(/^11 emails moved, /);
  expect(changes()).toEqual(moved(11));
  expect(h.limit.refused).toBe(0);
});

test('T-N1: 10 emails with the direct tool are looked at and moved, where Microsoft refuses a fifth request at once', async () => {
  const { h, file, changes } = await connectedBoxes({ messages: mails(10) });
  const { text, isError } = await file();
  expect(isError, text).toBe(false);
  expect(changes()).toEqual(moved(10));
  expect(h.limit.refused).toBe(0);
});
