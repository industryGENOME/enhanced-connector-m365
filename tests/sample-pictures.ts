import { existsSync, readdirSync } from 'node:fs';
import { expect } from 'vitest';
import type { Harness } from './helpers.js';
import { callCard, connectedCardFiles, textOf } from './sample-card.js';
import { EMAIL } from './sample-mail.js';
import { addressIn, sendPiece, shaOf } from './sample-saving.js';
import { jpg, png } from './sample-signature.js';

export const HAND_OVER = 'cec_hand_over_picture';
export const MB = 1024 * 1024;
const PIECE = 10 * MB;

/** 320 by 160 pixels. */
export const CHART = png(320, 2000, 160);
/** A JPG of this size as a file, 1200 by 600 pixels. */
export function photo(size: number): Uint8Array<ArrayBuffer> {
  const bytes = new Uint8Array(size);
  bytes.set(jpg(1200, 600));
  return bytes;
}

/** The ID of the picture in the answer of the tool, or a word that is none. */
export const pictureIn = (text: string) => /\{"picture": "([\w-]{24})"\}/.exec(text)?.[1] ?? 'no-picture';

/** Asks for an address for this picture, without sending it there. */
export async function askFor(h: Harness, token: string, bytes: Uint8Array, args: object = {}) {
  const text = textOf(await callCard(h, token, HAND_OVER, { alias: 'work', size: bytes.length, sha256: shaOf(bytes), ...args }));
  return { text, id: pictureIn(text), address: addressIn(text) };
}

/** Hands a picture over as the program does, and gives its ID. */
export async function handOver(h: Harness, token: string, bytes: Uint8Array, args: object = {}): Promise<string> {
  const { id, address, text } = await askFor(h, token, bytes, args);
  for (let from = 0; from < bytes.length; from += PIECE) {
    const answer = await sendPiece(h, address, from, bytes.subarray(from, from + PIECE));
    expect(answer.status, text).toBe(200);
  }
  return id;
}

/** The files that the app holds for pictures now. */
export const heldBy = ({ tempDir }: Harness) => (existsSync(`${tempDir}-pictures`) ? readdirSync(`${tempDir}-pictures`) : []);

/** One picture between two lines. */
export const AROUND = 'before\n[picture 1]\nafter';

/** Claude connected on a copy with the card, with pictures that can be handed over. */
export async function connectedPictures(options: Parameters<typeof connectedCardFiles>[0] = {}) {
  const mail = await connectedCardFiles(options);
  const { h, token } = mail;
  const hand = (bytes: Uint8Array, args?: object) => handOver(h, token, bytes, args);
  const send = (args: object, capabilities?: object) => callCard(h, token, 'cec_send_mail', { ...EMAIL, body: AROUND, formatted: true, ...args }, capabilities);
  return { ...mail, hand, send, held: () => heldBy(h) };
}

const TAKES = ' A picture between the lines comes in with cec_hand_over_picture and then with "pictures".';
interface Listed {
  name: string;
}
/** The same tools as before there were pictures: without the new one, and the four email tools without what is new in them. */
export const withoutPictures = <T extends Listed>(tools: readonly T[]): T[] =>
  tools
    .filter(({ name }) => name !== HAND_OVER)
    .map((tool) => {
      if (!/^cec_(?:send|reply|forward|draft)_mail$/.test(tool.name)) return tool;
      const before = structuredClone(tool) as T & { description: string; inputSchema: { properties: Record<string, unknown> } };
      delete before.inputSchema.properties.pictures;
      before.description = before.description.replace(TAKES, '');
      return before;
    });
