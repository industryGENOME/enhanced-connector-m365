import { createHash } from 'node:crypto';
import { picturesSize, type Picture, type Signature } from '../accounts/signature.js';
import type { LinkedAccount } from '../accounts/store.js';
import { quoted, type Shown } from '../guardrails/shown.js';
import type { HeldPicture, HeldPictures } from '../held-pictures.js';
import { ToolFailure, type Refusal } from '../tools.js';
import type { Attachments, Missing } from './attachments.js';
import { reasonOf } from './graph.js';
import { HAND_OVER } from './hand-over-picture.js';
import { isOneLine } from './input.js';
import { sizeOf } from './mail.js';
import { problemWithPlaces, type PictureInText } from './markup.js';

const MOST = 10;
const MOST_DESCRIPTION = 200;
/** The most that the card takes: the pictures between the lines and those of the signature together. */
const MOST_ON_CARD = 1024 * 1024;

type Source = { picture: string } | { link: string } | { message_id: string; name: string };
type Wanted = Source & { description?: string };

/** A picture between the lines of an email. What it holds stays on the disk. */
export interface TextPicture extends PictureInText {
  readonly held: HeldPicture;
  readonly type: Picture['type'];
  readonly size: number;
  /** What the yes is for, besides its place in the text: this very holding, its bytes and its description. */
  readonly exact: string;
  bytes(): Promise<Buffer<ArrayBuffer> | undefined>;
}

/** How each one goes as a file inside the email. */
export interface InlineFile {
  name: string;
  contentType: string;
  contentId: string;
}

/** The pictures of an email's text. Without the card there are none, and no tool speaks of them. */
export interface TextPictures {
  input: Record<string, object>;
  /** For the description of a tool that writes an email. */
  takes: string;
  problemWith(value: unknown, formatted: unknown, text: string): string | undefined;
  /**
   * Looks every picture up, and fetches one that is at Microsoft unless it is held already. Those that were handed over come
   * first, so that nothing is asked of Microsoft where one of them is not there.
   */
  find(account: LinkedAccount, personId: string, value: unknown): Promise<TextPicture[] | Refusal>;
  /** Adds them to a draft one by one. The draft is not sent where one is missing. */
  add(pass: string, draftId: string, pictures: readonly TextPicture[], files: readonly InlineFile[]): Promise<Missing | undefined>;
  /** Deletes them, after their email was sent or saved as a draft. */
  used(pictures: readonly TextPicture[]): Promise<void>;
}

/** `held` is there on a copy with the card alone. */
export function createTextPictures(held: HeldPictures | undefined, attachments: Attachments, readsMail: boolean): TextPictures {
  const kinds = ['picture', 'link', ...(readsMail ? ['message_id,name'] : [])];

  function problemWithEntry(entry: unknown): string | undefined {
    const { description, ...source } = (entry !== null && typeof entry === 'object' ? entry : {}) as Record<string, unknown>;
    const kind = Object.keys(source).sort().join();
    if (!kinds.includes(kind)) return `it must hold picture alone${readsMail ? ', link alone, or message_id and name' : ' or link alone'}, and may have a description`;
    if (description !== undefined && !isOneLine(description, MOST_DESCRIPTION)) return `"description" must be one line of text of at most ${MOST_DESCRIPTION} characters`;
    if (kind === 'picture') return typeof source.picture === 'string' && source.picture ? undefined : `"picture" must be the ID of a picture exactly as ${HAND_OVER} gives it`;
    return attachments.problemWithSource(source);
  }

  /** From a link or an email, checked like one that was handed over and held in the same way. Or why not. */
  async function fetched(store: HeldPictures, account: LinkedAccount, personId: string, entry: Source): Promise<HeldPicture | string> {
    const found = await attachments.source(account, personId, entry);
    if (typeof found === 'string') return found;
    const owner = { personId, identity: account.identity };
    const source = JSON.stringify([found.exact, found.size]);
    const before = store.from(owner, source);
    if (before) return before;
    // Before it is fetched, so that one with no place is not.
    const problem = store.problemWith(personId, found.size);
    if (problem !== undefined) return problem;
    const bytes = await found.bytes();
    const picture = await store.add(owner, bytes.length, createHash('sha256').update(bytes).digest('hex'), source);
    if (typeof picture === 'string') return picture;
    let isTaken = false;
    try {
      await picture.file.append(bytes);
      isTaken = await store.arrived(picture);
    } finally {
      if (!isTaken) await store.remove([picture]);
    }
    if (!isTaken) return 'this is not a PNG or JPG picture of at most 12,000 pixels each way. Nothing was kept.';
    // The same file for another call at the same time: one of them is enough, and every later look finds that one.
    const first = store.from(owner, source);
    if (first && first !== picture) await store.remove([picture]);
    return first ?? picture;
  }

  const inText = (store: HeldPictures, picture: HeldPicture, given: string | undefined, index: number): TextPicture => {
    const { type, width, height } = picture.shape as NonNullable<HeldPicture['shape']>;
    const description = given?.trim() ? given : undefined;
    return {
      ...{ held: picture, type, width, height, size: picture.size },
      description: description ?? `Picture ${index + 1}`,
      // A description goes with the email, so the person sees it too.
      caption: `${description === undefined ? '' : `${quoted(description)}, `}${width} × ${height} pixels, ${sizeOf(picture.size)}`,
      exact: JSON.stringify(['picture', picture.id, picture.sha256, description ?? null]),
      bytes: () => store.bytes(picture),
    };
  };

  return {
    input: held
      ? {
          pictures: {
            type: 'array',
            minItems: 1,
            maxItems: MOST,
            description:
              `Pictures between the lines, PNG or JPG, 1 to ${MOST}, only with formatted true. The line [picture 1], alone on its line of the text, is where the first one stands, and each stands there exactly once. Each entry names one picture: ` +
              `{"picture": the ID that ${HAND_OVER} gave}; {"link": as in attachments}${readsMail ? '; {"message_id", "name": as in attachments}' : ''}. ` +
              'With "description", one line, it also has words for people who cannot see it.',
            items: {
              type: 'object',
              properties: Object.fromEntries(['picture', 'link', ...(readsMail ? ['message_id', 'name'] : []), 'description'].map((name) => [name, { type: 'string' }])),
              additionalProperties: false,
            },
          },
        }
      : {},
    takes: held ? ` A picture between the lines comes in with ${HAND_OVER} and then with "pictures".` : '',

    problemWith(value, formatted, text) {
      if (value === undefined) return undefined;
      if (!Array.isArray(value) || value.length < 1 || value.length > MOST) return `"pictures" must be a list of 1 to ${MOST} pictures.`;
      for (const [index, entry] of value.entries()) {
        const problem = problemWithEntry(entry);
        if (problem !== undefined) return `Entry ${index + 1} of "pictures" is not right: ${problem}.`;
      }
      if (formatted !== true) return '"pictures" can only be used with "formatted" true.';
      return problemWithPlaces(text, value.length);
    },

    async find(account, personId, value) {
      const wanted = (value ?? []) as Wanted[];
      if (!held || wanted.length === 0) return [];
      // After a yes each of these is a change to what the person saw.
      const refuse = (refused: string): Refusal => ({ refused, isChange: true });
      const found: HeldPicture[] = [];
      for (const [index, entry] of wanted.entries()) {
        if (!('picture' in entry)) continue;
        const picture = held.of({ personId, identity: account.identity }, entry.picture);
        const name = `Picture ${index + 1} of "pictures"`;
        if (!picture || (picture.shape && !(await held.isWhole(picture)))) return refuse(`${name} is not there any more. Hand it over again.`);
        if (!picture.shape) return refuse(`${name} has not arrived yet. Run the program first.`);
        found[index] = picture;
      }
      try {
        for (const [index, entry] of wanted.entries()) {
          if ('picture' in entry) continue;
          const picture = await fetched(held, account, personId, entry);
          if (typeof picture === 'string') return refuse(`Entry ${index + 1} of "pictures": ${picture}`);
          if (!(await held.isWhole(picture))) return refuse(`Picture ${index + 1} of "pictures" is not there any more. Call again.`);
          found[index] = picture;
        }
      } catch (error) {
        throw new ToolFailure('Microsoft did not give the pictures for the text. Nothing was done.', reasonOf(error));
      }
      return found.map((picture, index) => inText(held, picture, wanted[index]?.description, index));
    },

    async add(pass, draftId, pictures, files) {
      const missing: number[] = [];
      // One after the other, so that only one is in memory at a time.
      for (const [index, picture] of pictures.entries()) {
        try {
          const bytes = await picture.bytes();
          if (!bytes) throw new Error('A picture is not on the disk any more');
          await attachments.put(pass, draftId, files[index] as InlineFile, bytes);
        } catch (error) {
          console.error(`A picture was not added to a draft: ${reasonOf(error)}`);
          missing.push(index + 1);
        }
      }
      if (missing.length === 0) return undefined;
      const numbers = missing.join(', ');
      return {
        text: `${missing.length === 1 ? `Picture ${numbers} of ${pictures.length} is` : `Pictures ${numbers} of ${pictures.length} are`} missing from it: Microsoft did not take the whole picture, or the connector does not have it any more.`,
        microsoftText: `Missing: ${missing.map((number) => `picture ${number}`).join(', ')}`,
        files: [],
      };
    },

    async used(pictures) {
      try {
        await held?.remove(pictures.map((picture) => picture.held));
      } catch (error) {
        // The email is on its way by then. The end of the hour takes them.
        console.error(`The pictures of an email were not deleted: ${reasonOf(error)}`);
      }
    },
  };
}

/** What is missing of two kinds, told together. */
export const bothMissing = (one: Missing | undefined, other: Missing | undefined): Missing | undefined =>
  one && other ? { text: `${one.text} ${other.text}`, microsoftText: `${one.microsoftText}\n${other.microsoftText}`, files: [...one.files, ...other.files] } : (one ?? other);

/** What the pages and the card need of the pictures. `lookAt` gives the email with each picture at one of these addresses. */
export function picturesShown(pictures: readonly TextPicture[], signature: Signature | undefined, lookAt: (sources: string[]) => string): Pick<Shown, 'pictures'> {
  if (pictures.length === 0) return {};
  const size = pictures.reduce((sum, each) => sum + each.size, picturesSize(signature));
  return { pictures: { list: pictures.map(({ type, bytes }) => ({ type, bytes })), lookAt, isTooLargeForCard: size > MOST_ON_CARD } };
}
