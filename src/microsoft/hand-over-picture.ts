import type { AccountStore } from '../accounts/store.js';
import { MAX_PICTURE_BYTES, NO_PICTURE, type HeldPictures } from '../held-pictures.js';
import { NotBegun, type WriteTool } from '../tools.js';
import { takesOnly } from './input.js';
import { accountNow } from './saving-jobs.js';
import { isChecksum, NOT_CHECKSUM, type Uploads } from './uploads.js';

export const HAND_OVER = 'cec_hand_over_picture';
const AGAIN = `Nothing was kept. Call ${HAND_OVER} again for a new address.`;
const WORDS = {
  late: `The address ended before the whole picture had arrived. ${AGAIN}`,
  otherContent: `What arrived does not have the checksum that was given. ${AGAIN}`,
  notKept: `The connector could not keep a piece of the picture. ${AGAIN}`,
};

/**
 * cec_hand_over_picture. It exists where email can be sent on a copy with the approval card: see
 * `createApp`. It takes a picture in for the text of an email and changes nothing at Microsoft, so it asks for no approval.
 */
export function handOverPictureTool(held: HeldPictures, uploads: Uploads, accounts: AccountStore): WriteTool {
  return {
    kind: 'write',
    guarded: false,
    labels: { destructiveHint: false, openWorldHint: false },
    name: HAND_OVER,
    title: 'Email: hand over a picture',
    description: [
      'Takes a PNG or JPG from your workspace for the text of an email.',
      'It gives an ID for the picture, and an address with a program to run in your workspace, which sends it there in pieces. At most 25 MB, and at most 10 pictures and 25 MB waiting at a time.',
      'Then name the ID in "pictures" of the tool that sends or drafts the email. It works for this account alone, for one email, for one hour. Nothing is sent and nothing is saved at Microsoft, so this asks for no approval.',
    ].join(' '),
    input: {
      size: { type: 'integer', minimum: 1, maximum: MAX_PICTURE_BYTES, description: 'The size of the picture in bytes, at most 25 MB.' },
      sha256: { type: 'string', description: 'The SHA-256 checksum of the picture, as 64 lowercase hexadecimal digits.' },
    },
    required: ['size', 'sha256'],

    problemWith({ size, sha256, ...others }) {
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'size', 'sha256'], true);
      if (!Number.isInteger(size) || Number(size) < 1 || Number(size) > MAX_PICTURE_BYTES) {
        return `"size" must be the size of the picture in bytes: a whole number from 1 to ${MAX_PICTURE_BYTES}, which is 25 MB.`;
      }
      return isChecksum(sha256) ? undefined : NOT_CHECKSUM;
    },

    async plan(account, args, personId) {
      const size = Number(args.size);
      const refused = held.problemWith(personId, size);
      if (refused !== undefined) return { refused };
      return {
        itemIds: [],
        summary: `take a picture in for an email from "${account.alias}"`,
        async run() {
          const picture = await held.add({ personId, identity: account.identity }, size, String(args.sha256));
          if (typeof picture === 'string') throw new NotBegun(picture,'no place for a picture');
          const { file, until, sha256 } = picture;
          const incoming = uploads.open({
            size,
            sha256,
            file,
            until,
            words: WORDS,
            // Also once it has arrived: after its email, its address is as one that never was.
            isWanted: () => held.of(picture, picture.id) !== undefined && 'alias' in accountNow(accounts, personId, account, true),
            check: async () => ((await held.arrived(picture)) ? undefined : NO_PICTURE),
          });
          // Its place is given back with the file, and so is the address. Unref: it must not keep the app from stopping.
          setTimeout(() => uploads.forget(incoming), until - Date.now()).unref();
          const entry = `{"picture": "${picture.id}"}`;
          const ask = `Now name it in "pictures" of the email as ${entry}.`;
          return {
            // Not even its ID is for the audit row.
            itemIds: [],
            text: [
              `The address is ready for this one picture, for one hour and one use. In "pictures" the picture is ${entry}.`,
              'Save the program below as send.py in your workspace and run: python3 send.py <the picture>. If it says that it is not finished, run the same command again.',
              `Call the email tool once the whole picture has arrived. If the program stops, tell the person what it printed, and do not try another way.\n\n${uploads.programFor(incoming, ask)}`,
            ].join(' '),
          };
        },
      };
    },
  };
}
