import type { HarnessOptions } from './helpers.js';
import { callCard, connectedCardFiles } from './sample-card.js';
import { driveFile, LINK, type Item } from './sample-files.js';
import { file, original, ORIGINAL_ID } from './sample-reply.js';

export const INSIDE = 'colleague@own.test';
export const OUTSIDE = 'far@other.test';
export const LIBRARY = { driveId: 'sample-drive-id', driveType: 'documentLibrary', siteId: 'sample-site' };
export const ONE_DRIVE = { driveId: 'sample-drive-id', driveType: 'business' };

/** The file at the link, which a test puts where it wants. */
export const LINKED = { link: LINK };
export const OF_EMAIL = { message_id: ORIGINAL_ID, name: 'contract.pdf' };
export const BY_CLAUDE = { name: 'note.txt', text: 'words of the note' };

/** What the card calls each way. */
export const COPY = 'Attached copy';
export const OWN_LINK = 'Link to the file';
export const SHARED = 'View-only link for the recipients';
export const GROUPS = 'Groups may include people from outside';

/** The card on, and the file at the link kept at this place, with these other fields. */
export async function withLinked(parentReference: Item | undefined, fields: Item = {}, options: HarnessOptions = {}) {
  const mail = await connectedCardFiles({ message: original({ attachments: [file('contract.pdf', 5000)] }), ...options });
  mail.drive.linked = driveFile('linked.xlsx', { parentReference, ...fields });
  const switchTo = (key: unknown, as: unknown, entry: unknown = 1) =>
    callCard(mail.h, mail.token, 'cec_card_press', { key, button: 'file', file: entry, as });
  return { ...mail, switchTo };
}
