import { vi } from 'vitest';
import { filesOnlyConfig, type HarnessOptions, type OutboundCall } from './helpers.js';
import { connectedCardFiles } from './sample-card.js';
import { WORK_DRIVE, item, jobIn, PERSONAL_DRIVE, type Item } from './sample-finding.js';
import { file } from './sample-reply.js';
import { connectedSaving } from './sample-saving.js';

export const HOME = Buffer.from('zzcontent from home');
export const MESSAGE = 'sample-mail-id-9=';

/** Two files in the personal OneDrive. */
const atHome = () => [item(PERSONAL_DRIVE, 'home', 'zzhome.pdf', { size: HOME.length }), item(PERSONAL_DRIVE, 'home-2', 'zzsecond.pdf', { size: 3 })];

/** The folders of `connectedSharing` for work, two files of personal, and one email of work with files. */
export async function connectedBetween(options: HarnessOptions = {}) {
  const saving = await connectedSaving({ mailReadEnabled: true, ...options });
  const { stub, h, share, tool } = saving;
  const mail = {
    attachments: [] as Item[],
    /** What is in each, by its ID. */
    contents: new Map<string, Uint8Array>(),
    /** May answer in place of the rest. */
    instead: (() => undefined) as (call: OutboundCall, path: string) => Response | undefined,
  };
  const reset = () => {
    saving.reset('work');
    stub.known.push(...atHome());
    stub.contents.set('home', HOME).set('home-2', Buffer.from('two'));
    // Exchange counts more than there is in each.
    mail.attachments = [file('zzoffer.pdf', 40), file('zznotes.txt', 40)];
    mail.contents = new Map(['zzoffer.pdf', 'zznotes.txt'].map((name) => [`id-of-${name}`, Buffer.from(`content of ${name}`)]));
    mail.instead = () => undefined;
    stub.instead = (call, path) => {
      const instead = mail.instead(call, path);
      if (instead || !path.startsWith('/me/messages/')) return instead;
      if (path === `/me/messages/${MESSAGE}`) return Response.json({ id: MESSAGE, attachments: mail.attachments });
      const content = mail.contents.get(/^\/me\/messages\/[^/]+\/attachments\/(.+)\/\$value$/.exec(path)?.[1] ?? '');
      return content ? new Response(Uint8Array.from(content)) : new Response(null, { status: 404 });
    };
    h.calls.length = 0;
    h.vaultCalls.length = 0;
  };
  reset();
  /** Asks for the card for files from personal to work. */
  const bring = (args: Record<string, unknown> = {}, capabilities?: object) =>
    share({ action: 'copy', from_alias: 'personal', files: [`${PERSONAL_DRIVE}/home`], folder: `${WORK_DRIVE}/to`, ...args }, capabilities);
  const saveAttachments = (args: Record<string, unknown> = {}) => tool('cec_save_attachments', { alias: 'work', message_id: MESSAGE, folder: `${WORK_DRIVE}/to`, ...args });
  /** Whose pass a call came with. */
  const passOf = ({ headers }: OutboundCall) => (headers.get('authorization')?.endsWith('-personal') ? 'personal' : 'work');
  /** What Claude is told once the job that this answer names has ended. */
  const ended = (text: string) => saving.outcome(jobIn(text));
  /** Does `work`, waits until Microsoft is given a file, and holds its answer until the function it gives is called. */
  const holdPut = async (work: () => Promise<unknown>) => {
    const before = saving.puts().length;
    let finish = () => {};
    const answer = new ReadableStream<Uint8Array>({
      start(controller) {
        finish = () => {
          controller.enqueue(Buffer.from('{"id":"sample-late"}'));
          controller.close();
        };
      },
    });
    mail.instead = ({ method }) => (method === 'PUT' ? new Response(answer, { status: 201 }) : undefined);
    await work();
    await vi.waitFor(() => {
      if (saving.puts().length === before) throw new Error('Microsoft was not given a file yet');
    });
    return () => {
      mail.instead = () => undefined;
      finish();
    };
  };
  return { ...saving, mail, reset, bring, saveAttachments, passOf, ended, holdPut };
}

/** An entry of `attachments` for the first of these files. */
export const FROM_HOME = { from_alias: 'personal', file: `${PERSONAL_DRIVE}/home` };

/** An email of work on the card, with the same files in the personal OneDrive. */
export async function connectedPersonalFile(options: Parameters<typeof connectedCardFiles>[0] = {}) {
  const mail = await connectedCardFiles({ config: filesOnlyConfig(), filesEnabled: true, ...options });
  const home = { files: atHome() };
  mail.drive.also = ({ method, headers }, path) => {
    if (method !== 'GET' || !headers.get('authorization')?.endsWith('-personal')) return undefined;
    if (path === '/me/drive') return Response.json({ id: PERSONAL_DRIVE });
    const [, id, content] = new RegExp(`^/drives/${PERSONAL_DRIVE}/items/([^/]+)(/content)?$`).exec(path) ?? [];
    const found = home.files.find((each) => each.id === id);
    if (!found) return new Response(null, { status: 404 });
    return content ? new Response(Uint8Array.from(HOME)) : Response.json(found);
  };
  mail.h.calls.length = 0;
  mail.h.vaultCalls.length = 0;
  return { ...mail, home };
}
