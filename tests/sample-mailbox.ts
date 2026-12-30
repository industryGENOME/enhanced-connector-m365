import { GRAPH, type HarnessOptions, type OutboundCall } from './helpers.js';
import { ZONE } from './sample-calendar.js';
import { callCard, cardOf, cardPage, openCard, type Answer, type CallTool } from './sample-card.js';
import { connectedMail } from './sample-mail.js';
import { sampleMessage } from './sample-reading.js';
import { callTool } from './sample-tools.js';

type Fields = Record<string, unknown>;
export type SampleFolder = Fields & { id: string; displayName: string; parentFolderId: string };

/** Microsoft's own names for a mailbox's fixed folders, which are the same in every language. */
const FIXED: Record<string, string> = {
  msgfolderroot: 'f-root',
  inbox: 'f-inbox',
  drafts: 'f-drafts',
  sentitems: 'f-sent',
  outbox: 'f-outbox',
  deleteditems: 'f-deleted',
  junkemail: 'f-junk',
};

const folder = (id: string, displayName: string, parentFolderId = 'f-root', fields: Fields = {}): SampleFolder => ({
  id,
  displayName,
  parentFolderId,
  totalItemCount: 4,
  unreadItemCount: 1,
  isHidden: false,
  ...fields,
});

/** A mailbox in another language, so that a name tells nothing about what a folder is. */
export const sampleFolders = (): SampleFolder[] => [
  folder('f-root', 'Oberste Ebene', 'f-above'),
  folder('f-inbox', 'Posteingang'),
  folder('f-customers', 'Customers', 'f-inbox'),
  folder('f-offers', 'Offers', 'f-customers'),
  // Only its name is that of a fixed one.
  folder('f-like', 'Deleted Items', 'f-inbox'),
  folder('f-drafts', 'Entwürfe'),
  folder('f-drafts-2', 'Old drafts', 'f-drafts'),
  folder('f-sent', 'Gesendet'),
  folder('f-sent-2', 'Sent 2036', 'f-sent'),
  folder('f-outbox', 'Postausgang'),
  folder('f-deleted', 'Papierkorb'),
  folder('f-deleted-2', 'Old things', 'f-deleted'),
  folder('f-junk', 'Spam'),
  folder('f-junk-2', 'Old spam', 'f-junk'),
  folder('f-hidden', 'Hidden one', 'f-root', { isHidden: true }),
  // Beside the mailbox's own folders, as those are that keep what was deleted for good.
  folder('f-purges', 'Purges', 'f-above'),
  folder('f-above', 'Above all', 'f-nothing'),
];

/** An email in this folder. */
export const mailIn = (id: string, parentFolderId = 'f-inbox', fields: Fields = {}): Fields => ({
  ...sampleMessage(1),
  id,
  parentFolderId,
  subject: `sample subject ${id}`,
  ...fields,
});
export const mails = (count: number) => Array.from({ length: count }, (_, i) => mailIn(`m-${i + 1}`));
export const idsOf = (messages: readonly Fields[]) => messages.map(({ id }) => String(id));

const inUtc = (dateTime: string) => ({ dateTime: `${dateTime}:00.0000000`, timeZone: 'UTC' });
/** Out-of-office as Microsoft gives it. Its texts are page code. */
export const REPLY_OFF: Fields = {
  status: 'disabled',
  externalAudience: 'all',
  scheduledStartDateTime: inUtc('2036-01-05T08:00'),
  scheduledEndDateTime: inUtc('2036-01-06T08:00'),
  internalReplyMessage: '<html>\n<body>\n<p>old words &amp; more</p><p>second line</p>\n</body>\n</html>\n',
  externalReplyMessage: '<html><body><div>old words for others</div></body></html>',
};
export const REPLY_ON: Fields = {
  ...REPLY_OFF,
  status: 'scheduled',
  scheduledStartDateTime: inUtc('2037-03-11T19:00'),
  scheduledEndDateTime: inUtc('2037-03-13T19:00'),
};

export interface SampleBox {
  folders: SampleFolder[];
  messages: Fields[];
  reply: Fields;
  /** Whether an email gets another ID when it is moved. Not proven, so both are tried. */
  givesNewIds?: boolean;
}

/** Microsoft's stub for folders, moving an email and out-of-office. Lists come in pages of at most `perPage`. */
function sampleBox(box: SampleBox, perPage: number) {
  const none = () => Response.json({ error: { code: 'ErrorItemNotFound' } }, { status: 404 });
  const given = (found: SampleFolder) => ({
    ...found,
    childFolderCount: box.folders.filter(({ parentFolderId }) => parentFolderId === found.id).length,
  });
  const find = (name: string) => box.folders.find(({ id }) => id === (FIXED[name] ?? name));
  return ({ method, url, body }: OutboundCall): Response | undefined => {
    const { pathname, searchParams } = new URL(url);
    const path = pathname.slice('/v1.0'.length);
    const lists = /^\/me\/mailFolders(?:\/([^/]+)\/childFolders)?$/.exec(path);
    if (method === 'GET' && lists) {
      const parent = find(decodeURIComponent(lists[1] ?? 'msgfolderroot'));
      if (!parent) return none();
      const inside = box.folders.filter(({ parentFolderId, isHidden }) => parentFolderId === parent.id && isHidden !== true);
      const at = Number(searchParams.get('sample-page') ?? 0);
      const until = at + Math.min(perPage, Number(searchParams.get('$top') ?? 10));
      const next = new URL(url);
      next.searchParams.set('sample-page', String(until));
      return Response.json({
        value: inside.slice(at, until).map(given),
        ...(until < inside.length ? { '@odata.nextLink': next.href } : {}),
      });
    }
    const wanted = /^\/me\/mailFolders\/([^/]+)$/.exec(path)?.[1];
    if (method === 'GET' && wanted !== undefined) {
      const found = find(decodeURIComponent(wanted));
      return found ? Response.json(given(found)) : none();
    }
    const [, id, isMove] = /^\/me\/messages\/([^/]+)(\/move)?$/.exec(path) ?? [];
    if (id !== undefined) {
      const message = box.messages.find((each) => each.id === decodeURIComponent(id));
      if (!message) return none();
      if (method === 'GET' && !isMove) return Response.json(message);
      if (method !== 'POST' || !isMove) return undefined;
      const { destinationId } = JSON.parse(body) as { destinationId: string };
      if (!find(destinationId)) return none();
      Object.assign(message, { parentFolderId: destinationId, ...(box.givesNewIds ? { id: `${String(message.id)}-new` } : {}) });
      return Response.json(message, { status: 201 });
    }
    if (path === '/me/mailboxSettings/timeZone') return Response.json({ value: ZONE });
    if (path === '/me/mailboxSettings/automaticRepliesSetting' && method === 'GET') {
      return Response.json({ '@odata.context': 'sample', ...box.reply });
    }
    if (path === '/me/mailboxSettings' && method === 'PATCH') {
      const { automaticRepliesSetting } = JSON.parse(body) as { automaticRepliesSetting: Fields };
      Object.assign(box.reply, automaticRepliesSetting);
      return Response.json({ automaticRepliesSetting: box.reply });
    }
    return undefined;
  };
}

/** Claude connected with both accounts linked and the mailbox tools on, for a client that shows the card. */
export async function connectedBoxes(
  given: Partial<SampleBox> = {},
  { perPage = 1000, graph, ...options }: HarnessOptions & { perPage?: number } = {},
) {
  const box: SampleBox = { folders: sampleFolders(), messages: mails(3), reply: { ...REPLY_OFF }, ...given };
  const stub = sampleBox(box, perPage);
  const mail = await connectedMail({
    sendEnabled: false,
    approvalBoxEnabled: true,
    approvalCardEnabled: true,
    mailboxEnabled: true,
    workName: 'owner@sample.test',
    graph: (call) => graph?.(call) ?? stub(call),
    ...options,
  });
  const { h, token } = mail;
  const call: CallTool = (name, args) => callCard(h, token, name, args);
  const html = await cardPage(h, token);
  const asked = () => h.calls.filter(({ url }) => url.startsWith(GRAPH));
  const filing = () => ({ alias: 'work', message_ids: idsOf(box.messages), folder_id: 'f-customers' });
  return {
    ...mail,
    ...cardOf(h, token),
    box,
    asked,
    folders: (args: Fields = {}) => callTool(h, token, 'cec_list_mail_folders', { alias: 'work', ...args }),
    file: (args: Fields = {}) => callTool(h, token, 'cec_file_mail', { ...filing(), ...args }),
    fileMany: (args: Fields = {}) => callCard(h, token, 'cec_file_many_mails', { ...filing(), ...args }),
    office: (args: Fields = {}) => callCard(h, token, 'cec_out_of_office', { alias: 'work', ...args }),
    open: (prepared: Answer) => openCard(html, prepared, call),
    /** Everything that was asked of Microsoft besides looking. */
    changes: () =>
      asked()
        .filter(({ method }) => method !== 'GET')
        .map(({ method, url, body }) => ({ what: `${method} ${decodeURIComponent(url.slice(GRAPH.length))}`, body: JSON.parse(body) as Fields })),
  };
}

/** What Claude gives to switch out-of-office on. */
export const TURN_ON = {
  action: 'on',
  start: '2037-03-11T15:00',
  end: '2037-03-13T15:00',
  time_zone: 'America/New_York',
  text_for_colleagues: 'I am away.\nAsk <Anna> & Ben.',
  others: 'everyone',
  text_for_others: 'Away until Friday.',
};
