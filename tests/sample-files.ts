import { GRAPH, type HarnessOptions, type OutboundCall } from './helpers.js';
import { callNewer, pathOfPage, type Asked, type Reply } from './sample-box.js';
import { EMAIL } from './sample-mail.js';
import { connectedAnswering, original } from './sample-reply.js';
import { callTool } from './sample-tools.js';

const FOLDER_ID = 'sample-folder-id';
export const LINK = 'https://sample-my.sharepoint.com/:w:/g/personal/sample/sample-share?e=1&x=ü';
export const UPLOAD = 'https://outlook.office.com/api/gv1.0/sample-upload?sample=1';
export const MB = 1024 * 1024;

export type Item = Record<string, unknown>;
export const DOWNLOAD = '@microsoft.graph.downloadUrl';

export const downloadOf = (id: string) => `https://sample-my.sharepoint.com/_layouts/15/download.aspx?file=${id}`;

/** Where a person opens the file in the browser. */
export const pageOfFile = (name: string) => `https://sample-my.sharepoint.com/personal/sample/Documents/${encodeURIComponent(name)}`;

/** A file in OneDrive as Microsoft gives it, with its content beside it for the stub alone. */
export const driveFile = (name: string, fields: Item = {}, content = new TextEncoder().encode(`content of ${name}`)): Item => {
  const id = `id-of-${name}`;
  return {
    id,
    name,
    size: content.length,
    eTag: `"{${id}},1"`,
    cTag: `"c:{${id}},1"`,
    lastModifiedDateTime: '2026-11-01T09:00:00Z',
    file: { mimeType: 'application/pdf' },
    parentReference: { driveId: 'sample-drive-id', id: FOLDER_ID },
    webUrl: pageOfFile(name),
    [DOWNLOAD]: downloadOf(id),
    ...fields,
    content,
  };
};

export interface SampleLink extends Item {
  link: Item;
  grantedToIdentitiesV2?: unknown[];
}
/** The sharing link that Microsoft makes for the file with this ID. */
export const webUrlOf = (id: string) => `https://sample-my.sharepoint.com/:u:/g/personal/sample/${encodeURIComponent(id)}?e=share`;

/** Bytes that differ from place to place, so that a piece in the wrong place shows. */
export function manyBytes(size: number): Uint8Array<ArrayBuffer> {
  const bytes = new Uint8Array(size);
  for (let i = 0; i < size; i += 1) bytes[i] = i * 7 + (i >> 12);
  return bytes;
}

const withoutContent = (item: Item): Item => ({ ...item, content: undefined });

/** Microsoft's stub for OneDrive and for the addresses files are kept at. A test may change any of it. */
function sampleDrive() {
  const drive = {
    folder: { id: FOLDER_ID, name: 'Claude Work Area', folder: { childCount: 2 } } as Item | undefined,
    items: [driveFile('offer.pdf'), driveFile('notes.docx')],
    /** What the one link leads to. */
    linked: driveFile('linked.xlsx') as Item | undefined,
    /** What is in a file of an email, by the ID of the file, where that matters. */
    ofEmail: new Map<string, Uint8Array<ArrayBuffer>>(),
    perPage: 200,
    uploadUrl: UPLOAD as unknown,
    /** Each may answer in place of the stub, or change something first. */
    /** Of Microsoft Graph itself, when the content of the file with this ID is asked for. */
    atContent: (() => undefined) as (id: string) => Response | undefined,
    atDownload: (() => undefined) as (call: OutboundCall) => Response | undefined,
    atUpload: (() => undefined) as (call: OutboundCall) => Response | undefined,
    /** Files put together from pieces. */
    uploads: [] as { name: string; size: number; bytes: Uint8Array }[],
    onUploaded: (() => undefined) as (name: string, size: number) => void,
    /** Sharing links by their ID, as Microsoft has them. */
    links: new Map<string, SampleLink>(),
    /** What is different about the link that Microsoft made, or had already. */
    tamperLink: (() => undefined) as (link: SampleLink) => unknown,
    atCreateLink: (() => undefined) as (call: OutboundCall) => Response | undefined,
    /** May answer after the people were added, or in place of that. */
    atGrant: (() => undefined) as (call: OutboundCall) => Response | undefined,
    /** The names of SharePoint sites by their ID. Any other site cannot be read. */
    sites: new Map<string, unknown>(),
    /** Answers first, for what is in another OneDrive. */
    also: (() => undefined) as (call: OutboundCall, path: string) => Response | undefined,
  };
  const error = (status: number) => Response.json({ error: { code: 'sampleError', message: 'zzmicrosoft words' } }, { status });

  /** Making a link, reading it back and giving people access, in the form of Microsoft's own answers. */
  const sharing = (call: OutboundCall, path: string): Response | undefined => {
    const { method, body } = call;
    const [, item, step] = /^\/drives\/sample-drive-id\/items\/([^/]+)\/(createLink|permissions\/.+)$/.exec(path) ?? [];
    if (item !== undefined && step === 'createLink' && method === 'POST') {
      const refused = drive.atCreateLink(call);
      if (refused) return refused;
      const { type, scope, expirationDateTime } = JSON.parse(body) as Record<string, string>;
      const link: SampleLink = {
        id: `link-to-${decodeURIComponent(item)}`,
        roles: ['read'],
        expirationDateTime,
        hasPassword: false,
        grantedToIdentitiesV2: [],
        link: { type, scope, webUrl: webUrlOf(decodeURIComponent(item)), preventsDownload: false },
      };
      drive.tamperLink(link);
      drive.links.set(String(link.id), link);
      return Response.json({ ...link, grantedToIdentitiesV2: undefined }, { status: 201 });
    }
    if (step?.startsWith('permissions/') && method === 'GET') {
      const link = drive.links.get(decodeURIComponent(step.slice('permissions/'.length)));
      return link ? Response.json(link) : error(404);
    }
    const share = /^\/shares\/u!([^/]+)\/permission\/grant$/.exec(path)?.[1];
    if (share === undefined || method !== 'POST') return undefined;
    const url = Buffer.from(share, 'base64url').toString();
    const link = [...drive.links.values()].find((each) => each.link.webUrl === url);
    if (!link) return error(404);
    const answer = drive.atGrant(call);
    if (answer) return answer;
    const { recipients } = JSON.parse(body) as { recipients: { email: string }[] };
    const added = recipients.map(({ email }) => ({ user: { displayName: `Name of ${email}`, email } }));
    link.grantedToIdentitiesV2 = [...(link.grantedToIdentitiesV2 ?? []), ...added];
    return Response.json({ value: [link] });
  };

  const graph = (call: OutboundCall): Response | undefined => {
    const { method, url, body } = call;
    const { pathname, searchParams } = new URL(url);
    const path = pathname.slice('/v1.0'.length);
    const also = drive.also(call, decodeURIComponent(path));
    if (also) return also;
    if (method === 'POST' && path.endsWith('/attachments/createUploadSession')) {
      const { AttachmentItem: item } = JSON.parse(body) as { AttachmentItem: { name: string; size: number } };
      drive.uploads.push({ name: item.name, size: item.size, bytes: new Uint8Array(0) });
      return Response.json({ uploadUrl: drive.uploadUrl, nextExpectedRanges: ['0-'] }, { status: 201 });
    }
    const shared = sharing(call, path);
    if (shared) return shared;
    if (method !== 'GET') return undefined;
    const site = /^\/sites\/([^/]+)$/.exec(path)?.[1];
    if (site !== undefined) {
      const id = decodeURIComponent(site);
      return drive.sites.has(id) ? Response.json({ id, displayName: drive.sites.get(id) }) : error(403);
    }
    if (path === '/me/drive/root:/Claude%20Work%20Area') return drive.folder ? Response.json(drive.folder) : error(404);
    if (path === `/me/drive/items/${FOLDER_ID}/children`) {
      const from = Number(searchParams.get('sample-page') ?? 0);
      const to = from + drive.perPage;
      const next = new URL(url);
      next.searchParams.set('sample-page', String(to));
      return Response.json({
        value: drive.items.slice(from, to).map(withoutContent),
        ...(to < drive.items.length ? { '@odata.nextLink': next.href } : {}),
      });
    }
    const linkedPath = `/shares/u!${Buffer.from(LINK).toString('base64url')}/driveItem`;
    const content = path === `${linkedPath}/content` ? drive.linked?.id : /^\/me\/drive\/items\/([^/]+)\/content$/.exec(path)?.[1];
    if (content !== undefined) {
      const wanted = decodeURIComponent(String(content));
      const item = [...drive.items, drive.linked].find((each) => each?.id === wanted);
      if (!item) return error(404);
      // As until 2027-04-01: on to an address that needs no pass.
      return drive.atContent(wanted) ?? new Response(null, { status: 302, headers: { location: String(item[DOWNLOAD] ?? downloadOf(wanted)) } });
    }
    const id = /^\/me\/drive\/items\/([^/]+)$/.exec(path)?.[1];
    if (id !== undefined) {
      const item = drive.items.find((each) => each.id === decodeURIComponent(id));
      return item ? Response.json(withoutContent(item)) : error(404);
    }
    if (path === linkedPath) {
      return drive.linked ? Response.json(withoutContent(drive.linked)) : error(403);
    }
    const file = /^\/me\/messages\/[^/]+\/attachments\/(.+)\/\$value$/.exec(decodeURIComponent(path))?.[1];
    return file === undefined ? undefined : new Response(drive.ofEmail.get(file) ?? `content of ${file}`);
  };

  const fileHost = (call: OutboundCall): Response | undefined => {
    const item = [...drive.items, ...(drive.linked ? [drive.linked] : [])].find((each) => call.url === (each[DOWNLOAD] ?? downloadOf(String(each.id))));
    if (item) return drive.atDownload(call) ?? new Response(item.content as Uint8Array<ArrayBuffer>);
    if (call.url !== UPLOAD) return undefined;
    const refused = drive.atUpload(call);
    if (refused) return refused;
    const upload = drive.uploads.at(-1);
    const [, start, end, size] = /^bytes (\d+)-(\d+)\/(\d+)$/.exec(call.headers.get('content-range') ?? '') ?? [];
    const isNext = Number(start) === upload?.bytes.length && Number(end) + 1 - Number(start) === call.bytes?.length;
    if (!upload || !call.bytes || !isNext || Number(size) !== upload.size) return error(416);
    upload.bytes = Uint8Array.from(Buffer.concat([upload.bytes, call.bytes]));
    if (upload.bytes.length < upload.size) return Response.json({ nextExpectedRanges: [`${upload.bytes.length}-`] });
    drive.onUploaded(upload.name, upload.size);
    return new Response(null, { status: 201 });
  };
  return { drive, graph, fileHost };
}

type Options = NonNullable<Parameters<typeof connectedAnswering>[1]> & HarnessOptions & { message?: Record<string, unknown> };

/** Claude connected with sending and reading on, one message to answer, and files in OneDrive. */
export async function connectedFiles({ message = original(), ...options }: Options = {}) {
  const { drive, graph, fileHost } = sampleDrive();
  const mail = await connectedAnswering(message, { other: graph, fileHost, ...options });
  const { h, token, box } = mail;
  drive.onUploaded = (name, size) => void box.draft?.attachments.push({ name, size, isInline: false });
  const sendFiles = (attachments: unknown, answer?: Reply, args: Record<string, unknown> = {}) =>
    callNewer(h, token, 'cec_send_mail', { ...EMAIL, attachments, ...args }, answer);
  /** Asks, says yes in the box or on the page, and gives both answers. `between` happens after the question. */
  const sendAfterYes = async (attachments: unknown, between: (asked: Asked) => unknown = () => undefined, args: Record<string, unknown> = {}) => {
    const asked = await sendFiles(attachments, undefined, args);
    await between(asked);
    if (asked.request?.url) await mail.browser.post(pathOfPage(asked), { answer: 'send' });
    return { asked, sent: await sendFiles(attachments, { action: 'accept', state: asked.state }, args) };
  };
  const list = (alias = 'work') => callTool(h, token, 'cec_list_work_area', { alias });
  /** The names of the files in the draft. */
  const attached = () => (box.draft?.attachments ?? []).map(({ name }) => name);
  /** The calls to addresses outside Microsoft Graph and the sign-in. */
  const outside = () => h.calls.filter(({ url }) => !url.startsWith(`${GRAPH}/`) && !url.startsWith('https://login.microsoftonline.com/'));
  /** What each pass was asked for, without `offline_access`, which every one of them has. */
  const scopes = () =>
    h.calls
      .filter(({ url }) => url.startsWith('https://login.microsoftonline.com/'))
      .map(({ body }) => new URLSearchParams(body).get('scope')?.replaceAll('https://graph.microsoft.com/', '').replace(' offline_access', ''));
  return { ...mail, drive, sendFiles, sendAfterYes, list, attached, outside, scopes };
}
