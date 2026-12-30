import { filesOnlyConfig, GRAPH, type HarnessOptions, type OutboundCall } from './helpers.js';
import { connectedMail } from './sample-mail.js';
import { callTool } from './sample-tools.js';

export type Item = Record<string, unknown>;

/** The account's own OneDrive, and a SharePoint library and somebody else's OneDrive that `work` can open. */
export const WORK_DRIVE = 'b!sample-work-drive';
export const PERSONAL_DRIVE = 'SAMPLE0PERSONAL';
export const LIBRARY = 'b!sample-library';
export const OTHER_DRIVE = 'b!sample-other-drive';
/** Another library, of another site. */
export const LIBRARY_2 = 'b!sample-library-2';

/** Microsoft's ID of who owns each. */
const OWNERS: Record<string, string> = { [WORK_DRIVE]: '66666666-6666-4666-8666-66666666666a', [PERSONAL_DRIVE]: 'SAMPLE0OWNER' };
/** The ID of the top of either OneDrive. */
export const ROOT = 'root-id';

const HOSTS: Record<string, string> = {
  [WORK_DRIVE]: 'https://sample-my.sharepoint.com/personal/sample/Documents',
  [OTHER_DRIVE]: 'https://sample-my.sharepoint.com/personal/other/Documents',
  [PERSONAL_DRIVE]: 'https://onedrive.live.com/sample',
  [LIBRARY]: 'https://sample.sharepoint.com/sites/Sales/Shared%20Documents',
  [LIBRARY_2]: 'https://sample.sharepoint.com/sites/Legal/Shared%20Documents',
};
const TYPES: Record<string, string> = { [LIBRARY]: 'documentLibrary', [LIBRARY_2]: 'documentLibrary', [PERSONAL_DRIVE]: 'personal' };

/** A file as Microsoft gives it in a folder and by itself. */
export function item(drive: string, id: string, name: string, fields: Item = {}): Item {
  return {
    id,
    name,
    size: 2048,
    lastModifiedDateTime: '2026-11-01T09:00:00Z',
    webUrl: `${HOSTS[drive]}/Offers/${encodeURIComponent(name)}`,
    eTag: `"{${id}},1"`,
    cTag: `"c:{${id}},1"`,
    file: { mimeType: 'application/pdf' },
    parentReference: { driveId: drive, driveType: TYPES[drive] ?? 'business', id: `${id}-parent`, path: `/drives/${drive}/root:/Offers` },
    ...fields,
  };
}
export const folder = (drive: string, id: string, name: string, fields: Item = {}): Item =>
  item(drive, id, name, { file: undefined, folder: { childCount: 3 }, ...fields });

/** Someone who can open something, as Microsoft lists it. */
export const opener = (id: string, role: string, fields: Item = {}): Item => ({
  id: `sample-permission-${id}`,
  roles: [role],
  grantedToV2: { user: { id, displayName: 'Sample Person' }, siteUser: { id: '3', displayName: 'Sample Person', loginName: 'sample' } },
  ...fields,
});
/** The owner of a OneDrive in such a list. Microsoft writes the ID in small letters at times, and in capitals at others. */
export const owner = (drive: string, fields: Item = {}) => opener((OWNERS[drive] ?? '').toLowerCase(), 'owner', fields);

/**
 * The entry that a work account has for each file and folder, also for one that is not shared (live test of 2026-12-27).
 * Once it is shared, the same entry has the scope of the link.
 */
export const forThoseWithAccess = (link: Item = {}): Item => ({
  id: 'sample-own-id',
  roles: ['read'],
  grantedToIdentitiesV2: [],
  grantedToIdentities: [],
  link: { scope: 'existingAccess', type: 'view', webUrl: 'https://sample-my.sharepoint.com/:b:/p/zzlink-own', ...link },
});
/**
 * The whole list of a personal account for what is not shared: the owner's own access, as a link, with the owner as `user`
 * in one place and as `siteUser` alone in another (the app's log of 2026-12-27). At the top there is no link.
 */
export const linkOfOwner = (fields: Item = {}, link: Item = {}): Item => ({
  id: 'sample-owner-link',
  roles: ['owner'],
  shareId: 'u!zzshare-owner',
  grantedToV2: { siteUser: { id: '4', displayName: 'Sample Person', email: 'owner@sample.test', loginName: 'i:0h.f|membership|sample@live.com' } },
  grantedTo: { user: { id: OWNERS[PERSONAL_DRIVE], displayName: 'Sample Person', email: 'owner@sample.test' } },
  link: { webUrl: 'https://1drv.ms/zzlink-owner', ...link },
  ...fields,
});
/** Who can open what is not shared, below the top of a OneDrive. */
const notShared = (drive: string): Item[] =>
  drive === PERSONAL_DRIVE ? [linkOfOwner()] : drive === WORK_DRIVE ? [owner(drive, { inheritedFrom: {} }), forThoseWithAccess()] : [owner(drive)];

/** A sharing link in such a list, with its address, which nobody may be told. */
export const sharingLink = (id: string, fields: Item = {}, link: Item = {}): Item => ({
  id,
  roles: ['read'],
  shareId: `u!zzshare-${id}`,
  link: { type: 'view', scope: 'anonymous', webUrl: `https://sample.sharepoint.com/:b:/s/zzlink-${id}`, ...link },
  ...fields,
});

/** The same item as the search service gives it: without its kind, and at times without its size or ID. */
export function hitOf(found: Item, without: readonly string[] = []): Item {
  const { driveId, id } = found.parentReference as Item;
  const hit = { ...found, '@odata.type': '#microsoft.graph.driveItem', parentReference: { driveId, id, siteId: 'sample-site' } };
  return Object.fromEntries(Object.entries(hit).filter(([field]) => !['file', 'folder', ...without].includes(field)));
}

/** Microsoft's stub for finding files. A test may change any of it. */
function sampleFinding() {
  const own = item(WORK_DRIVE, 'work-offer', 'offer.pdf');
  const inLibrary = item(LIBRARY, 'library-offer', 'offer final.docx');
  const stub = {
    /** What the search in the account's own OneDrive finds. */
    found: { work: [own], personal: [item(PERSONAL_DRIVE, 'personal-offer', 'offer at home.pdf')] } as Record<string, Item[]>,
    /** What can be looked at by its ID or its address, wherever it is. */
    known: [own, inLibrary] as Item[],
    hits: [hitOf(inLibrary)] as Item[],
    moreHits: false,
    /** What is in a folder, by its ID, or `top`. */
    children: new Map<string, Item[]>(),
    perPage: 200,
    /** Who can open a folder, by its ID. Without an entry it is the owner alone. */
    access: new Map<string, Item[]>(),
    /** Copies that were asked for. Microsoft makes them later: see `finishCopies`. */
    copies: [] as { to: string; copy: Item }[],
    finishCopies: () => {
      for (const { to, copy } of stub.copies.splice(0)) put(to, copy);
    },
    /** What is in a file, by its ID. Without an entry it is as many letters as its size. */
    contents: new Map<string, Uint8Array>(),
    /** How many new files were put there. */
    made: 0,
    /** Happens right after a name was looked for in a folder. */
    afterLook: undefined as (() => void) | undefined,
    /** May answer in place of the stub. */
    instead: (() => undefined) as (call: OutboundCall, path: string) => Response | undefined,
  };
  const keyOf = (id: string) => (id === ROOT ? 'top' : id);
  const childrenOf = (id: string) => stub.children.get(keyOf(id)) ?? [];
  const put = (to: string, each: Item) => stub.children.set(keyOf(to), [...childrenOf(to), each]);
  const named = (id: string, name: unknown) => childrenOf(id).find((each) => String(each.name).toLowerCase() === String(name).toLowerCase());
  const everything = () => [...stub.known, ...[...stub.children.values()].flat()];
  const error = (status: number) => Response.json({ error: { code: 'sampleError', message: 'zzmicrosoft words' } }, { status });
  const idOf = (each: Item) => `${String((each.parentReference as Item).driveId)}/${String(each.id)}`;

  const list = (url: string, items: Item[]) => {
    const next = new URL(url);
    const from = Number(next.searchParams.get('sample-page') ?? 0);
    const to = from + stub.perPage;
    next.searchParams.set('sample-page', String(to));
    return Response.json({ value: items.slice(from, to), ...(to < items.length ? { '@odata.nextLink': next.href } : {}) });
  };

  /** Copies and moves as Microsoft does: `fail` refuses a name in use, and without it a copy gets another name. */
  const change = ({ method, url, body }: OutboundCall, path: string): Response | undefined => {
    const [, drive, id, isCopy] = /^\/drives\/([^/]+)\/items\/([^/:]+)(\/copy)?$/.exec(path) ?? [];
    if (id === undefined || method !== (isCopy ? 'POST' : 'PATCH')) return undefined;
    const source = everything().find((each) => idOf(each) === `${drive}/${id}`);
    if (!source) return error(404);
    const target = (JSON.parse(body) as Item).parentReference as Item;
    const to = String(target.id);
    const parentReference = { ...(source.parentReference as Item), ...target, ...(target.driveId ? { driveType: TYPES[String(target.driveId)] ?? 'business' } : {}) };
    const isTaken = named(to, source.name) !== undefined;
    if (isCopy) {
      if (isTaken && new URL(url).searchParams.get('@microsoft.graph.conflictBehavior') === 'fail') return error(409);
      const name = isTaken ? `zzrenamed ${String(source.name)}` : source.name;
      stub.copies.push({ to, copy: { ...source, id: `${id}-copy`, name, parentReference } });
      return new Response(null, { status: 202, headers: { location: 'https://sample.sharepoint.com/zzprogress' } });
    }
    if (isTaken) return error(409);
    for (const [key, items] of stub.children) stub.children.set(key, items.filter((each) => each !== source));
    stub.known = stub.known.filter((each) => each !== source);
    put(to, { ...source, parentReference });
    return Response.json({ ...source, parentReference });
  };

  /** The content of a file, read or put in place of what was there. Its ID stays, and its version is another. */
  const content = ({ method, headers, bytes }: OutboundCall, path: string): Response | undefined => {
    const [, drive, id = ''] = /^\/drives\/([^/]+)\/items\/([^/:]+)\/content$/.exec(path) ?? [];
    if (drive === undefined) return undefined;
    const there = everything().find((each) => idOf(each) === `${drive}/${id}`);
    if (!there) return error(404);
    if (method === 'GET') return new Response(Uint8Array.from(stub.contents.get(id) ?? Buffer.alloc(Number(there.size), 'x')));
    if (method !== 'PUT') return undefined;
    if (headers.get('if-match') !== there.eTag) return error(412);
    stub.contents.set(id, bytes ?? new Uint8Array());
    Object.assign(there, { size: bytes?.length ?? 0, eTag: `${String(there.eTag)}+`, cTag: `${String(there.cTag)}+` });
    return Response.json(there);
  };

  /** A new file by its name, as Microsoft makes it: without `fail` it is put over the one that was there. */
  const make = ({ method, url, bytes }: OutboundCall, path: string): Response | undefined => {
    const [, drive = '', to = '', name] = /^\/drives\/([^/]+)\/items\/([^/:]+):\/([^/]+):\/content$/.exec(path) ?? [];
    if (name === undefined || method !== 'PUT') return undefined;
    const there = named(to, name);
    if (there && new URL(url).searchParams.get('@microsoft.graph.conflictBehavior') === 'fail') return error(409);
    const content = bytes ?? new Uint8Array();
    const id = `made-${(stub.made += 1)}`;
    const made = item(drive, id, name, { size: content.length, parentReference: { driveId: drive, driveType: TYPES[drive] ?? 'business', id: to } });
    stub.contents.set(id, content);
    if (there) stub.children.set(keyOf(to), childrenOf(to).filter((each) => each !== there));
    put(to, made);
    return Response.json(made, { status: 201 });
  };

  /** Ends one permission, as Microsoft does: one that comes from a folder is refused at the file. */
  const end = ({ method }: OutboundCall, path: string): Response | undefined => {
    const [, id = '', wanted] = /^\/drives\/[^/]+\/items\/([^/:]+)\/permissions\/([^/]+)$/.exec(path) ?? [];
    if (wanted === undefined || method !== 'DELETE') return undefined;
    const all = stub.access.get(id) ?? [];
    const found = all.find((each) => each.id === wanted);
    if (!found || found.inheritedFrom) return error(found ? 400 : 404);
    stub.access.set(id, all.filter((each) => each !== found));
    return new Response(null, { status: 204 });
  };

  const graph = (call: OutboundCall): Response | undefined => {
    const { url, method, headers } = call;
    const alias = headers.get('authorization')?.endsWith('-personal') ? 'personal' : 'work';
    const path = decodeURIComponent(new URL(url).pathname.slice('/v1.0'.length));
    const instead = stub.instead(call, path);
    if (instead) return instead;
    if (method === 'POST' && path === '/search/query') {
      const hits = stub.hits.map((resource, index) => ({ hitId: `sample-hit-${index}`, rank: index + 1, resource }));
      const container = { total: hits.length, moreResultsAvailable: stub.moreHits, ...(hits.length > 0 ? { hits } : {}) };
      return Response.json({ value: [{ searchTerms: [], hitsContainers: [container] }] });
    }
    const moved = make(call, path) ?? content(call, path) ?? end(call, path);
    if (moved) return moved;
    if (method !== 'GET') return change(call, path);
    const drive = alias === 'personal' ? PERSONAL_DRIVE : WORK_DRIVE;
    if (path === '/me/drive') return Response.json({ id: drive, owner: { user: { id: OWNERS[drive], displayName: 'Sample Owner' } } });
    if (path === '/me/drive/root') return Response.json({ id: ROOT, name: 'root', size: 0, root: {}, folder: { childCount: 3 }, parentReference: { driveId: drive } });
    const [, holder, name] = /^\/drives\/[^/]+\/items\/([^/:]+):\/([^/]+)$/.exec(path) ?? [];
    if (holder !== undefined) {
      const there = named(holder, name);
      stub.afterLook?.();
      return there ? Response.json(there) : error(404);
    }
    const [, owned = '', opened] = /^\/drives\/([^/]+)\/items\/([^/:]+)\/permissions$/.exec(path) ?? [];
    if (opened !== undefined) return list(url, stub.access.get(opened) ?? (opened !== ROOT ? notShared(owned) : owned === PERSONAL_DRIVE ? [linkOfOwner({ link: undefined })] : [owner(owned)]));
    if (/^\/me\/drive\/root\/search\(q='.*'\)$/s.test(path)) return list(url, stub.found[alias] ?? []);
    if (path === '/me/drive/root/children') return list(url, stub.children.get('top') ?? []);
    const share = /^\/shares\/u!([^/]+)\/driveItem$/.exec(path)?.[1];
    if (share !== undefined) {
      const found = stub.known.find(({ webUrl }) => webUrl === Buffer.from(share, 'base64url').toString());
      return found ? Response.json(found) : error(404);
    }
    const [, driveId, id = '', children] = /^\/drives\/([^/]+)\/items\/([^/]+)(\/children)?$/.exec(path) ?? [];
    if (driveId === undefined) return undefined;
    if (children) return list(url, stub.children.get(id) ?? []);
    const found = everything().find((each) => idOf(each) === `${driveId}/${id}`);
    return found ? Response.json(found) : error(404);
  };
  return { stub, graph };
}

/** Claude connected on the standard copy with the file tools on. Both accounts are as they are: `personal` for files alone. */
export async function connectedFinding(options: HarnessOptions = {}) {
  const { stub, graph } = sampleFinding();
  const mail = await connectedMail({
    config: filesOnlyConfig(),
    filesEnabled: true,
    approvalBoxEnabled: true,
    approvalCardEnabled: true,
    graph,
    ...options,
  });
  const { h, token } = mail;
  const find = (args: Record<string, unknown>) => callTool(h, token, 'cec_find_files', args);
  /** What was asked of Microsoft Graph, readable. */
  const asked = () =>
    h.calls
      .filter(({ url }) => url.startsWith(`${GRAPH}/`))
      .map(({ method, url }) => `${method} ${decodeURIComponent(new URL(url).pathname.slice('/v1.0'.length))}`);
  /** The same, without what only looks. */
  const changes = () => asked().filter((each) => !each.startsWith('GET '));
  const tool = (name: string, args: Record<string, unknown>) => callTool(h, token, name, args);
  return { ...mail, stub, find, asked, changes, tool };
}

/** The job that an answer names. */
export const jobIn = (text: string) => /"job" ([\w-]{36})/.exec(text)?.[1] ?? 'no-job';
