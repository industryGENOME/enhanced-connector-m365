import { createReadStream } from 'node:fs';
import { ReadableStream as NodeStream } from 'node:stream/web';
import { GRAPH, GraphError, idOf, type Outbox, type Sent } from './graph.js';

/** For each upload, and for a file taken out of an email. Our own choice of number. */
export const FILE_TIMEOUT_MS = 60_000;
/** A download ends after this long without a byte, and after this long in all. */
const IDLE_MS = 60_000;
const MOST_MS = 10 * 60_000;
/** A larger file is only ever streamed: the app has 0.5 GiB of memory. */
const MOST_IN_MEMORY = 25 * 1024 * 1024;
/** Under Microsoft's 4 MB for one piece. */
const PIECE = 3 * 1024 * 1024;
const MOST_OF_A_REFUSAL = 64 * 1024;

// The only addresses outside Microsoft Graph that files come from and go to.
const isDownloadHost = (host: string) => /.\.(?:sharepoint|1drv|onedrive|microsoftpersonalcontent)\.com$/.test(host);
const isUploadHost = (host: string) => host === 'outlook.office.com' || host === 'outlook.office365.com';

// Parsed first, so that a user name or a port cannot make another address look like Microsoft's.
const parsed = (address: unknown) => (typeof address === 'string' ? URL.parse(address) : null);
const isAllowed = (url: URL, isListed: (host: string) => boolean) =>
  url.protocol === 'https:' && !url.username && !url.password && !url.port && isListed(url.hostname);

/** The address, if it is one of Microsoft's own for files. It carries a pass of its own, so of one that is refused the host name alone is logged. */
function checked(address: unknown, isListed: (host: string) => boolean): string {
  const url = parsed(address);
  if (!url) throw new GraphError('Microsoft Graph gave no address for a file');
  if (!isAllowed(url, isListed)) throw new GraphError(`a file address was refused, host ${url.hostname || 'unknown'}`);
  return url.href;
}

/** Where the person can open a file in the browser, at the same addresses alone. Undefined for any other. */
export function pageAddress(address: unknown): string | undefined {
  const url = parsed(address);
  return url && isAllowed(url, isDownloadHost) ? url.href : undefined;
}

/** The same for a file or folder that was found, where a personal OneDrive has an address of its own as well. */
export function openAddress(address: unknown): string | undefined {
  const url = parsed(address);
  return url && isAllowed(url, (host) => isDownloadHost(host) || host === 'onedrive.live.com') ? url.href : undefined;
}

/** The address of something in a SharePoint library. Undefined for one in a OneDrive for work, and for any other. */
export function libraryAddress(address: unknown): URL | undefined {
  const url = parsed(address);
  return url && isAllowed(url, (host) => /.\.sharepoint\.com$/.test(host) && !host.endsWith('-my.sharepoint.com')) ? url : undefined;
}

const OUTLOOK_HOSTS = ['outlook.office365.com', 'outlook.office.com', 'outlook.live.com', 'outlook.cloud.microsoft'];

/** Where the person can open an email in Outlook on the web. Undefined for any other address. */
export function outlookAddress(address: unknown): string | undefined {
  const url = parsed(address);
  return url && isAllowed(url, (host) => OUTLOOK_HOSTS.includes(host)) ? url.href : undefined;
}

/** What an answer holds, in memory. It stops at the first byte over `most`, so nothing endless is taken in. */
export async function bytesOf(response: Response, most: number): Promise<Uint8Array> {
  const pieces: Uint8Array[] = [];
  let length = 0;
  const reader = response.body?.getReader();
  for (let next = await reader?.read(); next && !next.done; next = await reader?.read()) {
    length += next.value.length;
    if (length > most) {
      await reader?.cancel();
      throw new GraphError('a file is larger than Microsoft said');
    }
    pieces.push(next.value);
  }
  return Buffer.concat(pieces);
}

/** A file on the app's own disk. */
export interface LocalFile {
  path: string;
  size: number;
}

/** Moves files to and from Microsoft's own file addresses. Each request is made once, but for a GET that Microsoft Graph answers with 429. */
export interface FileClient {
  /**
   * The file at this path of Microsoft Graph, piece by piece, and never kept here. It must have exactly `size` bytes:
   * that is known only at the end, so what came is good only once this ends without an error. The one way to fetch a
   * file, whether Microsoft sends us on to an address of its own or answers with the file itself.
   */
  stream(pass: string, path: string, size: number): AsyncGenerator<Uint8Array, void, undefined>;
  /** The same in memory, for a file of at most 25 MB. */
  download(pass: string, path: string, size: number): Promise<Uint8Array>;
  /**
   * The content of the attachment at this path of Microsoft Graph, piece by piece, and never kept here. Exchange counts its
   * own additions in the size, so `most` is only the most that may come.
   */
  attachment(pass: string, path: string, most: number): AsyncGenerator<Uint8Array, void, undefined>;
  /** Puts the file there in pieces, in order. */
  upload(address: unknown, bytes: Uint8Array): Promise<void>;
  /**
   * Puts a file of the app's own disk in place of the content of the file at this path of Microsoft Graph, piece by piece
   * and in one request. Only while that file still has this version: it never makes a new file.
   */
  replace(pass: string, path: string, version: string, from: LocalFile): Promise<void>;
  /**
   * Puts a file of the app's own disk into the folder at this path of Microsoft Graph as a new file, in the same way, and
   * gives its ID. Microsoft is asked to refuse a name in use, because without that it would replace the file.
   */
  save(pass: string, folder: string, name: string, from: LocalFile): Promise<string>;
}

/** Waits for Microsoft, and ends where nothing moves any more. */
type InTime = <T>(work: Promise<T>) => Promise<T>;

export function createFileClient(fetchFn: typeof fetch, outbox: Pick<Outbox, 'send'>): FileClient {
  const request = async (address: string, init: RequestInit) => {
    // Without our pass, and never on to another address.
    const response = await fetchFn(address, { ...init, redirect: 'error', signal: AbortSignal.timeout(FILE_TIMEOUT_MS) });
    if (!response.ok) throw new GraphError(`a file address of Microsoft answered ${response.status}`);
    return response;
  };

  /** The answer that holds the file. Our pass goes to Microsoft Graph alone, and one step on is the most. */
  async function contentAt(pass: string, path: string, signal: AbortSignal, inTime: InTime): Promise<Sent> {
    const headers = { authorization: `Bearer ${pass}` };
    const sent = await outbox.send(pass, 'GET', `${path}/content`, () => inTime(fetchFn(`${GRAPH}${path}/content`, { method: 'GET', headers, redirect: 'manual', signal })));
    const { answer, giveBack } = sent;
    if (answer.status === 200) return sent;
    giveBack();
    await answer.body?.cancel();
    if (answer.status !== 302) throw new GraphError(`Microsoft Graph answered ${answer.status}`, answer.status);
    const address = checked(answer.headers.get('location'), isDownloadHost);
    const file = await inTime(fetchFn(address, { method: 'GET', redirect: 'error', signal }));
    if (file.status !== 200) throw new GraphError(`a file address of Microsoft answered ${file.status}`);
    return { answer: file, giveBack };
  }

  /** What an answer holds. It must be `most` bytes, or with `isLess` at most as many. */
  async function* piecesOf(ask: (signal: AbortSignal, inTime: InTime) => Promise<Sent>, most: number, isLess = false): AsyncGenerator<Uint8Array, void, undefined> {
    const stopper = new AbortController();
    const stop = () => stopper.abort(new GraphError('a file took too long'));
    let end: NodeJS.Timeout | undefined;
    let sent: Sent | undefined;
    /** Only while Microsoft is waited for, so that neither a slow reader of ours counts nor the wait for a turn. */
    const inTime: InTime = async (work) => {
      end ??= setTimeout(stop, MOST_MS);
      const idle = setTimeout(stop, IDLE_MS);
      try {
        return await work;
      } finally {
        clearTimeout(idle);
      }
    };
    try {
      // An empty file has no body.
      sent = await ask(stopper.signal, inTime);
      const reader = sent.answer.body?.getReader();
      let length = 0;
      while (reader) {
        const { done, value } = await inTime(reader.read());
        if (done) break;
        length += value.length;
        if (length > most) throw new GraphError('a file is larger than Microsoft said');
        yield value;
      }
      if (length < most && !isLess) throw new GraphError('a file is smaller than Microsoft said');
    } finally {
      clearTimeout(end);
      // Also when the reader leaves half way, or the rest of the file would still come.
      stopper.abort();
      sent?.giveBack();
    }
  }

  const stream = (pass: string, path: string, size: number) => piecesOf((signal, inTime) => contentAt(pass, path, signal, inTime), size);

  /** Why Microsoft did not take a file, with its own code for that and never its words. */
  async function refusalOf(answer: Response, size: number, started: number): Promise<GraphError> {
    let code: unknown;
    try {
      code = (JSON.parse(Buffer.from(await bytesOf(answer, MOST_OF_A_REFUSAL)).toString()) as { error?: { code?: unknown } }).error?.code;
    } catch {
      // Without a code.
    }
    const named = typeof code === 'string' && /^\w{1,60}$/.test(code) ? code : 'no code';
    return new GraphError(`Microsoft Graph answered ${answer.status} (${named}) to a file of ${size} bytes after ${Math.round((Date.now() - started) / 1000)} s`, answer.status);
  }

  /** Sends a file of the app's own disk to Microsoft Graph piece by piece, in one request, and reads the answer. */
  async function put<T>(pass: string, address: string, headers: Record<string, string>, { path: file, size }: LocalFile, read: (answer: Response) => Promise<T>): Promise<T> {
    const stopper = new AbortController();
    const stop = () => stopper.abort(new GraphError('a file took too long'));
    const end = setTimeout(stop, MOST_MS);
    let idle = setTimeout(stop, IDLE_MS);
    /** Each piece is asked for when the one before has gone, so this sees when nothing moves any more. */
    async function* pieces(): AsyncGenerator<Uint8Array> {
      for await (const piece of createReadStream(file)) {
        clearTimeout(idle);
        idle = setTimeout(stop, IDLE_MS);
        yield piece as Buffer;
      }
      // All of it has gone. For the answer there is the rest of the time.
      clearTimeout(idle);
    }
    // Of a type of its own, because the usual one does not know `duplex`, which a body that is streamed needs.
    const init: RequestInit & { duplex: 'half' } = {
      method: 'PUT',
      headers: { authorization: `Bearer ${pass}`, 'content-type': 'application/octet-stream', 'content-length': String(size), ...headers },
      body: NodeStream.from(pieces()) as ReadableStream<Uint8Array>,
      duplex: 'half',
      // The pass goes to Microsoft Graph and nowhere else.
      redirect: 'error',
      signal: stopper.signal,
    };
    const started = Date.now();
    try {
      const answer = await fetchFn(`${GRAPH}${address}`, init);
      if (!answer.ok) throw await refusalOf(answer, size, started);
      return await read(answer);
    } finally {
      clearTimeout(end);
      clearTimeout(idle);
    }
  }

  return {
    stream,

    attachment: (pass, path, most) =>
      piecesOf(
        async (signal, inTime) => {
          // The ID is of the kind that `GraphClient` asks for. The pass goes to Microsoft Graph and nowhere else.
          const headers = { authorization: `Bearer ${pass}`, prefer: 'IdType="ImmutableId"' };
          const sent = await outbox.send(pass, 'GET', `${path}/$value`, () => inTime(fetchFn(`${GRAPH}${path}/$value`, { method: 'GET', headers, redirect: 'error', signal })));
          const { answer, giveBack } = sent;
          if (answer.status === 200) return sent;
          giveBack();
          await answer.body?.cancel();
          throw new GraphError(`Microsoft Graph answered ${answer.status}`, answer.status);
        },
        most,
        true,
      ),

    async download(pass, path, size) {
      if (size > MOST_IN_MEMORY) throw new GraphError('a file is too large to be held in memory');
      const pieces: Uint8Array[] = [];
      for await (const piece of stream(pass, path, size)) pieces.push(piece);
      return Buffer.concat(pieces);
    },

    async upload(address, bytes) {
      const target = checked(address, isUploadHost);
      for (let start = 0; start < bytes.length; start += PIECE) {
        const piece = Uint8Array.from(bytes.subarray(start, start + PIECE));
        const range = `bytes ${start}-${start + piece.length - 1}/${bytes.length}`;
        await request(target, {
          method: 'PUT',
          headers: { 'content-type': 'application/octet-stream', 'content-range': range },
          body: piece,
        });
      }
    },

    replace: (pass, path, version, from) => put(pass, `${path}/content`, { 'if-match': version }, from, async (answer) => answer.body?.cancel()),

    save: (pass, folder, name, from) =>
      put(pass, `${folder}:/${encodeURIComponent(name)}:/content?@microsoft.graph.conflictBehavior=fail`, {}, from, idOf),
  };
}
