import type { OutboundCall } from './helpers.js';

/** The container of the locked copy. The account is made up. */
export const STORE_ADDRESS = 'https://samplecopy.blob.core.windows.net/audit-copy';
/** What the regulated copy cannot start without once its card is on. */
export const COPY = { CEC_AUDIT_COPY_URL: STORE_ADDRESS };
export const STORE_PASS = 'sample-pass-for-the-store-alone';
/** What the store says when it takes nothing. Never to be seen anywhere. */
export const STORE_WORDS = 'zzstore words with an address and an ID';

export interface Line extends Record<string, unknown> {
  id: string;
  number: number;
  outcome: string;
  itemIds: string[];
}

const failed = (status: number, code: string) => new Response(STORE_WORDS, { status, headers: { 'x-ms-error-code': code } });

/**
 * Azure's store for an app that may only add. It answers as it was seen live on 2026-12-28: a new file and an
 * addition give 201, and making a file that is there gives 403 with UnauthorizedBlobOverwrite. It takes nothing but
 * those two requests: any other one is kept in `wrong`.
 */
export class LockedStore {
  readonly calls: OutboundCall[] = [];
  /** Those of `calls` that have their answer, or were given up. */
  readonly ended: OutboundCall[] = [];
  readonly wrong: string[] = [];
  readonly files = new Map<string, { text: string; additions: number }>();
  /** How often the app asked for its pass. */
  passes = 0;
  givesPass: () => Promise<string> = async () => STORE_PASS;
  /** May answer in place of the store. `take` is what the store itself would do. */
  instead: (call: OutboundCall, take: () => Response) => Response | undefined | Promise<Response | undefined> = () => undefined;
  /** As Azure answers a file that is there. */
  there = () => failed(403, 'UnauthorizedBlobOverwrite');
  countsAdditions = true;

  async pass(): Promise<string> {
    this.passes += 1;
    return this.givesPass();
  }

  async answer(call: OutboundCall): Promise<Response> {
    this.calls.push(call);
    let taken: Response | undefined;
    const take = () => (taken ??= this.#take(call));
    try {
      return (await this.instead(call, take)) ?? take();
    } finally {
      this.ended.push(call);
    }
  }

  #take({ method, url, body, headers, bytes }: OutboundCall): Response {
    const [, name = '', query] = /^https:\/\/samplecopy\.blob\.core\.windows\.net\/audit-copy\/([\w.-]+)(\?.*)?$/.exec(url) ?? [];
    const file = this.files.get(name);
    const own = [...headers.keys()].filter((key) => key.startsWith('x-ms-') || key.startsWith('if-')).toSorted();
    const isRight = method === 'PUT' && name !== '' && bytes === undefined && headers.get('authorization') === `Bearer ${STORE_PASS}` && headers.has('x-ms-version');
    if (isRight && query === undefined && body === '' && headers.get('x-ms-blob-type') === 'AppendBlob' && headers.get('if-none-match') === '*' && own.join() === 'if-none-match,x-ms-blob-type,x-ms-version') {
      if (file) return this.there();
      this.files.set(name, { text: '', additions: 0 });
      return new Response(null, { status: 201 });
    }
    if (isRight && query === '?comp=appendblock' && body.endsWith('\n') && own.join() === 'x-ms-version') {
      if (!file) return failed(404, 'BlobNotFound');
      if (file.additions >= 50_000) return failed(409, 'BlockCountExceedsLimit');
      file.text += body;
      file.additions += 1;
      return new Response(null, { status: 201, headers: this.countsAdditions ? { 'x-ms-blob-committed-block-count': String(file.additions) } : {} });
    }
    this.wrong.push(`${method} ${url} ${own.join()}`);
    return failed(400, 'InvalidHeaderValue');
  }

  /** Every line, in the order they were written, the files by their names. */
  lines(): Line[] {
    return [...this.files]
      .toSorted(([a], [b]) => (a < b ? -1 : 1))
      .flatMap(([, { text }]) => text.split('\n').slice(0, -1).map((line) => JSON.parse(line) as Line));
  }

  /** What became of each row, as the runbook says to read it: the line with the highest number. */
  last(): Line[] {
    const last = new Map<string, Line>();
    for (const line of this.lines()) if (line.number >= (last.get(line.id)?.number ?? -1)) last.set(line.id, line);
    return [...last.values()];
  }
}

/** An answer that never comes, until the app gives the request up. */
export const never = ({ signal }: OutboundCall) =>
  new Promise<never>((_, reject) => signal?.addEventListener('abort', () => reject(new DOMException('aborted', 'AbortError'))));

const troubled = (instead: LockedStore['instead']) => (store: LockedStore) => {
  store.instead = instead;
};
/** Every way in which the store takes no line, or does not say that it did (T-X4). */
export const TROUBLES: Record<string, (store: LockedStore) => void> = {
  'it fails': troubled(() => failed(500, 'InternalError')),
  'it is busy': troubled(() => failed(503, 'ServerBusy')),
  'it is slow': troubled(never),
  'it cannot be reached': troubled(() => {
    throw new TypeError(STORE_WORDS);
  }),
  'it refuses the app': troubled(() => failed(403, 'AuthorizationPermissionMismatch')),
  'it refuses without a code': troubled(() => new Response(STORE_WORDS, { status: 403 })),
  'it does not know the pass': troubled(() => failed(401, 'InvalidAuthenticationInfo')),
  'it answers in a form not known': troubled(() => new Response(STORE_WORDS, { status: 200 })),
  'it sends the app elsewhere': troubled(() => new Response(null, { status: 307, headers: { location: 'https://elsewhere.sample.test/' } })),
  'the app gets no pass': (store) => {
    store.givesPass = async () => {
      throw new Error(STORE_WORDS);
    };
  },
  'the pass never comes': (store) => {
    store.givesPass = () => new Promise(() => undefined);
  },
};

/** Puts the store right again. */
export function mend(store: LockedStore): void {
  store.instead = () => undefined;
  store.givesPass = async () => STORE_PASS;
}
