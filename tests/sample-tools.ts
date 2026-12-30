import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import type { AccountTool } from '../src/tools.js';
import { connectClaude, linkAccount, openBrowser } from './browser.js';
import { harness, mcp, type Harness, type HarnessOptions } from './helpers.js';

/** Stands in for text a mailbox gives back. It must never reach a log or an audit row. */
export const SAMPLE_CONTENT = 'sample private words from a mailbox';

/** Test-only tools on a made-up mailbox. They exist in the tests alone: the app itself is given none of them. */
export function sampleMailbox() {
  /** Every call that would have gone to Microsoft, reads included. */
  const microsoft: string[] = [];
  const box = {
    microsoft,
    content: SAMPLE_CONTENT,
    failure: undefined as Error | undefined,
    /** Something that happens while the tool waits for Microsoft. */
    meanwhile: undefined as ((what: string) => unknown) | undefined,
  };
  const call = async (what: string) => {
    microsoft.push(what);
    await box.meanwhile?.(what);
    if (box.failure) throw box.failure;
  };
  const tools: AccountTool[] = [
    {
      kind: 'read',
      name: 'cec_test_read',
      description: 'Reads one sample item.',
      input: {},
      async read({ alias }) {
        await call(`${alias}: read`);
        return { itemIds: ['sample-item-1'], text: 'One item.', microsoftText: box.content };
      },
    },
    {
      kind: 'write',
      guarded: false,
      name: 'cec_test_move',
      description: 'Moves sample items.',
      input: { ids: { type: 'array', items: { type: 'string' } }, folder: { type: 'string' } },
      async plan({ alias }, args) {
        const ids = args.ids as string[];
        await call(`${alias}: look up`);
        return {
          itemIds: ids,
          summary: `move ${ids.length} items in "${alias}" to ${String(args.folder)}`,
          async run() {
            await call(`${alias}: move ${ids.length}`);
            return { itemIds: ids, text: `Moved ${ids.length} items.` };
          },
        };
      },
    },
    {
      kind: 'write',
      guarded: true,
      name: 'cec_test_send',
      description: 'Sends a sample draft.',
      input: { draft: { type: 'string' }, options: { type: 'object' } },
      async plan({ alias }, args) {
        await call(`${alias}: look up`);
        return {
          itemIds: [String(args.draft)],
          summary: `send 1 draft from "${alias}"`,
          microsoftText: box.content,
          async run() {
            await call(`${alias}: send ${String(args.draft)}`);
            return { itemIds: ['sample-sent-1'], text: 'Sent.' };
          },
        };
      },
    },
  ];
  return { box, tools };
}

export const ids = (count: number) => Array.from({ length: count }, (_, i) => `sample-item-${i + 1}`);

/** Calls one tool as Claude does. */
export async function callTool(h: Harness, token: string, name: string, args: Record<string, unknown>) {
  const response = await mcp(h, 'tools/call', { name, arguments: args }, token);
  const { result } = (await response.json()) as { result?: { content: { text: string }[]; isError?: boolean } };
  return { text: result?.content.map((part) => part.text).join('\n') ?? '', isError: result?.isError ?? false };
}

/** Claude connected with `work` and `personal` linked. Changes are allowed on `work`; `personal` stays read-only. */
export async function connectedMailbox(options: HarnessOptions = {}) {
  const { box, tools } = sampleMailbox();
  const h = await harness({ tools, ...options });
  const browser = openBrowser(h);
  const token = await connectClaude(h, browser, 'work');
  await linkAccount(h, browser, 'personal');
  await browser.post('/accounts/read-only', { alias: 'work', readOnly: 'off' });
  const tool = (name: string, args: Record<string, unknown>) => callTool(h, token, name, args);
  return { h, browser, token, box, tool };
}

export const codeIn = (text: string) => /Confirm code (\S+),/.exec(text)?.[1] ?? 'no-code';

/** The audit rows on disk, oldest first. */
export function auditRows(h: Harness): Record<string, unknown>[] {
  const folder = join(h.stateDir, 'audit');
  return readdirSync(folder, { recursive: true, encoding: 'utf8' })
    .filter((name) => name.endsWith('.json'))
    .sort()
    .map((name) => JSON.parse(readFileSync(join(folder, name), 'utf8')) as Record<string, unknown>);
}
