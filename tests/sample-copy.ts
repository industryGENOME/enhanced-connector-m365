import { vi } from 'vitest';
import { config, GRAPH, type Harness, type HarnessOptions, type OutboundCall } from './helpers.js';
import { callCard, keyOf } from './sample-card.js';
import { connectedContacts, fullContact } from './sample-contacts.js';
import { connectedRegulated, OLD_SWITCHES, onSampleAccounts } from './sample-regulated.js';
import { connectedBoxes, mails, TURN_ON } from './sample-mailbox.js';
import { connectedOwn, ownEvent, ownMeeting, theirMeeting } from './sample-own.js';
import { connectedPage, PAGE_KINDS, pathIn } from './sample-page.js';
import { STORE_ADDRESS, type LockedStore } from './sample-store.js';
import { connectedTasks, sampleList, sampleTask } from './sample-tasks.js';
import { callTool, codeIn } from './sample-tools.js';

/** What every call ends with where the locked copy takes no line. */
export const NOT_WRITTEN = 'The audit log cannot be written. Nothing was done.';

/** Every switch that the regulated copy may have. */
export const EVERY = [
  ...OLD_SWITCHES,
  ...['APPROVAL_BOX', 'APPROVAL_CARD', 'CALENDAR', 'CANCEL', 'MAILBOX', 'TEAMS_READ', 'CONTACTS', 'TASKS', 'FILE_SAVING'].map((name) => `CEC_${name}_ENABLED`),
];
export const everyTool = () => connectedRegulated(EVERY);
/** The sample accounts, with the locked copy on and nothing else. */
export const WITH_COPY = { config: { ...config, auditCopyUrl: STORE_ADDRESS } } satisfies HarnessOptions;

export const holdTime = () => vi.useFakeTimers({ toFake: ['Date', 'setTimeout', 'clearTimeout'] });
/** Lets the clock run only while there is nothing else to do, until this has ended. */
export async function running<T>(work: Promise<T>): Promise<T> {
  let hasEnded = false;
  const mark = () => {
    hasEnded = true;
  };
  work.then(mark, mark);
  while (!hasEnded) {
    for (let turn = 0; turn < 20 && !hasEnded; turn += 1) await new Promise((resolve) => setImmediate(resolve));
    if (!hasEnded) await vi.advanceTimersByTimeAsync(50);
  }
  return work;
}

export const isAddition = ({ url }: OutboundCall) => url.endsWith('?comp=appendblock');
/** From now on the store takes this many additions, and then none. */
export function takesOnly(store: LockedStore, count: number): void {
  let taken = 0;
  store.instead = (call) => (isAddition(call) && ++taken > count ? new Response(null, { status: 500 }) : undefined);
}

/** What the app asked of Microsoft that changes something. */
export const changesOf = (h: Harness) => h.calls.filter(({ method, url }) => method !== 'GET' && url.startsWith(GRAPH));

interface Ready {
  h: Harness;
  /** Makes the change, and gives what Claude or the person is told. */
  go(): Promise<string>;
}
export interface Change {
  name: string;
  ready(): Promise<Ready>;
  /** Microsoft's IDs that are known before the change begins. */
  ids: string[];
}

const ON = () => onSampleAccounts(...EVERY);
const words = (answer: { content: { text: string }[] }) => answer.content.map(({ text }) => text).join('\n');
/** With the card already there, so that `go` is the press alone. */
const byCard = async (h: Harness, token: string, card: Parameters<typeof keyOf>[0]): Promise<Ready> => ({
  h,
  go: async () => words(await callCard(h, token, 'cec_card_press', { key: keyOf(card), button: 'send' })),
});

/** Every kind of change that the regulated copy can make, each ready to be made. */
export const CHANGES: Change[] = [
  ...PAGE_KINDS.flatMap(({ kind, tool, args, connect }) => {
    const ids = ['reply', 'forward'].includes(kind) ? [String(args.message_id)] : [];
    const card: Change = {
      name: `${kind} by card`,
      ids,
      ready: async () => {
        const { h, token } = await connect(ON());
        return byCard(h, token, await callCard(h, token, tool, args));
      },
    };
    const page: Change = {
      name: `${kind} by page`,
      ids,
      ready: async () => {
        const { h, ask, press } = await connectedPage(kind, ON());
        const path = pathIn(await ask());
        return { h, go: () => press(path) };
      },
    };
    return [card, page];
  }),
  {
    name: 'email by code',
    ids: [],
    ready: async () => {
      const { tool, args, connect } = PAGE_KINDS[0] as (typeof PAGE_KINDS)[number];
      const own = { ...onSampleAccounts('CEC_SEND_ENABLED').config, auditCopyUrl: STORE_ADDRESS } as typeof config;
      const { h, token } = await connect({ ...own, config: own });
      const confirm_code = codeIn((await callTool(h, token, tool, args)).text);
      return { h, go: async () => (await callTool(h, token, tool, { ...args, confirm_code })).text };
    },
  },
  {
    name: 'cec_draft_mail',
    ids: [],
    ready: async () => {
      const { connect } = PAGE_KINDS[0] as (typeof PAGE_KINDS)[number];
      const { h, token } = await connect(ON());
      const draft = { alias: 'work', kind: 'new', to: ['x@sample.test'], subject: 'x', body: 'x' };
      return { h, go: async () => (await callTool(h, token, 'cec_draft_mail', draft)).text };
    },
  },
  {
    name: 'cec_save_entry',
    ids: ['a'],
    ready: async () => {
      const own = await connectedOwn([ownEvent()], ON());
      return { h: own.h, go: async () => (await own.save({ event_id: 'a', subject: 'x' })).text };
    },
  },
  {
    name: 'cec_change_event',
    ids: ['a'],
    ready: async () => {
      const own = await connectedOwn([ownMeeting()], ON());
      return byCard(own.h, own.token, await own.change({ subject: 'x' }));
    },
  },
  {
    name: 'cec_cancel_event',
    ids: ['a'],
    ready: async () => {
      const own = await connectedOwn([ownMeeting()], ON());
      return byCard(own.h, own.token, await own.cancel());
    },
  },
  {
    name: 'cec_answer_invite',
    ids: ['a'],
    ready: async () => {
      const own = await connectedOwn([theirMeeting()], ON());
      return byCard(own.h, own.token, await own.answer({ answer: 'accept' }));
    },
  },
  {
    name: 'cec_file_mail',
    ids: ['m-1'],
    ready: async () => {
      const box = await connectedBoxes({ messages: mails(3) }, ON());
      return { h: box.h, go: async () => (await box.file({ message_ids: ['m-1'] })).text };
    },
  },
  {
    name: 'cec_file_many_mails',
    ids: ['m-1', 'm-11'],
    ready: async () => {
      const box = await connectedBoxes({ messages: mails(11) }, ON());
      return byCard(box.h, box.token, await box.fileMany());
    },
  },
  {
    name: 'cec_out_of_office',
    ids: [],
    ready: async () => {
      const box = await connectedBoxes({}, ON());
      return byCard(box.h, box.token, await box.office(TURN_ON));
    },
  },
  {
    name: 'cec_save_contact',
    ids: ['anna'],
    ready: async () => {
      const people = await connectedContacts([fullContact({ companyName: null })], ON());
      return { h: people.h, go: async () => (await people.save({ contact_id: 'anna', company: 'x' })).text };
    },
  },
  {
    name: 'cec_change_contact',
    ids: ['anna'],
    ready: async () => {
      const people = await connectedContacts([fullContact()], ON());
      return byCard(people.h, people.token, await people.change({ company: '' }));
    },
  },
  {
    name: 'cec_save_tasks',
    ids: ['a'],
    ready: async () => {
      const todo = await connectedTasks([sampleList('own', {}, [sampleTask('a')])], ON());
      return { h: todo.h, go: async () => (await todo.save([{ list_id: 'own', task_id: 'a', done: true }])).text };
    },
  },
  {
    name: 'cec_save_shared_tasks',
    ids: ['b'],
    ready: async () => {
      const todo = await connectedTasks([sampleList('team', { isShared: true }, [sampleTask('b')])], ON());
      return byCard(todo.h, todo.token, await todo.saveShared([{ list_id: 'team', task_id: 'b', done: true }]));
    },
  },
];
