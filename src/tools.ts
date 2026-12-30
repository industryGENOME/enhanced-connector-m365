import { createHash } from 'node:crypto';
import {
  inputRequired,
  ProtocolError,
  ProtocolErrorCode,
  type CallToolResult,
  type InputRequiredResult,
  type Tool,
} from '@modelcontextprotocol/server';
import { signaturePathOf } from './accounts/signature-routes.js';
import type { AccountStore, LinkedAccount } from './accounts/store.js';
import { BUSY, BUSY_REASON, inOneCall } from './busy.js';
import { CARD_ADDRESS, CARD_MARK, CARD_PRESS, CARD_SHOW, KEY_FIELD } from './card-view.js';
import { isFilesOnly, type Config } from './config.js';
import { isRunning, isUsable, SHOWS_NOTHING, type Answer, type Approvals, type Client, type Page } from './guardrails/approvals.js';
import type { AuditLog, AuditRow, Outcome } from './guardrails/audit.js';
import { CopyNotWritten } from './guardrails/audit-copy.js';
import { BUTTONS, isButton, type Button, type Card, type CardEnd, type Cards, type CardView } from './guardrails/cards.js';
import type { ConfirmCodes } from './guardrails/confirm.js';
import { CARD_ONLY, fileButtons, FILES_CHANGED, FILES_DECLINED, FILES_WAITING, namesThePage, onThePage, type FileChange } from './guardrails/file-card.js';
import { doingButton, saysAsked, saysState, saysWithdrawn, type PageRequest, type RequestKind, type Requests } from './guardrails/requests.js';
import type { SentBefore } from './guardrails/sent-before.js';
import { addressOf, cardContentOf, factsOf, factsOnPage, MAX_MESSAGE, messageOf, quoted, senderOf, visible, wholeText, type Shown, type ShownPicture } from './guardrails/shown.js';
import { ownWords, untrusted } from './guardrails/untrusted.js';

/** A change to more items than this needs the confirm, whatever the tool. */
const BULK_LIMIT = 10;

/** What a tool gives back. The two kinds of text are kept apart so that Microsoft's is always wrapped. */
export interface ToolResult {
  /** Microsoft's IDs of the items touched. They go into the audit row, so never a name or a subject. */
  itemIds: string[];
  /** The connector's own words. Never put anything that came from Microsoft here. */
  text?: string;
  /** Everything that came from Microsoft, names and subjects included. */
  microsoftText?: string;
  /** Of a draft or an event that is not as it should be: what the card tells the person. It can hold names, so never for Claude. */
  check?: string;
  /** That it withdrew a request for approval, for the audit row. */
  isWithdrawal?: boolean;
}

/** A failure the tool can explain to Claude in the connector's own words. Any other error gets a fixed text. */
export class ToolFailure extends Error {
  /**
   * `reason` is for the app's log. Never put anything that came from Microsoft, or from Claude, in it or in `text`:
   * that goes in `microsoftText`, for Claude alone.
   */
  constructor(
    readonly text: string,
    readonly reason: string,
    readonly microsoftText?: string,
  ) {
    super(text);
  }
}

/** A failure from before a change was begun: it is certain that nothing was changed, unless an ID was saved by then. */
export class NotBegun extends ToolFailure {}

/** An email that was for certain not sent after the yes, though its draft was made and stays. */
export class DraftStays extends ToolFailure {}

/**
 * A sharing link stopped an email before the email itself was made, so it is certain that it was not sent. A draft of
 * it can still be saved.
 */
export class LinkStopped extends ToolFailure {
  constructor(
    text: string,
    reason: string,
    microsoftText: string | undefined,
    /** What the card says, with the names of the files. For the person alone. */
    readonly onCard: string,
  ) {
    super(text, reason, microsoftText);
  }
}

/** What the runner gives a change while it is being made. */
export interface RunContext {
  personId: string;
  /** Writes the items' IDs to the audit row at once. It fails when it cannot, and the change must then stop: always wait for it. */
  saveItemIds(itemIds: string[]): Promise<void>;
  /** Where the person was shown it, for a text that names the place and for the row of what is done later. */
  shownOn: 'card' | 'page';
}

/** A change that has been worked out but not made. */
export interface PlannedAction {
  /** Microsoft's ID of every item it would touch: this is what the bulk limit counts. */
  itemIds: string[];
  /** The account that files come from, where that is another: for the audit row. */
  fromAlias?: string;
  /** Completes "Preview: ..." in the connector's own words. Never put anything that came from Microsoft here. */
  summary: string;
  /** Anything else the person should see before confirming: Microsoft's text, or what Claude asks to send. */
  microsoftText?: string;
  /** IDs the confirm code must hold for as well, such as a person's. They never reach the audit row. */
  boundIds?: string[];
  /** What the box and the full page show. Without it they show the summary, and what came from Microsoft last. */
  shown?: Shown;
  /** The question at the top of the approval card. Without it the card cannot show this yet, and the box asks. */
  cardTitle?: string;
  /** What it is, for the title of the approval page and what that shows. */
  kind?: RequestKind;
  run(context: RunContext): Promise<ToolResult>;
  /** For an email alone: saves what `run` would send as one draft, and sends nothing. */
  saveDraft?(context: RunContext): Promise<ToolResult>;
}

/** What a plan or a read gives instead when a look at Microsoft shows that the tool cannot take what it was given. */
export interface Refusal {
  /** In the connector's own words, never repeating what it was given. The runner adds "Nothing was done." */
  refused: string;
  /** After a yes this means that what was shown is no longer there, so the answer is that of a change. */
  isChange?: boolean;
  /** Anything from Microsoft that helps, such as the names to choose from. */
  microsoftText?: string;
}

type Args = Record<string, unknown>;

interface ToolBase {
  /** Never changed: the person's settings in Claude belong to it. */
  name: string;
  /** What the person reads in Claude's list of tools. */
  title?: string;
  /** Its first sentence says what the tool does: the copy's scope goes right after that one. */
  description: string;
  /** JSON Schema of the tool's own arguments. The alias and the confirm code are added by `listed`. */
  input: Record<string, object>;
  required?: string[];
  /** Only a tool with this mark may use an account that is for files alone. Without it the runner refuses. */
  isFileTool?: true;
  /** Labels that differ from the usual ones of its kind, for a tool that came with the file tools. */
  labels?: { readOnlyHint?: boolean; destructiveHint?: boolean; openWorldHint?: boolean };
  /**
   * Says what is wrong with the arguments, or undefined. Asked before anything else is done with them. In the
   * connector's own words, never repeating what it was given.
   */
  problemWith?(args: Args, account: LinkedAccount): string | undefined;
}

export interface ReadTool extends ToolBase {
  kind: 'read';
  /** Must change nothing: only the alias and the arguments are checked before it runs. */
  read(account: LinkedAccount, args: Args, personId: string): Promise<ToolResult | Refusal>;
}

export interface WriteTool extends ToolBase {
  kind: 'write';
  /** True for send, delete, permanent and out-of-office changes: they always need the confirm. */
  guarded: boolean;
  /** Its description for a client that can show the approval card. Only a tool with one uses the card. */
  onCard?: string;
  /** Its description on a copy with the card for an app that cannot show it, which gets a link to a page. */
  onPage?: string;
  /**
   * Only the card may ask for this one, or for an app that cannot show it the approval page, which shows the same.
   * No box and no code takes their place. Its plan must always give a `cardTitle` and a `fileChange`.
   */
  isCardOnly?: true;
  /**
   * For a tool that can also only look: how it reads for these arguments, or undefined where they ask for a change. A look
   * needs no yes and works on a read-only account, as a tool that reads does. It must change nothing.
   */
  look?(args: Args): ReadTool['read'] | undefined;
  /** Arguments that only such a client is told of. */
  inputOnCard?: Record<string, object>;
  /** Arguments that are told of besides where the approval page asks, which must then show them. */
  inputOnPage?: Record<string, object>;
  /**
   * Works the change out for this person, reading from Microsoft if it must. Only `run` may change anything. `usesCard`
   * says that the person approves on the card, where a file of an email can go in more ways.
   */
  plan(account: LinkedAccount, args: Args, personId: string, usesCard: boolean): Promise<PlannedAction | Refusal>;
}

/** Every tool but cec_list_accounts. */
export type AccountTool = ReadTool | WriteTool;

/** Every tool passes through here, so a name without the prefix stops the app from starting. */
export function defineTools<T extends { name: string }>(tools: readonly T[]): readonly T[] {
  for (const { name } of tools) {
    if (!name.startsWith('cec_')) throw new Error(`Tool name "${name}" must start with cec_`);
  }
  return tools;
}

const LIST_ACCOUNTS = 'cec_list_accounts';
/**
 * `withNames` is for a client that can show the card, which can name one of the signatures, and `withPages` for
 * a copy that can send, where the signature pages are.
 */
const listAccounts = (withNames: boolean, withPages: boolean): Tool => ({
  name: LIST_ACCOUNTS,
  title: 'Accounts: list',
  description: [
    'Lists the accounts linked to this connector.',
    `It gives each by its alias, with the address it signs in with, its type${withNames ? ', its read-only state and the names of its signatures' : ' and its read-only state'}, and says which is for OneDrive files only.`,
    ...(withPages
      ? ['For each account that can send it also gives the address of its signature page. Give the person that address when they want to change a signature or open the settings.']
      : []),
    'Nothing else.',
  ].join(' '),
  inputSchema: { type: 'object', properties: {}, additionalProperties: false },
  annotations: { readOnlyHint: true, openWorldHint: false },
});

const ALIAS = {
  type: 'string',
  description: 'The linked account to use, as named by cec_list_accounts. There is no default.',
};
const CONFIRM_CODE = {
  type: 'string',
  description: 'The confirm code from the preview of this same action. Leave it out to get the preview.',
};

/** What the connector calls its one request to the person, and so what the answer to it is called. */
export const APPROVAL = 'approval';

const DECLINED =
  'The person declined this in the connector. Nothing was done and nothing was saved. Do not ask again unless the person says so.';
const NOT_APPROVED =
  'That is not a valid approval: it was used, has expired or was never given. Nothing was done. Call again, without an answer, to ask the person again.';
const DIFFERENT =
  'This is no longer exactly what the person was shown. Nothing was done. Call again, without an answer, to ask the person again.';
const TOO_LONG = 'This is too long for the approval box';
const HAS_WRITTEN = 'This email has a file that Claude wrote';
const HAS_FORMATTING = 'This email has formatting, which the approval box cannot show';
const ON_PAGE = "Open the connector's own page to see all of it, and press Send there if it is right. Nothing is sent before that.";
const NOT_LOGGED = 'The audit log cannot be written. Nothing was done.';
const NOT_ERRORS: readonly Outcome[] = ['done', 'previewed', 'saved-as-draft', 'asked', 'withdrawn'];

const ON_CARD =
  'A card is waiting for the person in this chat, with everything that would be sent. Nothing was sent and nothing was saved. Only the person may press its buttons: never press them yourself, and do not send this another way. If the person sees no card, tell them that this app cannot show it.';
const NO_CARD = 'This did not come from a card that is waiting for this person. Nothing was done.';
const TOO_LARGE_FOR_CARD = 'The pictures are too large for the card.';
const HAS_EARLIER_CARD = "Claude's app has an earlier version of the approval card, so the person approves this on the connector's page. ";
const CARD_CHANGED = 'This is no longer exactly what the card showed. Nothing was sent and nothing was saved. It needs a new card.';
const CARD_DISCARDED = 'Nothing was sent and nothing was saved. Do not ask again unless the person says so.';
const PRESS_LOST = 'The connector could not take your press, so nothing was done. You can press again.';
const DRAFT_OFFERED = 'The card now offers the person to save it as a draft or to discard it. Leave that to them, and do not send it another way.';
/** What the card calls a choice of another signature, or of another way for a file, next to its buttons. */
const CHOICES = {
  signature: {
    chosen: 'The person chose another signature on the card, which waits with it now. Nothing was sent and nothing was saved.',
    notChosen: 'The signature was not changed.',
  },
  file: {
    chosen: 'The person chose another way for a file on the card, which waits with it now. Nothing was sent and nothing was saved.',
    notChosen: 'The way of the file was not changed.',
  },
};
type Choice = keyof typeof CHOICES;
const isChoice = (value: unknown): value is Choice => typeof value === 'string' && Object.hasOwn(CHOICES, value);

/** The arguments of Claude's call with the person's choice in them. Undefined for a choice that has not the right form. */
function withChoice(args: Args, choice: Choice, { signature, file, as }: Args): Args | undefined {
  if (choice === 'signature') return typeof signature === 'string' ? { ...args, signature } : undefined;
  const { attachments } = args;
  if (typeof as !== 'string' || typeof file !== 'number' || !Array.isArray(attachments) || !(file - 1 in attachments)) return undefined;
  return { ...args, attachments: attachments.map((entry: Args, index) => (index === file - 1 ? { ...entry, as } : entry)) };
}
const PRESSED: Record<Button, string> = {
  send: 'The person pressed Send on the card.',
  draft: 'The person pressed Save as draft on the card.',
  discard: 'The person pressed Discard on the card.',
};
const pressedOn = (button: Button, change: FileChange | undefined) =>
  change && button !== 'draft' ? `The person pressed ${fileButtons(change)[button]} on the card.` : PRESSED[button];

const KEY = { type: 'string', description: "The card's own one-time value." };
/** Not in `required`: a card from before there was one gives none, and must get its answer all the same. */
const VERSION = { type: 'string', description: 'The version of the card. The card fills it in.' };
/**
 * For the card's page alone. They take no alias: the value stands for one card, and so for one account. Hiding
 * them from Claude is up to Claude's app, so the one-time value is what locks them.
 */
const CARD_TOOLS: readonly Tool[] = [
  {
    name: CARD_SHOW,
    title: 'Show the approval card',
    description: 'Gives the approval card what it shows, and is never for Claude to call. Only the page of the card calls it.',
    inputSchema: { type: 'object', properties: { key: KEY, version: VERSION }, required: ['key'], additionalProperties: false },
    annotations: { readOnlyHint: true, openWorldHint: false },
    _meta: { ui: { visibility: ['app'] } },
  },
  {
    name: CARD_PRESS,
    title: 'A button on the approval card',
    description: 'Takes a press on the approval card, and is never for Claude to call. Only the person may press its buttons.',
    inputSchema: {
      type: 'object',
      properties: {
        key: KEY,
        button: { type: 'string', enum: [...BUTTONS, ...Object.keys(CHOICES)] },
        signature: { type: 'string', description: 'With "signature": the name of the signature the person chose, or "none".' },
        file: { type: 'integer', description: 'With "file": the place of the file in "attachments", from 1.' },
        as: { type: 'string', enum: ['copy', 'link'], description: 'With "file": how the person wants it to go.' },
        version: VERSION,
      },
      required: ['key', 'button'],
      additionalProperties: false,
    },
    annotations: { readOnlyHint: false, destructiveHint: true },
    _meta: { ui: { visibility: ['app'] } },
  },
];

/** The person's yes to one exact action, or word that they gave no answer about it. */
interface Reply {
  /** On the card, false means Save as draft. */
  isYes: boolean;
  /** Hash of the action they were shown. */
  action: string;
  from: 'box' | 'page' | 'card';
}

/** What the approval page of a copy with the card needs. */
export interface PageDeps {
  requests: Requests;
  sent: SentBefore;
  /** The IANA name of the mailbox's own time zone, or "UTC" where it cannot be read. It never throws. */
  zoneOf(personId: string, account: LinkedAccount): Promise<string>;
}

type ToolAnswer = string | InputRequiredResult | CallToolResult;

/** One call while it runs. */
interface Entry {
  row: AuditRow;
  saveRow(): Promise<void>;
  /**
   * The address and alias the answer starts with, once the change has been worked out. Kept out of the
   * row, so that it reaches neither the audit log nor the app's log.
   */
  sender?: string;
  /** Whether anything may have been changed at Microsoft: set just before the change begins. */
  hasBegun?: boolean;
  /** Whether IDs were saved since then: from the first of them on, something may have been made. */
  hasSaved?: boolean;
  /** `check` of what was done, for the card. */
  check?: string;
}

/** What became of a change that threw. */
function endAfter(error: unknown, { hasBegun, hasSaved }: Entry): CardEnd {
  if (error instanceof LinkStopped) return 'refused';
  if (error instanceof DraftStays) return 'kept';
  return !hasBegun || (error instanceof NotBegun && !hasSaved) ? 'stopped' : 'unknown';
}

/** What the app said it can show, and nothing else: no name, address or ID. */
function logAsked({ declaresCard, canShowForm, canShowLink }: Client): void {
  const said = (does: boolean) => (does ? 'yes' : 'no');
  console.log(`Approval asked for: card ${said(declaresCard)}, form ${said(canShowForm)}, link ${said(canShowLink)}`);
}

/** A card with the pictures between the lines in it. They are read for this one answer, and are never more than 1 MB. */
async function withPictures(seen: ReturnType<Cards['look']>): Promise<CardView | undefined> {
  const { content } = seen?.view ?? {};
  if (!seen?.pictures || !content?.formatted) return seen?.view;
  const pictures: string[] = [];
  for (const { type, bytes } of seen.pictures) {
    const read = await bytes();
    pictures.push(read ? `data:${type};base64,${Buffer.from(read).toString('base64')}` : '');
  }
  return { ...seen.view, content: { ...content, formatted: { ...content.formatted, pictures } } };
}

const isCardOnly = (tool: AccountTool) => tool.kind === 'write' && tool.isCardOnly === true;

/** A tool as an app without the card is told of it, on a copy where that app gets the approval page. */
function toldOnPage(tool: AccountTool, same: Tool): Tool {
  if (tool.kind === 'write' && tool.onPage !== undefined) {
    // Where there is a page there is no code.
    const { inputSchema } = listed({ ...tool, input: { ...tool.input, ...tool.inputOnPage } }, false);
    return { ...same, description: tool.onPage, inputSchema };
  }
  if (!isCardOnly(tool)) return { ...same, description: namesThePage(tool.description) };
  const input = Object.entries(tool.input).map(([name, field]) => [name, 'description' in field ? { ...field, description: onThePage(String(field.description)) } : field]);
  return {
    ...same,
    description: `${onThePage(tool.description)} Without an answer nothing is done.`,
    inputSchema: { ...same.inputSchema, properties: { ...same.inputSchema.properties, ...Object.fromEntries(input) } },
  };
}

const capitalised = (text: string) => text.charAt(0).toUpperCase() + text.slice(1);

/** What the tool does, which accounts the copy is for, and then the rest. */
function withScope(description: string, scope: string): string {
  const [first = '', ...rest] = description.split(/(?<=\.) /);
  return [first, scope, ...(rest.length > 0 ? [rest.join(' ')] : [])].join('\n');
}

const listed = (tool: AccountTool, hasCode: boolean): Tool => ({
  name: tool.name,
  title: tool.title,
  description: tool.description,
  inputSchema: {
    type: 'object',
    properties: { ...tool.input, alias: ALIAS, ...(tool.kind === 'write' && hasCode ? { confirm_code: CONFIRM_CODE } : {}) },
    required: ['alias', ...(tool.required ?? [])],
    additionalProperties: false,
  },
  // The second lock is Claude's own needs-approval setting, which the person sets; these are hints for it.
  // Any write tool can go over the bulk limit, so all of them are marked.
  annotations: { ...(tool.kind === 'write' ? { readOnlyHint: false, destructiveHint: true } : { readOnlyHint: true }), ...tool.labels },
});

function hash(parts: unknown[]): string {
  const inOrder = (_key: string, value: unknown) =>
    value !== null && typeof value === 'object' && !Array.isArray(value)
      ? Object.fromEntries(Object.entries(value).sort(([a], [b]) => (a < b ? -1 : 1)))
      : value;
  return createHash('sha256').update(JSON.stringify(parts, inOrder)).digest('hex');
}

/** One call as Claude makes it: the same hash only for the same tool, mailbox and arguments. */
const callHashOf = (tool: string, account: LinkedAccount, args: Args) => hash([tool, account.alias, account.identity, args]);

/**
 * One exact action: the same hash only for the same call, address, items and preview, and the same box where there
 * is one.
 */
function hashOf(tool: string, account: LinkedAccount, args: Args, action: PlannedAction, message?: string): string {
  const { itemIds, summary, microsoftText, boundIds } = action;
  const call = callHashOf(tool, account, args);
  return hash([call, account.signInName, itemIds, summary, microsoftText ?? null, boundIds ?? null, message ?? null]);
}

/** What the person is shown of a change. */
const shownOf = ({ shown, summary, microsoftText }: PlannedAction): Shown => shown ?? { action: capitalised(summary), text: microsoftText };

/** The hash that a yes of the person is held to: of the action and of all that they were shown. */
function approvedHashOf(tool: string, account: LinkedAccount, args: Args, action: PlannedAction): string {
  const shown = shownOf(action);
  return hashOf(tool, account, args, action, messageOf(factsOf(account, shown), shown));
}

/** How often the IDs of a change are written anew because the last look found others. */
const MOST_LOOKS = 3;

/** The one way a tool runs. Every guardrail is here, so no tool can leave one out. */
export class ToolRunner {
  readonly #list: readonly Tool[];
  /** The list for a client that can show the approval card. */
  readonly #cardList: readonly Tool[];
  readonly #cards: Cards | undefined;
  readonly #copy: Pick<Config, 'accounts' | 'sendEnabled'>;
  readonly #origin: string;
  readonly #scope: string;
  readonly #tools: readonly AccountTool[];
  readonly #accounts: AccountStore;
  readonly #codes: ConfirmCodes;
  readonly #audit: AuditLog;
  readonly #approvals: Approvals | undefined;
  readonly #page: PageDeps | undefined;

  /**
   * With `approvals` the person approves in the connector's own box, without them with a one-time code. With
   * `cards` as well they approve on a card, where their client can show one. With `page`, which comes with the
   * cards, every other client gets a link to the approval page, and the box is not used any more.
   */
  constructor(
    copy: Pick<Config, 'origin' | 'connectorScope' | 'accounts' | 'sendEnabled'>,
    tools: readonly AccountTool[],
    accounts: AccountStore,
    codes: ConfirmCodes,
    audit: AuditLog,
    approvals?: Approvals,
    cards?: Cards,
    page?: PageDeps,
  ) {
    const { origin, connectorScope, sendEnabled } = copy;
    // Claude may see tools of another copy next to these, so each says which accounts it is for.
    const scoped = (all: readonly Tool[]) =>
      defineTools(all.map((tool) => ({ ...tool, description: withScope(tool.description ?? '', connectorScope) })));
    const all = tools.map((tool) => listed(tool, !approvals));
    const withoutCard = tools.flatMap((tool, index) => {
      const same = all[index] as Tool;
      if (page) return [toldOnPage(tool, same)];
      return isCardOnly(tool) ? [] : [same];
    });
    this.#list = scoped([listAccounts(false, sendEnabled), ...withoutCard]);
    const withCard = tools.map((tool, index) => {
      const same = all[index] as Tool;
      if (tool.kind === 'read' || tool.onCard === undefined) return same;
      const { inputSchema } = listed({ ...tool, input: { ...tool.input, ...tool.inputOnCard } }, !approvals);
      return { ...same, inputSchema, description: tool.onCard, _meta: { ui: { resourceUri: CARD_ADDRESS, visibility: ['model'] } } };
    });
    this.#cardList = scoped([listAccounts(true, sendEnabled), ...withCard, ...CARD_TOOLS]);
    this.#cards = cards;
    this.#approvals = approvals;
    this.#page = page;
    this.#copy = copy;
    this.#origin = origin;
    this.#scope = connectorScope;
    this.#tools = tools;
    this.#accounts = accounts;
    this.#codes = codes;
    this.#audit = audit;
  }

  /** The tools this client is told of. Only one that can show the card is told of the card. */
  listFor({ canShowCard }: Client): readonly Tool[] {
    return this.#cards && canShowCard ? this.#cardList : this.#list;
  }

  /** Runs one call for the person the access token names, and writes its one audit row. */
  async call(
    personId: string,
    name: string,
    args: Args,
    client: Client = SHOWS_NOTHING,
  ): Promise<CallToolResult | InputRequiredResult> {
    // First of all: an earlier version of the page never gets to what a card that waits can do.
    if (this.#cards && (name === CARD_PRESS || name === CARD_SHOW) && args.version !== CARD_MARK && this.#cards.isWaiting(personId, args.key)) {
      return this.#refuseEarlier(this.#cards, personId, name, args.key);
    }
    // Not bound to what the client says it can show: the one-time value is the lock.
    if (this.#cards && name === CARD_PRESS) {
      const { button } = args;
      return isChoice(button) ? this.#chooseOnCard(this.#cards, personId, button, args) : this.#pressCard(this.#cards, personId, args);
    }
    if (this.#cards && name === CARD_SHOW) return this.#showCard(this.#cards, personId, args);
    const { answer, outcome, sender } = await this.#record(personId, (entry) =>
      this.#run(personId, name, args, entry, client),
    );
    if (typeof answer !== 'string') return answer;
    if (outcome === 'refused-tool') throw new ProtocolError(ProtocolErrorCode.InvalidParams, answer);
    const isError = !NOT_ERRORS.includes(outcome);
    const text = sender === undefined ? answer : `From: ${sender}\n${answer}`;
    return { content: [{ type: 'text', text }], ...(isError ? { isError } : {}) };
  }

  /** An app of this person was given the current page of the card. */
  cardWasRead(personId: string): void {
    this.#cards?.hasCurrent(personId);
  }

  /**
   * An earlier version of the card asks for one that waits, or a button was pressed on it. It may not show all that it
   * should, so the card ends and nothing is done.
   */
  async #refuseEarlier(cards: Cards, personId: string, name: string, key: unknown): Promise<CallToolResult> {
    let card: CardView | undefined;
    const { answer } = await this.#record(personId, async ({ row }) => {
      row.tool = name;
      row.outcome = 'refused-code';
      card = this.#endEarlier(cards, personId, key, row);
      if (card) return `${card.title}. ${card.detail}`;
      // It was used or ended while the row was written, so what is told of it now has no content either.
      card = cards.look(personId, key)?.view;
      return NO_CARD;
    });
    const isError = name === CARD_PRESS || !card;
    return { content: [{ type: 'text', text: String(answer) }], ...(card ? { structuredContent: { card } } : {}), ...(isError ? { isError } : {}) };
  }

  /** Ends the card with this value, and gives all that an earlier version of it is told. Undefined when none waits. */
  #endEarlier(cards: Cards, personId: string, key: unknown, row: AuditRow): CardView | undefined {
    const ended = cards.endOutdated(personId, key);
    if (!ended) return undefined;
    Object.assign(row, { alias: ended.alias, outcome: 'refused-code' } satisfies Partial<AuditRow>);
    console.log('Approval card refused: earlier version');
    return ended.view;
  }

  /** The person's full page, which counts as opened from now on. */
  openPage(personId: string, id: string): Page | undefined {
    const page = this.#approvals?.pageById(personId, id);
    if (page && isUsable(page)) page.opened = true;
    return page;
  }

  /** The person pressed a button on their full page. A page answers once, and a send has an audit row of its own. */
  async answerPage(personId: string, id: string, isYes: boolean): Promise<Page | undefined> {
    const page = this.#approvals?.pageById(personId, id);
    if (!page?.asks || !isUsable(page)) return page;
    const { args } = page.asks;
    // From here on no other press and no call of Claude's can use it.
    page.status = 'sending';
    page.asks = undefined;
    if (isYes) {
      const reply: Reply = { isYes, action: page.action, from: 'page' };
      const { answer, outcome, named } = await this.#record(personId, (entry) =>
        this.#run(personId, page.tool, args, entry, SHOWS_NOTHING, reply),
      );
      // Without the From line: the page and the later answer to Claude each put the page's own `sender` first.
      page.result = { outcome, text: `The person pressed Send on the connector's page. ${String(answer)}`, named };
    } else {
      await this.#record(personId, async ({ row }) => {
        Object.assign(row, { tool: page.tool, alias: page.alias, outcome: 'declined' } satisfies Partial<AuditRow>);
        return DECLINED;
      });
      page.result = { outcome: 'declined', text: DECLINED };
    }
    page.status = 'ended';
    return page;
  }

  /** The person's request with this page, on a copy with the card. Looking at it is no answer. */
  requestAt(personId: string, link: string): PageRequest | undefined {
    return this.#page?.requests.byLink(personId, link);
  }

  /** One picture of the email on that page, by its number from 1, only while the request waits. */
  pictureAt(personId: string, link: string, number: string): ShownPicture | undefined {
    const request = this.requestAt(personId, link);
    if (request?.state !== 'waiting' || !/^[1-9]\d?$/.test(number)) return undefined;
    const { content } = request;
    return content && 'pictures' in content ? content.pictures?.list[Number(number) - 1] : undefined;
  }

  /**
   * The person pressed a button on the approval page. The request leaves "waiting" before anything else, so that no other
   * press, no withdrawal and no end of its time can follow. The page then shows what became of it.
   */
  async answerRequest(personId: string, link: string, isYes: boolean): Promise<PageRequest | undefined> {
    const request = this.requestAt(personId, link);
    if (!this.#page || !request) return undefined;
    const { requests, sent } = this.#page;
    if (!requests.leave(request, isYes ? 'sending' : 'not-sent', isYes ? undefined : { text: DECLINED })) return request;
    if (!isYes) {
      await this.#record(personId, async ({ row }) => {
        Object.assign(row, { tool: request.tool, alias: request.alias, outcome: 'declined' } satisfies Partial<AuditRow>);
        return DECLINED;
      });
      return request;
    }
    const sendEnds = sent.begin(personId, request.call);
    const { end, answer, onPage, check } = await this.#carryOut(request);
    sendEnds(end === 'unknown' ? undefined : end === 'sent');
    const state = end === 'sent' ? 'sent' : end === 'unknown' ? 'unsure' : 'not-sent';
    requests.end(request, {
      state,
      result: { text: `The person pressed ${doingButton(request)} on the connector's page. ${answer}`, onPage: state === 'sent' ? check : onPage },
    });
    return request;
  }

  /** Works the action of a request out again and does it, only if it is exactly what the page showed. */
  async #carryOut({ personId, tool, action, args, change, kind }: PageRequest) {
    // As a type of its own, because it is set inside the work below.
    let end = 'stopped' as CardEnd;
    let check: string | undefined;
    const { answer, named } = await this.#record(personId, async (entry) => {
      try {
        const done = await this.#run(personId, tool, args, entry, SHOWS_NOTHING, { isYes: true, action, from: 'page' });
        if (entry.hasBegun) end = 'sent';
        // The card says it too. The page of an email never did.
        if ((change || kind === 'invite') && entry.check !== undefined) check = visible(entry.check);
        return done;
      } catch (error) {
        end = endAfter(error, entry);
        throw error;
      }
    });
    const text = String(answer);
    // What came from Microsoft, such as the name of a file, is for the person as it is, and for Claude it is wrapped.
    return { end, answer: text, onPage: [ownWords(text), ...(named === undefined ? [] : [visible(named)])].join(' '), check };
  }

  /**
   * What the card draws, for the card alone. It holds no one-time value. A card that was drawn anew since gets
   * another one, in `_meta` as the first was: the chat has only the first, which ended with that.
   */
  async #showCard(cards: Cards, personId: string, { key, version }: Args): Promise<CallToolResult> {
    let card: CardView | undefined;
    let next: string | undefined;
    const { answer, outcome } = await this.#record(personId, async ({ row }) => {
      row.tool = CARD_SHOW;
      // Again, because a card that only offers the draft can have come to wait while the row was written.
      if (version !== CARD_MARK) card = this.#endEarlier(cards, personId, key, row);
      if (card) return `${card.title}. ${card.detail}`;
      next = cards.reopen(personId, key);
      const seen = cards.look(personId, next ?? key);
      row.outcome = seen ? 'done' : 'refused-code';
      row.alias = seen?.alias ?? null;
      card = await withPictures(seen);
      // An earlier version gets here as well, for a card that has ended.
      if (seen && version === CARD_MARK) cards.hasCurrent(personId);
      return seen ? 'The card shows this to the person.' : NO_CARD;
    });
    const content: CallToolResult['content'] = [{ type: 'text', text: String(answer) }];
    if (outcome === 'refused-code' && card) return { content, structuredContent: { card } };
    if (outcome !== 'done') return { content, isError: true };
    if (card && card.buttons.length > 0) console.log('Approval card drawn: current version');
    return { content, structuredContent: { card }, ...(next === undefined ? {} : { _meta: { [KEY_FIELD]: next } }) };
  }

  /**
   * The person chose another signature, or another way for a file, on the card. The email is worked out anew with it, and
   * the card gets a new one-time value for just that. When that fails the card stays as it was.
   */
  async #chooseOnCard(cards: Cards, personId: string, choice: Choice, { key, ...chosen }: Args): Promise<CallToolResult> {
    const drawn: { key?: string } = {};
    const { answer, named } = await this.#record(personId, async (entry) => {
      const { row } = entry;
      row.tool = CARD_PRESS;
      const change = cards.change(personId, key);
      const args = change && withChoice(change.card.args, choice, chosen);
      if (!args) {
        row.outcome = 'refused-code';
        return NO_CARD;
      }
      const { alias, tool } = change.card;
      row.alias = alias;
      const redraw = (card: Card) => (drawn.key = change.redraw(card));
      const said = await this.#run(personId, tool, args, entry, { ...SHOWS_NOTHING, canShowCard: true }, undefined, redraw);
      return drawn.key === undefined ? said : CHOICES[choice].chosen;
    });
    const text = ownWords(String(answer));
    const view = await withPictures(cards.look(personId, drawn.key ?? key));
    if (drawn.key !== undefined) {
      return { content: [{ type: 'text', text }], structuredContent: { card: view }, _meta: { [KEY_FIELD]: drawn.key } };
    }
    const why = [CHOICES[choice].notChosen, text, ...(named === undefined ? [] : [visible(named)])].join(' ');
    const card = view && view.buttons.length > 0 ? { ...view, detail: why } : view;
    return { content: [{ type: 'text', text }], ...(card ? { structuredContent: { card } } : {}), isError: true };
  }

  /**
   * The person pressed a button on the card. The card is used up and noted on disk first, so that no other press can
   * use it. Then the action is worked out again, and done only if it is exactly what the card showed.
   */
  async #pressCard(cards: Cards, personId: string, { key, button }: Args): Promise<CallToolResult> {
    // Whether this very press used the card up, and what came of it for the card alone.
    const press: { isTheOne: boolean; change?: FileChange; check?: string; offer?: () => string | undefined } = { isTheOne: false };
    const { answer, outcome, named } = await this.#record(personId, async (entry) => {
      const { row } = entry;
      row.tool = CARD_PRESS;
      const card = isButton(button) ? cards.take(personId, key, button) : undefined;
      if (!card) {
        row.outcome = 'refused-code';
        return NO_CARD;
      }
      press.isTheOne = true;
      press.change = card.fileChange;
      row.alias = card.alias;
      if (button === 'discard') {
        row.outcome = 'declined';
        return card.fileChange ? FILES_DECLINED : CARD_DISCARDED;
      }
      const reply: Reply = { isYes: button === 'send', action: card.action, from: 'card' };
      let end: CardEnd = 'unknown';
      try {
        const done = await this.#run(personId, card.tool, card.args, entry, SHOWS_NOTHING, reply);
        end = !entry.hasBegun ? 'stopped' : button === 'send' ? 'sent' : 'saved';
        press.check = entry.check;
        return done;
      } catch (error) {
        end = endAfter(error, entry);
        if (error instanceof LinkStopped) press.offer = () => card.offerDraft(error.onCard);
        throw error;
      } finally {
        card.settle(end);
      }
    });
    // Good for a draft and for Discard alone: its value goes to the card, in `_meta` as the first one did.
    const next = press.offer?.();
    // Nothing from Microsoft in what Claude is told. What was named by number goes to the person alone.
    const own = ownWords(String(answer));
    const pressed = press.isTheOne && isButton(button) ? `${pressedOn(button, press.change)} ${own}` : own;
    const text = next === undefined ? pressed : `${pressed} ${DRAFT_OFFERED}`;
    const isError = !NOT_ERRORS.includes(outcome) && outcome !== 'declined';
    let card = await withPictures(cards.look(personId, next ?? key));
    const say = (...words: (string | undefined)[]) => card && { ...card, detail: words.filter(Boolean).join(' ') };
    if (press.isTheOne && isError && next === undefined) card = say(own, named === undefined ? undefined : visible(named));
    if (press.check !== undefined) card = say(card?.detail, visible(press.check));
    // It still waits, so the person must be told why nothing came of the press.
    if (card && !press.isTheOne && card.buttons.length > 0) card = say(PRESS_LOST, card.detail);
    return {
      content: [{ type: 'text', text }],
      ...(card ? { structuredContent: { card, ...(press.isTheOne ? {} : { isRepeat: true }) } } : {}),
      ...(next === undefined ? {} : { _meta: { [KEY_FIELD]: next } }),
      ...(isError ? { isError } : {}),
    };
  }

  /** Does something under one audit row. What fails is explained in the answer, never thrown. */
  async #record(
    personId: string,
    work: (entry: Entry) => Promise<ToolAnswer>,
  ): Promise<{ answer: ToolAnswer; outcome: Outcome; sender?: string; named?: string }> {
    const row: AuditRow = {
      tool: null,
      alias: null,
      itemIds: [],
      outcome: 'failed',
      confirmCodeUsed: false,
      approval: 'none',
    };
    let entry: Entry | undefined;
    let answer: ToolAnswer;
    let named: string | undefined;
    try {
      // Before anything else, and it can take seconds: whatever uses something up comes after it, in one step.
      const open = await this.#audit.begin(personId, row);
      const begun: Entry = { row, saveRow: () => open.save() };
      entry = begun;
      try {
        answer = await inOneCall(() => work(begun));
      } finally {
        await open.end();
      }
    } catch (error) {
      const explained = error instanceof ToolFailure ? error : undefined;
      // Otherwise the name only, in the log, and nothing for Claude: a message could carry Microsoft's text.
      console.error(`Tool call failed: ${explained?.reason ?? (error instanceof Error ? error.name : 'unknown')}`);
      row.outcome = 'failed';
      const isStopped = !entry || (error instanceof CopyNotWritten && endAfter(error, entry) === 'stopped');
      const unexplained = isStopped ? NOT_LOGGED : 'The tool failed. If it was making a change, part of it may be done: check before trying again.';
      // Microsoft was busy, and it is certain that nothing was done: every tool says so in the same words.
      const isBusy = explained?.reason === BUSY_REASON && entry !== undefined && endAfter(error, entry) === 'stopped';
      named = isBusy ? undefined : explained?.microsoftText;
      const why = explained && this.#join(personId, explained.text, explained.microsoftText);
      answer = isBusy ? BUSY : (why ?? unexplained);
    }
    return { answer, outcome: row.outcome, sender: entry?.sender, named };
  }

  /**
   * Gives the answer for Claude and fills in the row on the way. The row is saved before each step that
   * reaches Microsoft, so that even a crash shows how far the call got. `pressed` is the answer given on the full
   * page or the card; any other answer of the person comes with `client`. `redraw` is there for another choice on a
   * card: it takes the card with that choice, and gives undefined when the old one no longer waits.
   */
  async #run(
    personId: string,
    name: string,
    allArgs: Args,
    entry: Entry,
    app: Client,
    pressed?: Reply,
    redraw?: (card: Card) => string | undefined,
  ): Promise<ToolAnswer> {
    const { row, saveRow } = entry;
    // First of all, so that the first answer uses the approval up whatever comes of the call.
    const box = app.again && this.#approvals?.takeBox(personId, app.again.state);
    if (name === LIST_ACCOUNTS) {
      row.tool = name;
      const text = this.#describeAccounts(personId, this.#cards !== undefined && app.canShowCard);
      row.outcome = 'done';
      return text;
    }
    const tool = this.#tools.find((candidate) => candidate.name === name);
    if (!tool) {
      row.outcome = 'refused-tool';
      return 'Unknown tool';
    }
    // A press on the card keeps the name of its own tool.
    row.tool ??= name;

    const { alias, confirm_code: code, ...args } = allArgs;
    const isLook = tool.kind === 'read' || tool.look?.(args) !== undefined;
    const account = this.#accountFor(personId, alias, tool, row, !isLook);
    if (typeof account === 'string') return account;
    row.alias = account.alias;
    // Until its app has the current card, a person approves on the page, as in an app that cannot show one.
    const asksAnew = !pressed && !redraw && !isLook && tool.guarded;
    const hasEarlierCard = asksAnew && this.#page !== undefined && app.canShowCard && this.#cards?.isOnPage(personId) === true;
    const client = hasEarlierCard ? { ...app, canShowCard: false } : app;
    let usesPage = this.#page !== undefined && (pressed ? pressed.from === 'page' : !client.canShowCard);
    if (isCardOnly(tool) && pressed?.from !== 'card' && !usesPage && !(this.#cards && client.canShowCard)) {
      row.outcome = 'refused-input';
      return CARD_ONLY;
    }
    /** The connector's own words, where they name a card that this app does not get. */
    const inPlace = (own: string) => (!usesPage ? own : isCardOnly(tool) ? onThePage(own) : namesThePage(own));
    let reply = pressed;
    if (this.#approvals && !isLook) {
      if ('confirm_code' in allArgs) {
        row.outcome = 'refused-input';
        const where = this.#page && !client.canShowCard ? 'on a page of the connector' : "in the connector's own box";
        return `This tool takes no confirm_code: the person approves ${where}. Nothing was done.`;
      }
      const call = callHashOf(name, account, args);
      const hear = (approvals: Approvals) =>
        this.#page ? this.#hearOnPage(this.#page, personId, call, client, entry) : this.#hear(approvals, personId, call, client, box, entry);
      const heard = pressed ?? (redraw ? undefined : hear(this.#approvals));
      if (typeof heard === 'string') return hasEarlierCard && row.outcome === 'asked' ? `${HAS_EARLIER_CARD}${heard}` : heard;
      reply = heard;
    }
    const problem = tool.problemWith?.(args, account);
    if (problem !== undefined) {
      row.outcome = 'refused-input';
      return `${inPlace(problem)} Nothing was done.`;
    }
    await saveRow();

    const finish = (result: ToolResult) => {
      row.itemIds = result.itemIds;
      entry.check = result.check;
      const text = this.#join(personId, result.text, result.microsoftText);
      row.outcome = result.isWithdrawal ? 'withdrawn' : 'done';
      return text;
    };
    const refuse = ({ refused, microsoftText }: Refusal) => {
      row.outcome = 'refused-input';
      return this.#join(personId, `${inPlace(refused)} Nothing was done.`, microsoftText);
    };
    const looked = await (tool.kind === 'read' ? tool.read(account, args, personId) : tool.look?.(args)?.(account, args, personId));
    if (looked) return 'refused' in looked ? refuse(looked) : finish(looked);
    if (tool.kind === 'read') throw new Error('A tool that reads gave no answer');

    let usesCard = reply ? reply.from === 'card' : this.#cards !== undefined && client.canShowCard;
    let action = await tool.plan(account, args, personId, usesCard);
    const isTooLargeForCard = usesCard && !reply && !('refused' in action) && action.shown?.pictures?.isTooLargeForCard === true;
    if (isTooLargeForCard) {
      // Another choice on a card that is there cannot make a page of it, so the card stays as it was.
      if (redraw) return refuse({ refused: TOO_LARGE_FOR_CARD });
      // As for an app that cannot show the card: worked out anew, because only the card offers some choices.
      usesCard = false;
      usesPage = true;
      action = await tool.plan(account, args, personId, usesCard);
    }
    if ('refused' in action) {
      if (!reply || !action.isChange) return refuse(action);
      row.outcome = 'refused-code';
      entry.sender = senderOf(account);
      return reply.from === 'card' ? CARD_CHANGED : DIFFERENT;
    }
    row.itemIds = action.itemIds;
    if (action.fromAlias !== undefined) row.fromAlias = action.fromAlias;
    const needsYes = tool.guarded || action.itemIds.length > BULK_LIMIT;
    const getsCard = this.#cards !== undefined && client.canShowCard && !isTooLargeForCard && tool.onCard !== undefined && action.cardTitle !== undefined;
    // For the times on the approval page. Before the account is looked at again, because this may take a while.
    // Nothing is asked of the mailbox of an account that is for files alone.
    const asksOnPage = needsYes && !reply && !getsCard && !isFilesOnly(this.#copy, account.alias);
    const zone = asksOnPage ? await this.#page?.zoneOf(personId, account) : undefined;
    // Again, because the person may have unlinked the account or turned the switch on in the meantime.
    const still = this.#accountFor(personId, alias, tool, row, true);
    if (typeof still === 'string') return still;
    // From here on every answer says who from, a failure and a refusal included.
    const sender = senderOf(account);
    entry.sender = sender;
    const shownOn = reply?.from === 'page' ? 'page' : 'card';
    const saveItemIds = async (itemIds: string[]) => {
      entry.hasSaved = true;
      row.itemIds = itemIds;
      await saveRow();
    };
    /** Set once there is a yes: whether it holds for this change as well. */
    let isApproved: ((now: PlannedAction, account: LinkedAccount) => boolean) | undefined;
    const changedSince = () => {
      row.outcome = reply || isApproved ? 'refused-code' : 'refused-input';
      if (!reply) return `What this would change is no longer exactly what it was. Nothing was done. Call again${isApproved ? ' without a code for a new preview' : ''}.`;
      if (reply.from !== 'card') return DIFFERENT;
      return shownOf(action).fileChange ? FILES_CHANGED : CARD_CHANGED;
    };
    /**
     * Writes the row with the IDs, and gives the change that may begin right after it, or the refusal. With the locked copy
     * that wait can take seconds, so the change is then worked out anew: after a yes, whose hash `isApproved` compares, it
     * must be the same, and otherwise the new one is made. Its IDs must be in the row that was written.
     */
    const lastLook = async (): Promise<PlannedAction | string> => {
      for (let turn = 0; turn < MOST_LOOKS; turn += 1) {
        await saveRow();
        const last = this.#accountFor(personId, alias, tool, row, true);
        if (typeof last === 'string') return last;
        let now: PlannedAction = action;
        if (this.#audit.hasCopy) {
          const planned = await tool.plan(last, args, personId, usesCard);
          // Without a wait from here on.
          const current = this.#accountFor(personId, alias, tool, row, true);
          if (typeof current === 'string') return current;
          if (isApproved) {
            if ('refused' in planned || !isApproved(planned, current)) return changedSince();
          } else {
            if ('refused' in planned) return refuse(planned);
            // It needs the person by now, or it is of another account.
            if (planned.itemIds.length > BULK_LIMIT || current.identity !== account.identity) return changedSince();
          }
          now = planned;
        }
        if (now.itemIds.length === row.itemIds.length && now.itemIds.every((id, at) => id === row.itemIds[at]) && now.fromAlias === row.fromAlias) {
          entry.hasBegun = true;
          return now;
        }
        row.itemIds = now.itemIds;
        row.fromAlias = now.fromAlias;
      }
      return changedSince();
    };
    if (this.#approvals && (needsYes || reply)) {
      const shown = shownOf(action);
      const facts = factsOf(account, shown);
      const message = messageOf(facts, shown);
      const exact = approvedHashOf(name, account, args, action);
      // The box has no room for what is in such a file, so it is never used for one, however short.
      const whyPage = shown.written?.length ? HAS_WRITTEN : shown.isFormatted ? HAS_FORMATTING : message.length > MAX_MESSAGE ? TOO_LONG : undefined;
      if (reply && reply.action !== exact) return changedSince();
      if (reply) isApproved = (now, current) => reply.action === approvedHashOf(name, current, args, now);
      if (!reply && this.#cards && getsCard && action.cardTitle !== undefined) {
        const card: Card = {
          personId,
          call: callHashOf(name, account, args),
          action: exact,
          tool: name,
          alias: account.alias,
          args: allArgs,
          title: action.cardTitle,
          content: cardContentOf(account, shown, this.#signaturePageOf(account)),
          pictures: shown.pictures?.list,
          buttons: action.saveDraft ? BUTTONS : ['send', 'discard'],
          fileChange: shown.fileChange,
          count: shown.count,
        };
        // The page that took the place of a card ends when the card is back, so that one call never waits on both.
        const onPage = redraw ? undefined : this.#page?.requests.byCall(personId, card.call);
        if (onPage?.isForCard && !this.#page?.requests.leave(onPage, 'withdrawn', { text: saysWithdrawn(onPage) })) {
          return this.#tellStanding(onPage, entry);
        }
        const key = redraw ? redraw(card) : this.#cards.ask(card);
        if (key === undefined) {
          row.outcome = 'refused-code';
          return NO_CARD;
        }
        if (!redraw) logAsked(client);
        row.outcome = 'asked';
        // The value is in `_meta` alone, which is not meant for Claude. The card asks for the rest itself.
        return { content: [{ type: 'text', text: `From: ${sender}\n${shown.fileChange ? FILES_WAITING : ON_CARD}` }], _meta: { [KEY_FIELD]: key } };
      }
      if (!reply && this.#page) {
        const { requests } = this.#page;
        const call = callHashOf(name, account, args);
        // Again, because the same call may have made one while this one was being worked out.
        const standing = requests.byCall(personId, call);
        const why = isTooLargeForCard ? `${TOO_LARGE_FOR_CARD} ` : hasEarlierCard ? HAS_EARLIER_CARD : '';
        if (standing) return `${standing.state === 'waiting' ? why : ''}${this.#tellStanding(standing, entry)}`;
        const { alias: known, identity } = account;
        const isEmail = action.saveDraft !== undefined;
        // One of the current version can still wait for the same call, and only one of the two may send.
        if (hasEarlierCard) this.#cards?.replace(personId, call);
        const { cardTitle: title } = action;
        const { fileChange, count } = shown;
        const change = fileChange && title !== undefined ? { title, fileChange, count } : undefined;
        const request = requests.ask(
          { personId, call, action: exact, tool: name, alias: known, identity, sender, args: allArgs, kind: action.kind, change, zone: zone ?? 'UTC', isForCard: hasEarlierCard },
          (link) => {
            if (change) return cardContentOf(account, shown);
            const { pictures } = shown;
            const look = pictures?.lookAt(pictures.list.map((_, index) => `/approvals/${link}/pictures/${index + 1}`)) ?? shown.look;
            return { facts: factsOnPage(account, shown, isEmail), pictures, ...wholeText({ ...shown, look }, true) };
          },
        );
        logAsked(client);
        row.outcome = 'asked';
        return `${why}${saysAsked(request, this.#origin)}`;
      }
      if (!reply && whyPage === undefined && client.canShowForm) {
        row.outcome = 'asked';
        return inputRequired({
          inputRequests: {
            [APPROVAL]: inputRequired.elicit({ message, requestedSchema: { type: 'object', properties: {} } }),
          },
          requestState: this.#approvals.askInBox(personId, exact),
        });
      }
      if (!reply && whyPage !== undefined && client.canShowLink) {
        const call = callHashOf(name, account, args);
        // Again, because the same call may have been given a page while this one was being worked out.
        const standing = this.#approvals.pageByCall(personId, call);
        if (standing) {
          const told = this.#hearOfPage(this.#approvals, standing, undefined, entry);
          if (typeof told === 'string') return told;
        }
        const page = this.#approvals.askOnPage({
          personId,
          call,
          action: exact,
          tool: name,
          alias: account.alias,
          sender,
          asks: { args: allArgs, facts, ...wholeText(shown) },
        });
        row.outcome = 'asked';
        return inputRequired({
          inputRequests: {
            [APPROVAL]: inputRequired.elicitUrl({ message: `${whyPage}. ${ON_PAGE}`, url: `${this.#origin}/approvals/${page.id}` }),
          },
          requestState: page.state,
        });
      }
      if (!reply?.isYes) {
        const cannotShow =
          whyPage === undefined
            ? "This client cannot show the connector's approval box."
            : `${whyPage}, and this client cannot show the link to the connector's full page.`;
        const why = reply ? 'The person did not answer.' : cannotShow;
        if (!action.saveDraft) {
          row.outcome = 'not-answered';
          return `${why} Nothing was done, and nothing was saved. Tell the person.`;
        }
        const last = await lastLook();
        if (typeof last === 'string') return last;
        if (!last.saveDraft) return changedSince();
        const draft = await last.saveDraft({ personId, saveItemIds, shownOn });
        row.itemIds = draft.itemIds;
        entry.check = draft.check;
        row.outcome = 'saved-as-draft';
        const saved = this.#join(personId, draft.text, draft.microsoftText);
        return reply?.from === 'card' ? saved : `${why} ${saved}`;
      }
      row.approval = reply.from;
    } else if (needsYes) {
      const hash = hashOf(name, account, args, action);
      // Joined before any code is looked at, so that one inside Microsoft's text is already cancelled.
      const own = `Preview: ${action.summary}.`;
      const details = this.#join(personId, undefined, action.microsoftText);
      if (code === undefined) {
        const lines = [own, `Confirm code ${this.#codes.issue(personId, hash)}, valid 10 minutes, once.`, 'Nothing was done yet.'];
        row.outcome = 'previewed';
        return [...lines, ...(details ? [details] : [])].join('\n');
      }
      if (!this.#codes.use(personId, code, hash)) {
        row.outcome = 'refused-code';
        return 'That confirm code was used, has expired or is not for this exact action. Call again without a code for a new preview. Nothing was done.';
      }
      row.confirmCodeUsed = true;
      row.approval = 'code';
      isApproved = (now, current) => hash === hashOf(name, current, args, now);
    }
    const last = await lastLook();
    if (typeof last === 'string') return last;
    return finish(await last.run({ personId, saveItemIds, shownOn }));
  }

  /**
   * What the person has said about this call so far: the answer for Claude when that settles it, and undefined
   * when they have not been asked. Only an `accept` that points to a waiting approval of their own is a yes.
   *
   */
  #hear(
    approvals: Approvals,
    personId: string,
    call: string,
    { again }: Client,
    box: ReturnType<Approvals['takeBox']>,
    entry: Entry,
  ): string | Reply | undefined {
    const { row } = entry;
    const page = again ? approvals.pageByState(personId, again.state) : approvals.pageByCall(personId, call);
    if (page) {
      if (page.call === call) return this.#hearOfPage(approvals, page, again?.answer, entry);
      row.outcome = 'refused-code';
      return DIFFERENT;
    }
    if (!again) return undefined;
    if (box && again.answer === 'decline') {
      row.outcome = 'declined';
      return DECLINED;
    }
    // Not bound to the 5 minutes: a box that was left alone ends later than that, and a draft needs no yes.
    if (box && again.answer === 'cancel') return { isYes: false, action: box.action, from: 'box' };
    if (box?.inTime && again.answer === 'accept') return { isYes: true, action: box.action, from: 'box' };
    row.outcome = 'refused-code';
    return NOT_APPROVED;
  }

  /**
   * The same on a copy with the card. An answer can only be to a box or a held-open link from before, so it
   * approves nothing, and nothing is saved either. The same call again gives the request that stands for it.
   */
  #hearOnPage({ requests }: PageDeps, personId: string, call: string, { again, canShowCard }: Client, entry: Entry): string | undefined {
    if (again) {
      entry.row.outcome = 'refused-code';
      return NOT_APPROVED;
    }
    const standing = canShowCard ? undefined : requests.byCall(personId, call);
    return standing && this.#tellStanding(standing, entry);
  }

  #tellStanding(standing: PageRequest, entry: Entry): string {
    entry.sender = standing.sender;
    const isWaiting = standing.state === 'waiting';
    entry.row.outcome = isWaiting ? 'asked' : 'not-answered';
    return isWaiting ? saysAsked(standing, this.#origin) : `${saysState(standing)} Its request is ${standing.id}, for cec_approval_status.`;
  }

  /** What Claude is told of a full page. An `accept` here only means that the person followed the link. */
  #hearOfPage(approvals: Approvals, page: Page, answer: Answer | undefined, entry: Entry): string | Reply {
    const { row } = entry;
    entry.sender = page.sender;
    if (page.result) {
      const { outcome, text } = page.result;
      row.outcome = outcome;
      page.told = true;
      // What was sent, or may have been, is told for as long as the page would last. The rest may be asked anew.
      if (outcome !== 'done' && outcome !== 'failed') approvals.remove(page);
      return text;
    }
    row.outcome = 'not-answered';
    if (page.status === 'sending') return 'The person has answered on the page, and it is being done now. Call again in a moment to hear the result.';
    if (answer === 'decline') {
      approvals.remove(page);
      row.outcome = 'declined';
      return DECLINED;
    }
    if (isRunning(page) && (answer !== 'cancel' || page.opened)) {
      return answer === 'cancel'
        ? 'Nothing was sent yet. The person has the page open and can still press Send there, within 10 minutes of when they were asked. Do not send it another way.'
        : 'The person has not pressed Send on the page yet. Nothing was sent. Wait until they say that they have, and then call again to hear the result.';
    }
    approvals.remove(page);
    if (answer === 'cancel') {
      // Until the draft is saved, as for a cancelled box: a stop on the way must not leave "nothing was done".
      row.outcome = 'failed';
      return { isYes: false, action: page.action, from: 'page' };
    }
    return 'The page has expired and Send was not pressed. Nothing was done. Call again, without an answer, for a new page.';
  }

  /** The linked account this tool may use now, or the refusal for Claude. Never any other account. */
  #accountFor(personId: string, alias: unknown, tool: AccountTool, row: AuditRow, isChange: boolean): LinkedAccount | string {
    const accounts = this.#accounts.list(personId);
    const account = accounts.find((candidate) => candidate.alias === alias);
    if (!account) {
      row.outcome = 'refused-alias';
      const problem = typeof alias === 'string' ? `No account "${alias}" on this connector.` : 'No account alias was given.';
      return `${problem}\n${this.#scope}\nLinked: ${accounts.map((other) => other.alias).join(', ') || 'none'}. Nothing was done.`;
    }
    // Before the read-only switch, which would tell the person to allow what is refused all the same.
    if (!tool.isFileTool && isFilesOnly(this.#copy, account.alias)) {
      row.alias = account.alias;
      row.outcome = 'refused-files-only';
      return `"${account.alias}" is linked for OneDrive files only, so this tool cannot use it. Nothing was done. Do not use another account by yourself: tell the person, and wait for them to say which.`;
    }
    if (isChange && account.readOnly) {
      row.alias = account.alias;
      row.outcome = 'refused-read-only';
      return `"${account.alias}" is read-only. Turn it off on the Linked accounts page to allow changes. Nothing was done.`;
    }
    return account;
  }

  /** Puts the connector's words before Microsoft's, wrapping those and cancelling any code in them. */
  #join(personId: string, own: string | undefined, microsoftText: string | undefined): string {
    if (microsoftText === undefined) return own ?? '';
    this.#codes.cancelThoseIn(personId, microsoftText);
    return [...(own ? [own] : []), untrusted(microsoftText)].join('\n');
  }

  /** The address of the account's signature page on this copy, or undefined where it has none. */
  #signaturePageOf({ alias }: LinkedAccount): string | undefined {
    const path = signaturePathOf(this.#copy, alias);
    return path && this.#origin + path;
  }

  /** Board screen 1, with the address. No ID or secret name reaches Claude. */
  #describeAccounts(personId: string, withSignatures: boolean): string {
    const lines = this.#accounts.list(personId).map((account) => {
      const { alias, type, readOnly } = account;
      const line = `${alias} · ${addressOf(account)} · ${type} account · read-only ${readOnly ? 'on' : 'off'}`;
      if (isFilesOnly(this.#copy, alias)) return `${line} · OneDrive files only`;
      const page = this.#signaturePageOf(account);
      const link = page === undefined ? '' : ` · signature page: ${page}`;
      if (!withSignatures) return line + link;
      // The names alone: Claude cannot read what is in one.
      const names = this.#accounts.signaturesOf(account).map(({ name }) => quoted(name));
      return `${line} · ${names.length > 0 ? `signatures: ${names.join(', ')}` : 'no signatures'}${link}`;
    });
    if (lines.length === 0) lines.push('No accounts linked yet');
    return [...lines, `Manage accounts: ${this.#origin}/accounts`].join('\n');
  }
}
