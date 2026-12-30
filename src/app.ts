import { Hono } from 'hono';
import { bodyLimit } from 'hono/body-limit';
import { csrf } from 'hono/csrf';
import { HTTPException } from 'hono/http-exception';
import type { JWK } from 'jose';
import type { SecretStore } from './accounts/key-vault.js';
import { accountRoutes } from './accounts/routes.js';
import { browserSession } from './accounts/session.js';
import { signatureChoice } from './accounts/signature-choice.js';
import { SIGNATURE_PATH, signatureRoutes } from './accounts/signature-routes.js';
import { MAX_SIGNATURE_REQUEST, SIGNATURE_SCRIPT_SOURCE } from './accounts/signature-script.js';
import { AccountStore, type LinkedAccount } from './accounts/store.js';
import { savesFiles, type Account, type Config } from './config.js';
import { approvalRoutes } from './guardrails/approval-routes.js';
import { approvalStatusTool } from './guardrails/approval-status.js';
import { Approvals } from './guardrails/approvals.js';
import { AuditLog } from './guardrails/audit.js';
import { AuditCopy, AuditStore } from './guardrails/audit-copy.js';
import { Cards } from './guardrails/cards.js';
import { ConfirmCodes } from './guardrails/confirm.js';
import { requestRoutes } from './guardrails/request-routes.js';
import { Requests } from './guardrails/requests.js';
import { SentBefore } from './guardrails/sent-before.js';
import { HeldPictures } from './held-pictures.js';
import { mcpRoutes } from './mcp.js';
import { answerInviteTool } from './microsoft/answer-invite.js';
import { createAttachments } from './microsoft/attachments.js';
import { listEventsTool, readEventTool } from './microsoft/calendar.js';
import { cancelEventTool } from './microsoft/cancel-event.js';
import { changeEventTool } from './microsoft/change-event.js';
import { changeContactTool } from './microsoft/change-contact.js';
import { copyFilesTool, moveFilesTool } from './microsoft/copy-move.js';
import { createEventTool } from './microsoft/create-event.js';
import { draftMailTool } from './microsoft/draft-mail.js';
import { endLinkTool, fileAccessTool } from './microsoft/file-access.js';
import { createFileClient } from './microsoft/file-client.js';
import { FileJobs, fileJobTool } from './microsoft/file-jobs.js';
import { fileMailTool, fileManyMailsTool } from './microsoft/file-mail.js';
import { findContactsTool } from './microsoft/find-contacts.js';
import { findFilesTool } from './microsoft/find-files.js';
import { findPeopleTool } from './microsoft/find-people.js';
import { findTimesTool } from './microsoft/find-times.js';
import { createGraphClient, Outbox } from './microsoft/graph.js';
import { handOverPictureTool } from './microsoft/hand-over-picture.js';
import { listWorkAreaTool } from './microsoft/list-work-area.js';
import { listChannelsTool } from './microsoft/list-channels.js';
import { listChatsTool } from './microsoft/list-chats.js';
import { listPlansTool } from './microsoft/list-plans.js';
import { listTasksTool, readTaskTool } from './microsoft/list-tasks.js';
import { listMailFoldersTool } from './microsoft/mail-folders.js';
import { FileOpens } from './microsoft/open-file.js';
import { outOfOfficeTool } from './microsoft/out-of-office.js';
import type { PermissionRow } from './microsoft/permissions.js';
import { postChannelMessageTool } from './microsoft/post-channel-message.js';
import { readChannelTool } from './microsoft/read-channel.js';
import { readChatTool } from './microsoft/read-chat.js';
import { readMailTool } from './microsoft/read-mail.js';
import { forwardMailTool, replyMailTool } from './microsoft/reply-mail.js';
import { saveAttachmentsTool } from './microsoft/save-attachments.js';
import { saveContactTool } from './microsoft/save-contact.js';
import { saveEntryTool } from './microsoft/save-entry.js';
import { FileSaves } from './microsoft/save-file.js';
import { saveSharedTasksTool, saveTasksTool } from './microsoft/save-tasks.js';
import { SavingJobs } from './microsoft/saving-jobs.js';
import { savingWords } from './microsoft/saving-words.js';
import { searchMailTool } from './microsoft/search-mail.js';
import { searchTeamsTool } from './microsoft/search-teams.js';
import { sendChatMessageTool } from './microsoft/send-chat-message.js';
import { sendMailTool } from './microsoft/send-mail.js';
import { shareFilesTool } from './microsoft/share-files.js';
import { createMicrosoftClient } from './microsoft/sign-in.js';
import { createTextPictures } from './microsoft/text-pictures.js';
import { ianaOf, timeZoneOf } from './microsoft/time-zone.js';
import { Uploads, UPLOADS } from './microsoft/uploads.js';
import { GrantStore } from './oauth/grant-store.js';
import { oauthRoutes } from './oauth/routes.js';
import { createSigner } from './oauth/signer.js';
import { TokenIssuer } from './oauth/tokens.js';
import { signatureTooLargePage } from './signature-page.js';
import { TempFiles } from './temp-files.js';
import { ToolRunner, type AccountTool } from './tools.js';

export interface AppDeps {
  config: Config;
  /** Private EC P-256 key that signs everything the connector issues to Claude. */
  signingKey: JWK;
  /** Folder for one-time codes, refresh-token state, account records and the audit log. Holds no token. */
  stateDir: string;
  /** Folder for copies of files on their way, on the app's own temporary disk. It is emptied at the start. */
  tempDir: string;
  permissions: readonly PermissionRow[];
  fetch: typeof fetch;
  /** Proves the connector to Microsoft without a client secret. */
  clientAssertion: (account: Account) => Promise<string>;
  /** The app's own pass for Azure's storage, for the locked copy of the audit log and nothing else. */
  auditCopyPass: () => Promise<string>;
  /** Holds each account's Microsoft refresh token. */
  secrets: SecretStore;
  /** Tools besides the app's own, which are cec_list_accounts and those the copy's switches turn on. */
  tools: readonly AccountTool[];
}

export async function createApp(deps: AppDeps): Promise<Hono> {
  const { config } = deps;
  const resource = `${config.origin}/mcp`;
  const signer = await createSigner(config.origin, resource, deps.signingKey);
  const tokens = new TokenIssuer(signer, new GrantStore(deps.stateDir));
  const microsoft = createMicrosoftClient(config.origin, deps.fetch, deps.clientAssertion);
  const accounts = new AccountStore(deps.stateDir, deps.secrets);
  const session = browserSession(signer);
  const codes = new ConfirmCodes(deps.stateDir);
  // Every tool, press, upload, download and background job begins its row in this one log, so none has a way around the copy.
  const copy = config.auditCopyUrl === undefined ? undefined : new AuditCopy(deps.stateDir, new AuditStore({ container: config.auditCopyUrl, pass: deps.auditCopyPass, fetch: deps.fetch }));
  const audit = new AuditLog(deps.stateDir, (person) => accounts.microsoftAccountOf(person), config.auditRetentionYears, copy);
  // One for all of them, so that the requests of every tool count together.
  const outbox = new Outbox();
  const graph = createGraphClient({ configured: config.accounts, accounts, microsoft, fetch: deps.fetch, outbox });
  const box = config.approvalBoxEnabled;
  const hasCard = box && config.approvalCardEnabled;
  const sent = new SentBefore();
  // For every app that cannot show the card, on a copy that has it.
  const requests = hasCard ? new Requests(sent) : undefined;
  const signatures = signatureChoice(accounts, hasCard);
  const fileClient = createFileClient(deps.fetch, outbox);
  const attachments = createAttachments(graph, fileClient, {
    readsMail: config.mailReadEnabled,
    sharesLinks: config.sharingLinksEnabled,
    // Only the card shows the choice. On the copy that warns of copies every file goes as one.
    offersLinks: hasCard && !config.warnsOfCopies,
    // The firm's name is the copy's own. Only the card shows the warning, so without it nothing is looked up.
    leaves: hasCard && config.warnsOfCopies ? 'the firm' : undefined,
    accounts: hasCard && config.filesEnabled ? accounts : undefined,
  });
  const jobs = new FileJobs();
  const words = savingWords(config.filesEnabled);
  const temp = savesFiles(config) ? new TempFiles(deps.tempDir) : undefined;
  // One way in for the bytes that a program sends, whatever they are for.
  const uploads = new Uploads(config.origin);
  // In a folder of their own, so that they and the files on their way do not wait for each other.
  const held = config.sendEnabled && hasCard ? new HeldPictures(`${deps.tempDir}-pictures`) : undefined;
  const textPictures = createTextPictures(held, attachments, config.mailReadEnabled);
  const saves = temp && new FileSaves({ uploads, graph, client: fileClient, jobs, temp, accounts, audit, words });
  const opens = config.filesEnabled ? new FileOpens({ origin: config.origin, graph, client: fileClient, accounts, audit }) : undefined;
  const saving = temp && new SavingJobs({ client: fileClient, jobs, temp, accounts, audit, words });
  // Where its switch is off a tool does not exist, so no account switch or code can reach it.
  const switched = [
    ...(config.sendEnabled ? [sendMailTool(graph, box, signatures, attachments, textPictures), listWorkAreaTool(graph)] : []),
    ...(config.invitesEnabled ? [createEventTool(graph, box, config.calendarEnabled)] : []),
    ...(config.teamsEnabled ? [sendChatMessageTool(graph, box, hasCard), postChannelMessageTool(graph, box, hasCard)] : []),
    ...(config.mailReadEnabled ? [searchMailTool(graph), readMailTool(graph)] : []),
    ...(config.sendEnabled && config.mailReadEnabled
      ? [replyMailTool(graph, box, signatures, attachments, textPictures), forwardMailTool(graph, box, signatures, attachments, textPictures)]
      : []),
    // It asks for no approval, so it is for every client, also one that cannot show the card.
    ...(config.sendEnabled && hasCard ? [draftMailTool(graph, signatures, attachments, textPictures, config.mailReadEnabled)] : []),
    // The card or the page shows the pictures, so without them there is no way in either.
    ...(held ? [handOverPictureTool(held, uploads, accounts)] : []),
    // Those for saving come with either switch, and the others only with that for all file tools.
    ...(temp && saves && saving
      ? [
          findFilesTool(graph),
          fileJobTool(graph, jobs, words),
          ...(opens ? [copyFilesTool(graph, jobs), moveFilesTool(graph)] : []),
          saves.tool(),
          ...(config.mailReadEnabled ? [saveAttachmentsTool(graph, fileClient, temp, saving, words)] : []),
          ...(opens
            ? [shareFilesTool(graph, fileClient, jobs, temp, accounts, saving), opens.tool(), fileAccessTool(graph), endLinkTool(graph)]
            : []),
        ]
      : []),
    ...(config.calendarEnabled
      ? [listEventsTool(graph), readEventTool(graph), findPeopleTool(graph), findTimesTool(graph), saveEntryTool(graph, config.invitesEnabled)]
      : []),
    // Whatever goes to other people from the calendar needs the invites switch as well.
    ...(config.calendarEnabled && config.invitesEnabled ? [changeEventTool(graph), answerInviteTool(graph)] : []),
    // Cancelling has a switch of its own on top of those two.
    ...(config.calendarEnabled && config.invitesEnabled && config.cancelEnabled ? [cancelEventTool(graph)] : []),
    ...(config.mailboxEnabled ? [listMailFoldersTool(graph), fileMailTool(graph), fileManyMailsTool(graph), outOfOfficeTool(graph)] : []),
    // Without the switch for sending in Teams, and that one without this.
    ...(config.teamsReadEnabled ? [listChatsTool(graph), readChatTool(graph), listChannelsTool(graph), readChannelTool(graph), searchTeamsTool(graph)] : []),
    ...(config.contactsEnabled ? [findContactsTool(graph), saveContactTool(graph), changeContactTool(graph)] : []),
    ...(config.tasksEnabled ? [listTasksTool(graph), readTaskTool(graph), listPlansTool(graph), saveTasksTool(graph), saveSharedTasksTool(graph)] : []),
    ...(requests ? [approvalStatusTool(requests)] : []),
  ];
  const approvals = box ? new Approvals() : undefined;
  const cards = hasCard ? new Cards(deps.stateDir, sent) : undefined;
  const zoneOf = async (personId: string, account: LinkedAccount) => ianaOf((await timeZoneOf(graph, personId, account)) ?? '') ?? 'UTC';
  const page = requests && { requests, sent, zoneOf };
  const tools = new ToolRunner(config, [...switched, ...deps.tools], accounts, codes, audit, approvals, cards, page);

  const app = new Hono();
  app.use(async (c, next) => {
    await next();
    c.header('Cache-Control', 'no-store');
    c.header('X-Content-Type-Options', 'nosniff');
    c.header('Referrer-Policy', 'no-referrer');
    c.header('Strict-Transport-Security', 'max-age=31536000');
    // The signature page and the full page show a picture that is in the page itself. No other page may. The page
    // with an email also shows those between its lines, each from an address of its own.
    const isSignaturePage = c.req.path === SIGNATURE_PATH;
    const pictures = isSignaturePage ? ' img-src data:;' : c.req.path.startsWith('/approvals/') ? " img-src 'self' data:;" : '';
    // Only the signature page runs a script, and only the connector's own.
    const script = isSignaturePage ? ` script-src ${SIGNATURE_SCRIPT_SOURCE};` : '';
    // No form-action: browsers apply it to the redirect after a form too, which would stop the
    // account button from reaching Microsoft's sign-in page.
    c.header(
      'Content-Security-Policy',
      `default-src 'none';${pictures}${script} style-src 'unsafe-inline'; base-uri 'none'; frame-ancestors 'none'`,
    );
  });
  const usualLimit = bodyLimit({ maxSize: 1024 * 1024 });
  // A signature comes with its pictures.
  const signatureLimit = bodyLimit({
    maxSize: MAX_SIGNATURE_REQUEST,
    onError: (c) => c.html(signatureTooLargePage(config.copyLabel), 413),
  });
  app.use((c, next) => {
    // A piece of a file is larger. Its bytes are counted where it is taken in.
    if ((saves || held) && c.req.path.startsWith(UPLOADS)) return next();
    return (c.req.path === SIGNATURE_PATH ? signatureLimit : usualLimit)(c, next);
  });
  app.onError((error, c) => {
    if (error instanceof HTTPException) return error.getResponse();
    // The name only: a message could carry part of a request.
    console.error(`Request failed: ${error.name}`);
    return c.json({ error: 'server_error' }, 500);
  });
  // Only our own pages may send these forms, or another site could press a button for the person. With
  // no-referrer above, browsers send `Origin: null`, so in practice this rests on Sec-Fetch-Site.
  const ownFormsOnly = csrf({ origin: config.origin });
  app.use('/accounts/*', ownFormsOnly);
  app.use('/connect/*', ownFormsOnly);
  // For the container's health probes. Open to anyone, so it says nothing about the copy.
  app.get('/health', (c) => c.text('ok'));
  if (saves || held) app.route('/', uploads.routes());
  if (opens) app.route('/', opens.routes());
  app.route('/', oauthRoutes({ ...deps, resource, signer, tokens, microsoft, accounts, session, requests }));
  app.route('/', accountRoutes(config, accounts, session));
  // Only an email has a signature, so where none can be sent there is no page for it.
  if (config.sendEnabled) app.route('/', signatureRoutes(config, accounts, session));
  if (box) {
    app.use('/approvals/*', ownFormsOnly);
    app.route('/', hasCard ? requestRoutes(config, tools, session) : approvalRoutes(config, tools, session));
  }
  app.route('/', mcpRoutes(config, tokens, tools));
  return app;
}
