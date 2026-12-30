import { CONNECTOR_NAME, type Account, type Config } from './config.js';

type Settings = Readonly<Record<string, string | undefined>>;

/** Reads one setting. The app must not start without it. */
export function setting(from: Settings, name: string): string {
  const value = from[name];
  if (!value) throw new Error(`Setting ${name} is missing`);
  return value;
}

/** Off unless the setting is exactly `true`. Anything but `true`, `false` or no setting stops the app. */
function readSwitch(from: Settings, name: string): boolean {
  const value = from[name] ?? 'false';
  if (value !== 'true' && value !== 'false') throw new Error(`Setting ${name} must be true or false`);
  return value === 'true';
}

/** One line of plain text for Claude, or undefined without the setting. Anything else stops the app. */
function readLine(from: Settings, name: string, most: number): string | undefined {
  const value = from[name];
  if (value === undefined) return undefined;
  // No line breaks or other control characters, and none that hide text or turn it around.
  if (!value.trim() || value.length > most || /[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]/u.test(value)) {
    throw new Error(`Setting ${name} must be one line of plain text, at most ${most} characters`);
  }
  return value;
}

const AUDIT_COPY = 'CEC_AUDIT_COPY_URL';
/** One storage account of Azure's public cloud, and one container in it by the names that Azure allows. */
const ONE_CONTAINER = /^https:\/\/[a-z0-9]{3,24}\.blob\.core\.windows\.net\/(?=[a-z0-9-]{3,63}$)[a-z0-9]+(?:-[a-z0-9]+)*$/;

/** The address of the locked copy, or undefined without the setting. Any other form stops the app, and is not repeated. */
function readAuditCopy(from: Settings): string | undefined {
  const value = from[AUDIT_COPY];
  if (value === undefined) return undefined;
  if (!ONE_CONTAINER.test(value)) throw new Error(`Setting ${AUDIT_COPY} must be the address of one container in Azure's blob storage and nothing else`);
  return value;
}

/** What the copy says of itself without a setting. It names no firm, only the copy's own aliases. */
const scopeOf = (accounts: readonly Account[]) =>
  `This connector serves only the Microsoft accounts linked to it as ${accounts.map(({ alias }) => `"${alias}"`).join(' and ')}, and no other account.`;

/** The one personal account, on a copy that is set up for it: with neither setting there is none, and one alone stops the app. */
function personalAccount(from: Settings): Account[] {
  if (from.CEC_PERSONAL_CLIENT_ID === undefined && from.CEC_PERSONAL_OBJECT_ID === undefined) return [];
  return [
    {
      alias: 'personal',
      type: 'personal',
      label: 'Personal Microsoft account',
      tenant: 'consumers',
      clientId: setting(from, 'CEC_PERSONAL_CLIENT_ID'),
      allowedObjectId: setting(from, 'CEC_PERSONAL_OBJECT_ID'),
      // No mail, no invites: it is there for its OneDrive alone.
      filesOnly: true,
    },
  ];
}

interface Copy {
  label: string;
  /** The copy's fixed aliases. */
  accounts(from: Settings): Account[];
  signInPurgedAfterDays?: number;
  /** Not for this copy, so the app stops where one of these is on. */
  neverOn?: readonly string[];
  warnsOfCopies?: boolean;
  /** Whether it may have the locked copy of the audit log, and then needs it once the card is on. */
  copiesAudit?: boolean;
}

const COPIES: ReadonlyMap<string, Copy> = new Map([
  [
    'standard',
    {
      label: 'Standard copy',
      accounts: (from) => [
        {
          alias: 'work',
          type: 'work',
          label: 'Work account',
          tenant: setting(from, 'CEC_WORK_TENANT_ID'),
          clientId: setting(from, 'CEC_WORK_CLIENT_ID'),
        },
        ...personalAccount(from),
      ],
    },
  ],
  [
    'regulated',
    {
      label: 'Regulated copy',
      // kv-cec-regulated has purge protection on, with this retention. Neither can be changed.
      signInPurgedAfterDays: 90,
      // No sharing links, no card for a client that does not say it can show one, and of the file tools
      // only those for saving.
      neverOn: ['CEC_SHARING_LINKS_ENABLED', 'CEC_APPROVAL_CARD_ASSUMED', 'CEC_FILES_ENABLED'],
      // Seen only with the card on.
      warnsOfCopies: true,
      copiesAudit: true,
      accounts: (from) => [
        {
          alias: 'regulated',
          type: 'work',
          label: 'Regulated work account',
          tenant: setting(from, 'CEC_REGULATED_TENANT_ID'),
          clientId: setting(from, 'CEC_REGULATED_CLIENT_ID'),
        },
      ],
    },
  ],
]);

/**
 * What this copy is and which accounts it offers. The standard copy sets no CEC_COPY. Any other name stops the app:
 * a copy must never start with another copy's accounts.
 */
export function readConfig(from: Settings): Config {
  const name = from.CEC_COPY ?? 'standard';
  const copy = COPIES.get(name);
  if (!copy) throw new Error('Setting CEC_COPY names no copy of this connector');
  const auditRetention = from.CEC_AUDIT_RETENTION_YEARS;
  for (const never of copy.neverOn ?? []) {
    if (readSwitch(from, never)) throw new Error(`Setting ${never} cannot be true on this copy`);
  }
  const accounts = copy.accounts(from);
  const approvalBoxEnabled = readSwitch(from, 'CEC_APPROVAL_BOX_ENABLED');
  const approvalCardEnabled = readSwitch(from, 'CEC_APPROVAL_CARD_ENABLED');
  // A client that cannot show the card falls back to the box, so there must be one.
  if (approvalCardEnabled && !approvalBoxEnabled) throw new Error('Setting CEC_APPROVAL_CARD_ENABLED needs CEC_APPROVAL_BOX_ENABLED');
  // A copy that has none stops where it is given one: it is never quietly left out.
  if (!copy.copiesAudit && from[AUDIT_COPY] !== undefined) throw new Error(`Setting ${AUDIT_COPY} is not for this copy`);
  const auditCopyUrl = readAuditCopy(from);
  if (copy.copiesAudit && approvalCardEnabled && auditCopyUrl === undefined) throw new Error(`Setting CEC_APPROVAL_CARD_ENABLED needs ${AUDIT_COPY}`);
  // The card is the one approval for these: no box, page or code takes its place.
  const readCardSwitch = (name: string) => {
    const isOn = readSwitch(from, name);
    if (isOn && !approvalCardEnabled) throw new Error(`Setting ${name} needs CEC_APPROVAL_CARD_ENABLED`);
    return isOn;
  };
  const filesEnabled = readCardSwitch('CEC_FILES_ENABLED');
  const fileSavingEnabled = readCardSwitch('CEC_FILE_SAVING_ENABLED');
  const calendarEnabled = readCardSwitch('CEC_CALENDAR_ENABLED');
  const cancelEnabled = readCardSwitch('CEC_CANCEL_ENABLED');
  if (cancelEnabled && !calendarEnabled) throw new Error('Setting CEC_CANCEL_ENABLED needs CEC_CALENDAR_ENABLED');
  return {
    origin: new URL(setting(from, 'CEC_ORIGIN')).origin,
    copyLabel: copy.label,
    connectorTitle: readLine(from, 'CEC_CONNECTOR_TITLE', 80) ?? CONNECTOR_NAME,
    connectorScope: readLine(from, 'CEC_CONNECTOR_SCOPE', 400) ?? scopeOf(accounts),
    accounts,
    signInPurgedAfterDays: copy.signInPurgedAfterDays,
    auditRetentionYears: auditRetention ? Number(auditRetention) : undefined,
    auditCopyUrl,
    sendEnabled: readSwitch(from, 'CEC_SEND_ENABLED'),
    invitesEnabled: readSwitch(from, 'CEC_INVITES_ENABLED'),
    teamsEnabled: readSwitch(from, 'CEC_TEAMS_ENABLED'),
    mailReadEnabled: readSwitch(from, 'CEC_MAIL_READ_ENABLED'),
    approvalBoxEnabled,
    sharingLinksEnabled: readSwitch(from, 'CEC_SHARING_LINKS_ENABLED'),
    approvalCardEnabled,
    approvalCardAssumed: readSwitch(from, 'CEC_APPROVAL_CARD_ASSUMED'),
    warnsOfCopies: copy.warnsOfCopies ?? false,
    filesEnabled,
    fileSavingEnabled,
    calendarEnabled,
    cancelEnabled,
    mailboxEnabled: readCardSwitch('CEC_MAILBOX_ENABLED'),
    teamsReadEnabled: readSwitch(from, 'CEC_TEAMS_READ_ENABLED'),
    contactsEnabled: readCardSwitch('CEC_CONTACTS_ENABLED'),
    tasksEnabled: readCardSwitch('CEC_TASKS_ENABLED'),
  };
}
