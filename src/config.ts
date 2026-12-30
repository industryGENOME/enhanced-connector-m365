/** The name Claude and people see. A copy may show Claude a title of its own: `connectorTitle`. */
export const CONNECTOR_NAME = 'Enhanced Connector for Microsoft 365';
export const CONNECTOR_VERSION = '1.0.0';

/** The only redirect accepted in version 1. */
export const CLAUDE_CALLBACK = 'https://claude.ai/api/mcp/auth_callback';

export type AccountType = 'work' | 'personal';

export interface Account {
  /** Fixed per copy; nobody chooses or renames it. */
  alias: string;
  type: AccountType;
  label: string;
  /** Microsoft tenant ID for a work account, `consumers` for a personal one. */
  tenant: string;
  /** Application ID of this account's own registration. */
  clientId: string;
  /** The one Microsoft account accepted, by object ID. Without it a personal account is always refused. */
  allowedObjectId?: string;
  /** For files alone: only a tool that is marked as a file tool may use it. */
  filesOnly?: boolean;
}

/** Asked each time, so that it holds for a card, box or page that waits from before as well. */
export const isFilesOnly = ({ accounts }: Pick<Config, 'accounts'>, alias: string): boolean =>
  accounts.some((account) => account.alias === alias && account.filesOnly === true);

/** Whether this copy has the tools for saving files, and Sign out with them: either switch turns them on. */
export const savesFiles = ({ filesEnabled, fileSavingEnabled }: Pick<Config, 'filesEnabled' | 'fileSavingEnabled'>): boolean => filesEnabled || fileSavingEnabled;

export interface Config {
  /** Public address of the copy, scheme and host only. */
  origin: string;
  /** Which copy this is, as shown in the page header. */
  copyLabel: string;
  /** The name this copy gives itself to Claude. */
  connectorTitle: string;
  /** Which accounts this copy serves and which it does not, in one line for Claude. */
  connectorScope: string;
  accounts: Account[];
  /**
   * Days this copy's vault keeps an unlinked sign-in before it purges it, where the vault does not let the app
   * purge it at once. The unlink page says so. Unset where the app purges it itself.
   */
  signInPurgedAfterDays?: number;
  /** How long audit rows are kept: 5 years unless this is set. */
  auditRetentionYears?: number;
  /** The container of the locked copy of the audit log, on a copy that has one. It needs it once the card is on. */
  auditCopyUrl?: string;
  /** Whether this copy may send email at all. */
  sendEnabled: boolean;
  /** Whether this copy may create events and so send invites. */
  invitesEnabled: boolean;
  /** Whether this copy may send Teams messages. */
  teamsEnabled: boolean;
  /** Whether this copy may search and read mail. */
  mailReadEnabled: boolean;
  /** Whether the person approves in the connector's own box, in place of the one-time code. */
  approvalBoxEnabled: boolean;
  /** Whether a file that is too large for an email may go as a sharing link. */
  sharingLinksEnabled: boolean;
  /** Whether the person approves on a card in the chat, where the client can show one. It needs the box. */
  approvalCardEnabled: boolean;
  /** Whether every client is taken as able to show the card, in case Claude does not say that it can. */
  approvalCardAssumed: boolean;
  /** Whether the card warns that a copy of a SharePoint file leaves the firm. Of the copy itself, not a setting. */
  warnsOfCopies?: boolean;
  /** Whether this copy has all file tools. It needs the card, and is never on for the regulated copy. */
  filesEnabled: boolean;
  /** Whether this copy has the file tools for saving, which `filesEnabled` has among its own. It needs the card. */
  fileSavingEnabled: boolean;
  /** Whether this copy has the calendar tools. It needs the card. */
  calendarEnabled: boolean;
  /** Whether this copy may cancel a meeting. It needs the calendar tools. */
  cancelEnabled: boolean;
  /** Whether this copy has the tools for mail folders and out-of-office. It needs the card. */
  mailboxEnabled: boolean;
  /** Whether this copy may read Teams. Sending there is `teamsEnabled`, and each works without the other. */
  teamsReadEnabled: boolean;
  /** Whether this copy has the contact tools. It needs the card. */
  contactsEnabled: boolean;
  /** Whether this copy has the task tools. It needs the card. */
  tasksEnabled: boolean;
}
