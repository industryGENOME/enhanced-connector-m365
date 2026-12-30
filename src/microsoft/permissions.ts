import type { AccountType } from '../config.js';

/** One GP row of the permission register: the exact Microsoft scope it stands for. */
export interface PermissionRow {
  id: string;
  account: AccountType;
  /** null when the register gives no value: a sign-in that needs the row then refuses. */
  scope: string | null;
  /** Whether an account that is for files alone asks for it as well. */
  forFiles?: true;
}

/** The register's rows, names verbatim. An account asks for exactly its own rows, and one for files alone for the marked ones. */
export const PERMISSION_ROWS: readonly PermissionRow[] = [
  { id: 'GP-01', account: 'work', scope: 'openid' },
  { id: 'GP-02', account: 'work', scope: 'profile' },
  { id: 'GP-03', account: 'work', scope: 'offline_access' },
  { id: 'GP-04', account: 'work', scope: 'email' },
  { id: 'GP-05', account: 'work', scope: 'User.Read' },
  { id: 'GP-06', account: 'work', scope: 'User.ReadBasic.All' },
  { id: 'GP-07', account: 'work', scope: 'Mail.ReadWrite' },
  { id: 'GP-08', account: 'work', scope: 'Mail.Send' },
  { id: 'GP-09', account: 'work', scope: 'MailboxSettings.ReadWrite' },
  { id: 'GP-10', account: 'work', scope: 'Contacts.ReadWrite' },
  { id: 'GP-11', account: 'work', scope: 'Calendars.ReadWrite' },
  { id: 'GP-12', account: 'work', scope: 'Calendars.Read.Shared' },
  { id: 'GP-13', account: 'work', scope: 'Files.ReadWrite.All' },
  { id: 'GP-14', account: 'work', scope: 'Sites.Read.All' },
  { id: 'GP-15', account: 'work', scope: 'Tasks.ReadWrite' },
  { id: 'GP-16', account: 'work', scope: 'Tasks.ReadWrite.Shared' },
  { id: 'GP-17', account: 'work', scope: 'GroupMember.Read.All' },
  { id: 'GP-18', account: 'work', scope: 'Team.ReadBasic.All' },
  { id: 'GP-19', account: 'work', scope: 'Channel.ReadBasic.All' },
  { id: 'GP-20', account: 'work', scope: 'ChannelMessage.Read.All' },
  { id: 'GP-21', account: 'work', scope: 'ChannelMessage.Send' },
  { id: 'GP-22', account: 'work', scope: 'Chat.ReadWrite' },
  { id: 'GP-23', account: 'work', scope: 'Chat.Create' },
  { id: 'GP-24', account: 'personal', scope: 'openid', forFiles: true },
  { id: 'GP-25', account: 'personal', scope: 'profile', forFiles: true },
  { id: 'GP-26', account: 'personal', scope: 'offline_access', forFiles: true },
  { id: 'GP-27', account: 'personal', scope: 'email', forFiles: true },
  { id: 'GP-28', account: 'personal', scope: 'User.Read', forFiles: true },
  { id: 'GP-29', account: 'personal', scope: 'Mail.ReadWrite' },
  { id: 'GP-30', account: 'personal', scope: 'Mail.Send' },
  { id: 'GP-31', account: 'personal', scope: 'MailboxSettings.ReadWrite' },
  { id: 'GP-32', account: 'personal', scope: 'Contacts.ReadWrite' },
  { id: 'GP-33', account: 'personal', scope: 'Calendars.ReadWrite' },
  { id: 'GP-34', account: 'personal', scope: 'Files.ReadWrite', forFiles: true },
  { id: 'GP-35', account: 'personal', scope: 'Tasks.ReadWrite' },
];
