import { readFileSync } from 'node:fs';
import { expect, test } from 'vitest';
import { PERMISSION_ROWS } from '../../src/microsoft/permissions.js';

/** Microsoft's own IDs of these permissions, the same in every tenant: learn.microsoft.com/graph/permissions-reference. */
const IDS: Record<string, string> = {
  openid: '37f7f235-527c-4136-accd-4a02d197296e',
  profile: '14dad69e-099b-42c9-810b-d002981feec1',
  offline_access: '7427e0e9-2fba-42fe-b0c0-848c9e6a8182',
  email: '64a6cdd6-aab1-4aaf-94b8-3cc8405e90d0',
  'User.Read': 'e1fe6dd8-ba31-4d61-89e7-88639da4683d',
  'User.ReadBasic.All': 'b340eb25-3456-403f-be2f-af7a0d370277',
  'Mail.ReadWrite': '024d486e-b451-40bb-833d-3e66d98c5c73',
  'Mail.Send': 'e383f46e-2787-4529-855e-0e479a3ffac0',
  'MailboxSettings.ReadWrite': '818c620a-27a9-40bd-a6a5-d96f7d610b4b',
  'Contacts.ReadWrite': 'd56682ec-c09e-4743-aaf4-1a3aac4caa21',
  'Calendars.ReadWrite': '1ec239c2-d7c9-4623-a91a-a9775856bb36',
  'Calendars.Read.Shared': '2b9c4092-424d-4249-948d-b43879977640',
  'Files.ReadWrite.All': '863451e7-0667-486c-a5d6-d135439485f0',
  'Sites.Read.All': '205e70e5-aba6-4c52-a976-6d2d46c48043',
  'Tasks.ReadWrite': '2219042f-cab5-40cc-b0d2-16b1540b4c5f',
  'Tasks.ReadWrite.Shared': 'c5ddf11b-c114-4886-8558-8a4e557cd52b',
  'GroupMember.Read.All': 'bc024368-1153-4739-b217-4326f2e966d0',
  'Team.ReadBasic.All': '485be79e-c497-4b35-9400-0e3fa7f2a5d4',
  'Channel.ReadBasic.All': '9d8982ae-4365-4f57-95e9-d6032a4c0b87',
  'ChannelMessage.Read.All': '767156cb-16ae-4d10-8f8b-41b657c8c8c8',
  'ChannelMessage.Send': 'ebf0f66e-9fb1-49e4-a278-222f76911cf4',
  'Chat.ReadWrite': '9ff7295e-131b-4d94-90e1-69fde507ac11',
  'Chat.Create': '38826093-1258-4dea-98f0-00003be2b8d0',
};
const guide = readFileSync('docs/setup.md', 'utf8');
const workScopes = PERMISSION_ROWS.filter(({ account }) => account === 'work').map(({ scope }) => String(scope));

test('the permissions file of the setup guide asks for exactly what a work account is asked for at sign-in', () => {
  const file = JSON.parse(readFileSync('infra/work-permissions.json', 'utf8')) as { resourceAppId: string; resourceAccess: unknown[] }[];
  // Microsoft Graph, and nothing for the app itself ("Role"): it only ever acts as the person who signed in.
  expect(file).toEqual([{ resourceAppId: '00000003-0000-0000-c000-000000000000', resourceAccess: workScopes.map((scope) => ({ id: IDS[scope], type: 'Scope' })) }]);
});

test('the setup guide names every permission of both accounts', () => {
  for (const scope of [...workScopes, 'Files.ReadWrite']) expect(guide, scope).toContain(`\`${scope}\``);
});

test('the setup guide uses only parameters that the standard file has', () => {
  const parameters = [...readFileSync('infra/standard.bicep', 'utf8').matchAll(/^param (\w+)/gm)].map(([, name]) => name);
  const used = [...guide.matchAll(/^\s*"(\w+)": \{ "value"/gm)].map(([, name]) => name);
  expect(used.length).toBeGreaterThan(5);
  for (const name of used) expect(parameters).toContain(name);
});
