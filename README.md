# Enhanced Connector for Microsoft 365

A connector (a remote [MCP](https://modelcontextprotocol.io) server) that lets Claude work in your own Microsoft 365 account: Outlook mail and calendar, Teams, contacts, tasks, and files in OneDrive and SharePoint. You run it in your own Azure subscription.

Claude prepares the work. **You approve it.** With the approval card switched on, an email, invite or Teams message is shown on a card in the chat, and it goes out only when you press Send.

## What it does

| Area | Examples |
|---|---|
| Email | Search, read, draft, send, reply, forward, file in folders, attachments, signatures, out-of-office |
| Calendar | List and read events, find free times, create, change and cancel meetings, answer invitations |
| Teams | Read and search chats and channels, send a chat message, post in a channel |
| Files | Find, open, save, copy, move and replace; see and end sharing links |
| Contacts and tasks | Outlook contacts, To Do and Planner |

## How it protects you

- **Off by default.** Sending, reading mail and each other group of tools has its own switch, and a newly linked account starts read-only.
- **Each person signs in as themselves.** The connector can reach only what that person can already reach.
- **Every tool names the account it acts on.** A wrong account name is an error. It never falls back to another account.
- **Sign-ins are kept in Azure Key Vault.** There is no Microsoft client secret.
- **An audit log records each action**, without subjects, texts, file names or contents.
- **What it reads is treated as untrusted**, so that an email cannot approve anything on your behalf.

## Set it up

There is no shared service to sign up for: everyone runs their own copy. You need your own Azure subscription, a registration in your own Microsoft 365 that an administrator approves, and a Claude plan that allows custom connectors.

**[docs/setup.md](docs/setup.md)** takes you through all of it from the beginning, and says who has to do what. It is technical, and nobody outside has followed it from start to finish yet.

Two setups are included, each with its own Azure file in `infra/`:

| Setup | Account names | For |
|---|---|---|
| `standard` (the default) | `work`, and `personal` if you want it | One work account per person. If you like, also the OneDrive of one personal Microsoft account |
| `regulated` | `regulated` | One work account at a firm with stricter record keeping: no sharing links, a warning when a SharePoint file leaves the firm, and a second audit log that can be locked. Its Azure file is a draft and expects some resources to exist already: its first lines say which |

The account names are fixed in `src/settings.ts`. Change them there if you want others.

**[docs/runbook.md](docs/runbook.md)** is for afterwards: switch things on and off, install a new version, replace keys and export the audit log.

**[docs/user-guide.html](docs/user-guide.html)** is a ready-made guide with pictures for the people who will use it: how to add it in Claude, sign in, approve, and what it can do. GitHub shows only its code, so download the file and open it in a browser. The box at its top says which words to replace with your own.

## Working on the code

Node 24 is needed.

```bash
npm ci
npm run typecheck
npm run lint
npm run test:unit
npm run test:contract
```

Run the tests as a normal user, not as root: some of them check what happens when a folder cannot be written. The tests of the Azure files need the [Bicep](https://learn.microsoft.com/azure/azure-resource-manager/bicep/install) command. No test contacts Microsoft or needs an account.

Codes such as `T-A1` in test names are the project's own numbering.

## Status

It is in daily use by its author. It comes as it is, without support or warranty.

This is an independent project. It is not made, endorsed or supported by Microsoft or Anthropic. Microsoft 365, Outlook, Teams, OneDrive and SharePoint are trademarks of Microsoft. Claude is a trademark of Anthropic.

## License

[MIT](LICENSE)
