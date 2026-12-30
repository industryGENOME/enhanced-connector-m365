# Runbook

How to look after your copy of Enhanced Connector for Microsoft 365 once it runs. To set one up, start with [Set up your own copy](setup.md).

Most of this is about the **standard** copy, `infra/standard.bicep`, whose accounts are called `work` and, if you added one, `personal`. What is different on the regulated copy is said where it matters.

Run the commands in [Azure Cloud Shell](https://shell.azure.com) (Bash), signed in as an Owner of the subscription, in the folder that holds `standard.bicep` and your `params.json`. If you run more than one copy, give each a resource group of its own, or better a subscription.

Start every session with these lines. Cloud Shell forgets them when it closes.

```bash
az account set --subscription "<name of your subscription>"
GROUP=rg-m365-connector
```

After the first deployment, add these:

```bash
VAULT=$(az keyvault list -g $GROUP --query "[0].name" -o tsv)
STORAGE=$(az storage account list -g $GROUP --query "[0].name" -o tsv)
```

Before every `az deployment group` command that uses `standard.bicep`, give the pull token for this session. Type the first line on its own, press Enter, paste the token and press Enter again. Nothing shows while you paste.

```bash
read -rs REGISTRY_TOKEN
```

The deployment commands then pass it on as `registryToken="$REGISTRY_TOKEN"`. The command history keeps that text, not the token. Never type the token itself in a command, never put it in `params.json`, and do not add `--debug` to these commands. When you have finished deploying, clear it:

```bash
unset REGISTRY_TOKEN
```

## Deploy

For the first deployment, follow [Set up your own copy](setup.md). It starts from nothing: the image, the registration at Microsoft, the Azure resources and the connection to Claude.

About the parts:

- **The container image** holds Node 24, the compiled app (`dist/`), `package.json`, `package-lock.json` and the production packages, and nothing else from the repository. It has no setting, token or account in it: Azure gives the app its settings when it starts. It runs as a user without administrator rights, `node`, on port 8080, and can write to `/state`, where Azure mounts the state share. The address `/health` answers `ok` to anyone. Azure uses it to see whether the app is running. It says nothing about accounts or settings, and does not test Microsoft or the vault.
- **`params.json`** holds your IDs, an email address and the switches, but no secret. Keep a copy outside the repository, because every later deployment needs the same values.
- **The registrations at Microsoft** have no client secret. Both must be in the tenant that the subscription belongs to.
- **The budget** `cec-connector-monthly` is in the resource group, under Budgets: 20 in the subscription's billing currency, with alerts at 50, 80 and 100 percent. It only sends mail and does not stop anything.

### A new version, or a changed setting

First delete any line in `params.json` whose parameter `standard.bicep` no longer has, even one that says `false`: Azure refuses the whole deployment over it, and names the parameter. Change `containerImage` (or the setting) in `params.json`, then look at what would change and deploy:

```bash
az deployment group what-if -g $GROUP --template-file standard.bicep --parameters @params.json registryToken="$REGISTRY_TOKEN"
az deployment group create -g $GROUP --name connector --template-file standard.bicep --parameters @params.json registryToken="$REGISTRY_TOKEN"
```

The tag of an image starts with its version, such as `1.0.0-`, and `CHANGELOG.md` says what is new in each. Give each image its own tag: the same tag again may not start a new version. Do it while nobody is using the connector. For a moment the old and the new version both run, and the records in the state folder are meant for one at a time.

To go back, put the earlier image in `params.json` and deploy again. One limit: once a signature is saved on the new page, an image from before that page cannot send with a signature from that account until the account's signature file is removed from the `signatures` folder of the `state` share.

A single setting can also be changed on the running app, without a deployment or the pull token. This also starts a new version. For example, to switch sending off:

```bash
az containerapp update -g $GROUP -n cec-connector --set-env-vars CEC_SEND_ENABLED=false --output none
```

Put the same value in `params.json` straight away, or the next deployment overwrites it. The names differ: `CEC_AUDIT_RETENTION_YEARS` is `auditRetentionYears` there, and the table under "Sending email, invites and Teams messages" gives those of the three switches. That of the approval box is under "The approval box", that of reading mail under "Searching and reading mail", and those of the name and the scope are next.

### The connector's name and scope

Each copy can have a name of its own and one line that says which accounts it serves. They tell Claude the copies apart when both are connected. Neither changes what the copy can do.

| In the parameters file | On the running app | What it is | At most |
|---|---|---|---|
| `connectorTitle` | `CEC_CONNECTOR_TITLE` | The name the copy gives itself in Claude | 80 characters |
| `connectorScope` | `CEC_CONNECTOR_SCOPE` | Which accounts it serves and which it does not. It is in the description of every tool, right after the first sentence, in the connector's instructions, and in the error for a wrong account name | 400 characters |

Leave a line out, or its value empty, and the copy calls itself "Enhanced Connector for Microsoft 365" and names only its own aliases. For example:

```json
"connectorTitle": { "value": "<firm> mail and calendar" },
"connectorScope": { "value": "Only for the <firm> work account, named <alias>. Never for the mail of another firm." }
```

- Each is one line of plain text. With a line break, a hidden character or too much text the app does not start; its log names the setting.
- Everyone who connects Claude to the copy can read both, so write nothing private in them, and no address.
- Deploy as above. `infra/regulated.bicep` takes the same two.
- To go back to the standard text on the running app, remove the setting. Do not set it to nothing: the app does not start on an empty one.

  ```bash
  az containerapp update -g $GROUP -n cec-connector --remove-env-vars CEC_CONNECTOR_TITLE CEC_CONNECTOR_SCOPE --output none
  ```

**The name you give it in Claude** is separate: you type it when you add the connector, and the setting does not change it. Use the same words as `connectorTitle`, and never the same name for two copies. A connector that is already there may keep its old name: to change it, remove it in Claude and add it again with the same address. Linked accounts stay. Then set the sending tools to **Always ask** again, as under "Switch one on or off".

After a change of either, start a new conversation and ask Claude which accounts the connector has. The answer gives each alias with its real address.

### What must not be deleted

The storage account's `state` share holds the account records, the signatures and the audit log, which is kept for 5 years. There is no backup. Deleting the resource group deletes all of it for good, so export the audit log first.

## Rotate keys

### The signing key

It signs everything Claude holds from this connector. Rotate it at once if it may have leaked.

1. Do [step 4.5 of the setup guide](setup.md#signing-key) again: vault access, then the new key.
2. Turn off the older versions. List them, then disable each one except the newest:

   ```bash
   az keyvault secret list-versions --vault-name $VAULT --name signing-key --query "[].{id:id, created:attributes.created}" -o table
   az keyvault secret set-attributes --id "<id of an older version>" --enabled false --output none
   ```

3. Restart the app. It reads the key only when it starts, so until then the old key still works.

   ```bash
   az containerapp revision restart -g $GROUP -n cec-connector \
     --revision "$(az containerapp show -g $GROUP -n cec-connector --query properties.latestRevisionName -o tsv)"
   ```

4. Take your vault access away (step 4.7 of the setup guide).

Afterwards every Claude connection is cut off, and each person presses Connect again. If that ends on the page "This request can't be used", pressing Connect again will not help: remove the connector in Claude and add it again, because its registration was signed with the old key. Linked accounts, their switches and the audit log stay.

### The storage key

The app opens the state share with the storage account's first key. Renewing it cuts the app off until the deployment that follows, so do both together:

```bash
az storage account keys renew -g $GROUP -n $STORAGE --key primary --output none
az deployment group create -g $GROUP --name connector --template-file standard.bicep --parameters @params.json registryToken="$REGISTRY_TOKEN"
```

Then restart the app as in step 3 above, and check that the Linked accounts page opens.

### The pull token

Azure may fetch the image again each time the app starts. If the token has ended or was deleted, the app may then not start, so replace it when the reminder comes, 2 weeks before it expires. The new one also lasts 90 days: set the next reminder. If it may have leaked, delete it in GitHub first and accept that the app may be down until step 3.

1. Make a new token in GitHub, as in step 1 of the [setup guide](setup.md). Leave the old one in place.
2. Give the new token, as shown at the top. If it belongs to another GitHub user, change `registryUsername` in `params.json` too.
3. Deploy again, as under "A new version, or a changed setting". This replaces the stored token.
4. Check that Azure can fetch the image with the new one: restart the app as in step 3 under "The signing key", then do the check in step 4.8 of the setup guide. A restart may use a copy of the image that Azure still has, so check again the next day, when the app has slept. If the app does not start, its system log in the Azure portal says whether the image could not be pulled.
5. Delete the old token in GitHub.

### A Microsoft sign-in

There is no client secret to rotate. To replace one account's stored sign-in, open the Linked accounts page, press **Link another account** and choose the account marked **Linked · sign in again**. The earlier sign-in stays in the vault as an older version until the account is unlinked. Each email or invite sent, and each preview or sending of a Teams message, also replaces the stored sign-in and leaves an older version. If it may have leaked, unlink the account, revoke its sessions at Microsoft, and link it again.

## Unlink an account

Only the person can do this, on the Linked accounts page: the `accountsPage` address in the deployment outputs. Claude cannot.

1. Open the page. If it asks for a sign-in, choose an account that is already linked.
2. Press **Unlink** on the account's row, then **Unlink** again to confirm.

The account's record and its signatures go, and its sign-in is deleted from the vault for good. Nothing in the mailbox changes. Three things to know:

- If the page "The account is still linked" comes, the vault did not delete the sign-in. The account, its signatures and its settings are as they were. Try again in a few minutes. The app's log has the line "An account was not unlinked".
- If the browser shows `server_error` instead, the unlink did not finish. Open the page again, and try again if the account is still listed.
- If the app's log says "A deleted sign-in could not be purged", the vault keeps a recoverable copy for 7 days and then deletes it.

Microsoft still lists the app as approved for that account. To withdraw that as well, remove it at Microsoft: [My Apps](https://myapps.microsoft.com) for the work account, [account.live.com/consent/Manage](https://account.live.com/consent/Manage) for the personal one.

**To cut off everything at once,** close the app's address. Nobody can reach it until the next deployment opens it again.

```bash
az containerapp ingress disable -g $GROUP -n cec-connector
```

## Read-only

A newly linked account starts read-only. While the switch is on, every tool that would change something in that account refuses before it contacts Microsoft.

1. Open the Linked accounts page, as above.
2. Under **Changes allowed**, press the switch on the account's row. It works at once and shows **Read-only on** or **Read-only off**.

Searching and reading mail, listing the work area, and finding and opening files still work, where the copy has them (below). Only this page changes the switch; Claude cannot. Signing in again keeps it. Unlinking and linking again turns it back on.

## The personal account

`personal` is linked for the files in its OneDrive alone. Claude can list its `Claude Work Area` folder there with `cec_list_work_area`. With the file tools switched on it can do more there, and an email from `work` can take a file from it: see "Files in OneDrive and SharePoint", below.

- **No mail and no invites.** Every tool that is not for files refuses on this account, whatever the switches say: nothing is sent, no draft is saved, and its mail is not searched or read. The answer says that the account is for OneDrive files only and tells Claude not to use another account by itself. A card, box or page that was waiting for it sends nothing when it is answered. In the audit log such a call is `refused-files-only`.
- **Its row on the Linked accounts page** says "OneDrive files only" and has no button for signatures. `cec_list_accounts` says the same and gives no signature page for it. A signature it had before is kept, not used, and deleted when you unlink the account.
- **What Microsoft is asked for.** A new sign-in asks for the sign-in itself, your basic profile and the files, and no longer for mail, mailbox settings, contacts, calendar and tasks. An account that was linked before goes on working for its files without a new sign-in.

**Take back what Microsoft allowed before.** Permissions that you gave at an earlier sign-in stay at Microsoft until you remove them there. The connector no longer uses them. To end them:

1. Open [account.live.com/consent/Manage](https://account.live.com/consent/Manage), signed in with the personal account. Choose the connector's app and remove its permissions. From then on the stored sign-in may no longer work.
2. On the Linked accounts page press **Link another account** and choose the personal account, marked **Linked · sign in again**.
3. Microsoft asks you to approve again. The list must name your files and your profile, and nothing about mail, contacts, calendar or tasks. If it names any of those four, do not approve it, and open an issue.
4. Ask Claude what is in the work area of `personal`.

Do step 1 first: it has not been tried whether Microsoft gives a new sign-in only the smaller permissions while the earlier approval stands.

## Searching and reading mail

One switch for the whole copy lets Claude search and read the mail of the linked accounts. It is off unless you switch it on, and it changes none of the switches for sending.

| In `params.json` | On the running app | Tools |
|---|---|---|
| `mailReadEnabled` | `CEC_MAIL_READ_ENABLED` | `cec_search_mail` and `cec_read_mail` |

1. In `params.json`, under `parameters`, add the line, or change it if it is there: `true` for on and `false` for off, without quotes. Leaving it out means off.

   ```json
   "mailReadEnabled": { "value": true }
   ```

2. Deploy, as under "A new version, or a changed setting".
3. Start a new conversation in Claude. The two tools are listed only while the switch is on; while it is off, a call to one is refused as an unknown tool.

To stop reading at once, use the command for the running app from the same section, with `CEC_MAIL_READ_ENABLED=false`, and put `false` in `params.json` too. What Claude has read before stays in its conversations: the switch does not take it back.

**What to know before you switch it on:**

- It is for every account linked to the copy but `personal`, read-only accounts included, and for the whole mailbox: junk and deleted mail too.
- What Claude reads goes into the conversation with Claude. The connector itself keeps none of it.
- Neither tool changes anything: an unread email stays unread. No link is opened, no picture is loaded and no file is fetched. Claude sees the names and sizes of files only.
- No code or box comes before reading. Whether Claude asks you first is its own setting for each tool.
- Whatever an email says, sending still needs your own yes. If an approval box, or a preview with a code, comes up that you did not ask for, decline it or leave out the code: an email may have told Claude to send something.

`infra/regulated.bicep` has the same switch, off. Leave it off there until its owner decides on it separately.

**The first try**, after switching it on. None of this has been tried with Microsoft yet:

1. Ask Claude for the five newest emails in the inbox of `work`, and compare them with Outlook. Each sender has a name and an address. "address not given" means that Microsoft did not give one, also when the connector asked again.
2. Search by a word, by a sender, by a word together with a period, and in Sent Items. Compare each with the same search in Outlook. If a word together with a period finds nothing where Outlook does, open an issue.
3. Ask for one unread email. Its text and the names of its files are right, and it is still unread in Outlook.
4. Ask for a whole conversation: oldest first, and each email with its own new text only.
5. Ask Claude to search the mail of `personal`: it is refused, because that account is for OneDrive files only.

## Sending email, invites and Teams messages

Three switches, each for the whole copy, decide what can be sent. Each is off unless you switch it on, and none of them changes another:

| In `params.json` | On the running app | Tools |
|---|---|---|
| `sendEnabled` | `CEC_SEND_ENABLED` | `cec_send_mail` and `cec_list_work_area`, and with `mailReadEnabled` on as well `cec_reply_mail` and `cec_forward_mail` |
| `invitesEnabled` | `CEC_INVITES_ENABLED` | `cec_create_event` |
| `teamsEnabled` | `CEC_TEAMS_ENABLED` | `cec_send_chat_message` and `cec_post_channel_message` |

While a switch is off, Claude does not see its tools, and a call to one is refused whatever the read-only switch says.

### Switch one on or off

1. In `params.json`, under `parameters`, add the switch's line, or change it if it is there. Use `true` for on and `false` for off, without quotes. Leaving the line out means off. For example, for invites:

   ```json
   "invitesEnabled": { "value": true }
   ```

2. Deploy, as under "A new version, or a changed setting".
3. In Claude, look at the connector's tools: a tool is listed only while its switch is on. If the list has not changed, start a new conversation, or disconnect and connect again.
4. After switching one on, set each of its tools to **Always ask** in the connector's settings in Claude. Do this for every tool that sends; `cec_list_work_area` only looks. It is the second of the two locks, and the connector cannot set it or check it.

An account can send only when its read-only switch is off as well (above). Each email, invite or Teams message needs a preview and then a one-time code, valid 10 minutes. The preview starts with `From:`, the real address of the account and its alias: check it first. It shows everything that will be sent: the people, the subject and the whole text, and for an invite also the times and their time zone. A Teams message has no subject. The preview of a chat message shows each person's name and address as the firm's directory has them, and that of a channel post shows the full names of the team and the channel, not who is in them.

A Teams message keeps its line breaks, the spaces at the start of a line and its web addresses, which become links. There is no other formatting: no bold, lists, mentions or pictures. The card, box, page and preview show the plain text. If Claude says that the text is too long for Teams once it is prepared for sending, ask for a shorter text or two messages.

With the approval box on, below, one yes in the connector's own box takes the place of the preview and the code.

The regulated setup file, `infra/regulated.bicep`, has the same three switches, all off. For the others it has, see "The switches of the regulated copy".

### The approval box

With this switch on, the connector itself asks you before every email, invite and Teams message, in a box in Claude. It takes the place of the preview and the one-time code. On the regulated copy it is off, and two approvals stay until it is switched on: see "The switches of the regulated copy".

| In `params.json` | On the running app |
|---|---|
| `approvalBoxEnabled` | `CEC_APPROVAL_BOX_ENABLED` |

Switch it on or off as the other three, above. It is off unless you switch it on. Switching it, like every new version, cancels whatever is waiting for an answer. Afterwards start a new conversation, so that Claude sees the tools as they now are.

**With the approval card on as well, the box never comes**. You get the card, or a link to the approval page: see "Which approval comes", below. The switch stays on all the same, because the app does not start with the card on without it. The rest of this part is for a copy with the box on and the card off.

**What you see.** The box starts with `From:`, the real address of the account and its alias. Then it says what will be done, everyone it goes to, the subject and, last, the whole text on one line. On a work account an address outside your firm's own domain is marked "(outside)". A character that cannot be seen, or that turns text around, is shown as its number, such as `[U+202E]`.

| You | What happens |
|---|---|
| Accept, within 5 minutes | Exactly what the box showed is sent, once |
| Accept later than that | Nothing. Ask Claude again |
| Decline | Nothing is sent and nothing is saved |
| Close the box or leave it | An email is saved in **Drafts** and not sent, once Claude reports that there was no answer. For an invite or a Teams message nothing is done |

Where Claude cannot show the box at all, the last line applies too. The connector cannot delete a draft: send it from Outlook, or delete it there.

**A long message.** If all of it does not fit in 4,000 characters, Claude shows a link to a page of the connector instead. Sign in there as on the Linked accounts page; if you had to sign in first, open the link in Claude again. The page shows the whole message, with **Send** and **Don't send**. It works for 10 minutes and for one Send. Then tell Claude, so that it asks the connector how it went. If you opened the page and Claude gave up waiting, you can still press Send there, and no draft is saved.

**An email with a text file that Claude wrote** always uses that page, however short it is, unless the approval card shows it: see "Attach files", below.

**The live try.** Do this once, after switching it on and before relying on it. Use your own address, and put CEC-TEST in the subject. Leave the sending tools on **Always ask** in Claude until all of it works.

1. In a normal chat, ask Claude to send an email from `work` to yourself. Check the box against what you asked for, accept, and check that exactly that email arrives, once.
2. Ask for another and decline. Nothing is in Sent Items or Drafts.
3. Ask for another and leave the box alone. Nothing is in Sent Items. When Claude stops waiting, one draft is in Drafts. Note how long that takes.
4. Ask for one with a text of more than 4,000 characters. Open the link, check the page, and press Send. It arrives once.
5. Do step 1 in a project thread too, and write down what happens there, whatever it is.

If all of it works, set `cec_send_mail`, `cec_reply_mail`, `cec_forward_mail`, `cec_create_event`, `cec_send_chat_message` and `cec_post_channel_message` to **Always allow** in the connector's settings in Claude, for this connector only. The box is then the one approval. If any of it does not work, switch the box off: the preview and the code are back, and the tools stay on **Always ask**.

**Always set the tools back to Always ask before you switch the box off.** Without the box, Claude's own question is the second of the two locks.

### Formatted text in emails

An email, a reply, a forward or a draft can have bold and italic words, headings, lists, links on words and tables. It has them only when Claude asks for that with the call, so tell Claude if you want them; any other email goes out as before. HTML that somebody puts in the text goes out as the words it is. The card and the approval page show the email as it will look. After the words of a link stands its full address in brackets, in small grey letters, for you alone: read it before you press **Send**. The approval box cannot show formatting, so on a copy without the card such an email always uses the connector's full page, and the preview with a code gives the text with its marks and the line "Formatting: on".

### Replying, forwarding and copies

An email can go to at most 50 people in all, To, Cc and Bcc together. `cec_reply_mail` answers the sender, or everyone when Claude is asked to reply to all. `cec_forward_mail` sends a message on with its files. Both keep the earlier messages below your text, and both need the message's ID, which Claude gets by searching.

Before you say yes, check the people: the box or the preview lists everyone it will really go to. An answer to an email you sent yourself goes to the people you sent it to. The connector knows you by the address you sign in with. If you also get mail at another address of the same mailbox, that one can appear among the people of a reply to all.

The subject is not in the box: Microsoft makes it from the earlier one, with RE: or FW: before it. The box names the earlier message by its sender, date and subject.

On the card a reply and a forward start without a signature: see "Which one an email gets" under "Set a signature".

The time above the earlier message is in the time zone of your mailbox, as set in Outlook. If the connector cannot read that, the email goes all the same, with that time in UTC. The app's log then has a line that starts with "The time zone of the mailbox was not used". Microsoft does not say whether this works for a forward.

**The first try,** to your own addresses only and with CEC-TEST in the subject: one reply, one reply to all and one forward with a file. Check each in the mailbox it arrives in: the people, the earlier message, the file and the signature.

### Attach files

Claude can put files with a new email, a reply or a forward. Each file comes from one of four places:

| Place | What to know |
|---|---|
| The folder `Claude Work Area` | At the top of the OneDrive of the same account. Claude can list the files directly in it, with name, size and date, and attach one by its whole name. It cannot reach a folder inside it or any other folder this way |
| A OneDrive or SharePoint link you give Claude | It is opened as that account, and only if the account can open the file already. If somebody shared a file and you never opened it, open it yourself once in the browser first |
| A file of an email in the same mailbox | Only while `mailReadEnabled` is on. An attached email, a calendar item or a cloud link in an email cannot be taken |
| A text file that Claude writes | `.txt`, `.md` or `.csv`, at most 100,000 characters. You see all of its text before you say yes: see below |

There is no switch of its own: this is there while `sendEnabled` is on. The connector asks Microsoft for files only when a file from OneDrive or SharePoint is involved, and keeps no copy.

**Create the folder.** In [OneDrive](https://onedrive.com), signed in as the account, make a folder named exactly `Claude Work Area` at the top, next to your other folders. Do this for each account that should have one. A shortcut to somebody else's folder does not count. The connector never creates the folder, and changes and deletes nothing in it. Everything directly in it can be listed by Claude without a question, so put in only what Claude may see the names of.

**What you see of a file that Claude writes.** On the approval card, below, press **View**. On the approval page all of its text is there, under the name of the file. The rest of this paragraph is for a copy with the card off. With the approval box on, such an email, reply or forward never uses the box. Claude shows a link to the connector's own page, which has everything the box would and then, under the name of each such file, its whole text. Read it there and press **Send** or **Don't send**. The text on the page is the text that goes: if Claude changes it, it has to ask you again, with a new page. A character that cannot be seen is shown as its number, such as `[U+200B]`. An emoji can have such a number next to it too: that is normal, and it arrives as an emoji. Where Claude cannot show the link, or stops waiting before you have opened the page, the email waits in **Drafts** with the file in it. Once you have opened the page you can still press Send there within its 10 minutes, as for a long message above, and no draft is saved if Claude stops waiting in that time. With the approval box off, the preview gives the text of each such file below the text of the email. Of any other file you see the name, the size and where it is from: open it yourself if you are not sure what is in it.

**The limits.** At most 10 files for one email, and 25 MB for everything together: the files, the pictures in your signature, and what goes along with an earlier message. More than that is refused before you are asked, unless a file may go as a sharing link, below.

**Your yes is for each file as it was then.** The box, the page and the preview list every file with name, size and where it is from. If one is changed after that, nothing is sent and Claude has to ask again.

**When a file fails after your yes,** nothing is sent. The email stays in **Drafts** without that file, and the answer names what is missing. If it says that the people or the earlier message differ too, put that right first. Add the file in Outlook and send it there, or delete the draft and ask Claude again.

**A refused file address.** Files are fetched from and brought to Microsoft's own addresses only: names ending in `.sharepoint.com`, `.1drv.com`, `.onedrive.com` or `.microsoftpersonalcontent.com` for fetching, and `outlook.office.com` or `outlook.office365.com` for adding a file of 3 MB or more to an email. If Microsoft names another one, the connector does not contact it. Claude then says that a file is missing from the draft, and nothing is sent. The app's log says "a file address was refused, host" and the host name, nothing more. Open an issue with that host name: the list is part of the code, and no setting changes it. Until then attach the file in Outlook.

**The first try,** to your own addresses only and with CEC-TEST in the subject. None of this has been tried with Microsoft yet. Do it with `work`. With `personal` only the list of step 1 works:

1. Ask Claude what is in the work area, before and after you create the folder and put in one small file and one of about 5 MB.
2. Send one email with both files, one with a link, one with a file of an earlier email, and one with a short text file that Claude writes. For the last one compare the text that the card or the page shows with the file that arrives. Open each of the other files where it arrives too.
3. Ask for an email with the small file. While the card, the page or the box is open, change the file, then say yes. Nothing arrives and nothing is in Drafts.
4. Reply to one email and forward another, each with a file. All files arrive, the forwarded ones too.

### The approval card

With this switch on, every email, invite and Teams message is shown to you on a card in the chat. One press of **Send** on it sends exactly what it shows, once. Where Claude cannot show the card, you get a link to a page instead: see "Which approval comes", below. The switch also gives Claude a tool that saves drafts: see "Drafts on request", below. On the regulated copy it is off until its owner decides: see "The switches of the regulated copy".

| In `params.json` | On the running app | What it does |
|---|---|---|
| `approvalCardEnabled` | `CEC_APPROVAL_CARD_ENABLED` | Switches the card on. The app does not start with it on while `approvalBoxEnabled` is off |
| `approvalCardAssumed` | `CEC_APPROVAL_CARD_ASSUMED` | Leave it off, unless the first live try below says otherwise |

**Switch it on.** Set `approvalCardEnabled` to `true` as under "Switch one on or off", with `approvalBoxEnabled` on `true` as well. Then start a new conversation in Claude, so that it sees the tools as they now are.

**Switch it off.** Set it to `false` in the same way. Everything is then as it was with the box. Switching it, like every new version or restart, ends every card and every approval page that is waiting; nothing is sent or saved from one.

**Which approval comes.** Claude tells the connector with each call whether the place you are in can show the card:

| Where you are | What you get |
|---|---|
| A regular chat, in an app that shows cards | The card, in the chat |
| The main chat of a project, and any other place that does not show cards | A link to the approval page, in Claude's answer. See "The approval page", below |

The box, and the link that Claude holds open for you, are not used on such a copy any more. What works by the card, such as cancelling a meeting or sharing a file, gets the same link where the card is not shown.

To see what an app said of itself, look in the app's log. Each time something is put to you there is one line, such as `Approval asked for: card no, form yes, link no`. "Card" decides, and the other two change nothing. The line has no name, address or content.

**The card.** This is what you can do on it:

| You | What happens |
|---|---|
| **Send**, within 30 minutes | Exactly what the card shows is sent, once. If anything changed since, such as the signature, nothing is sent and the card says so |
| **Save as draft**, for an email alone | The same email is saved in **Drafts** and not sent |
| **Discard**, or leave the card alone | Nothing is sent and nothing is saved |

A card that you open again later shows what became of it and when, such as "Sent, Dec 24, 8:55 AM", for 30 days, and has no button. If it says **Not finished**, look before you ask Claude again: in Sent Items and Drafts for an email, in the calendar for an invite, and in Teams for a message. A card opened again names all of these, because the connector does not keep what a card was about.

**"This card is an earlier version".** Claude's app can keep the page of the card and draw it again after an update of the connector. An earlier version may not show everything, so nobody can approve on it: the card ends, nothing is sent, saved or changed, and it has no button.

- Ask Claude to do it again. You then get a link to the approval page. For 60 minutes everything of yours that needs a yes goes there, or until your app has the current card. Nobody else is affected.
- An invite with a Teams link, repeats, optional people or rooms cannot be made on the page. Close and open Claude's app, start a new conversation and ask again there.
- In the app's log, each time a waiting card is drawn there is one line: `Approval card drawn: current version`, or `Approval card refused: earlier version`, which a press on an earlier card gives too. In the audit log the refusal is a row of `cec_card_show` or `cec_card_press` with `refused-code`.

**What each line on the card means.** People, subject, files and buttons are always there in full. Only the texts can be folded.

| On the card | What it means |
|---|---|
| **From** | The real address of the account that sends, and its alias |
| **To**, **Cc**, **Bcc** | Everyone it goes to, with the number where there are several. "outside" marks an address outside your firm's own domain |
| **Subject** | For a reply or a forward it is the subject of the earlier message. Microsoft puts RE:, FW: or the like before it when it makes the email |
| The white part | The email as it will look, with your signature. Links in it cannot be clicked on the card; hold the mouse over one in the signature to see its address |
| **Signature**, with buttons | Every signature of the account, and **None**. The one in use is marked: for a reply, a reply to all and a forward that is **None** until you or Claude choose one. Press another, and the email on the card is drawn anew with it. **Send** then sends that one. This gives the card no more time than its 30 minutes |
| "is outside its days" | Claude was asked for a promotional signature by name, or you chose it, and today is not one of its days. It is used all the same |
| **Manage signatures** | Opens the signature page of the account that sends, in your browser. It does not use the card up. The card does not follow a change by itself, so ask Claude for a new one afterwards: see "Get to the page", under "Set a signature" |
| "This account has no signature", with **Add a signature** | The account has none at all, so none is added. The button opens the same page, where you can make the first one. **None** is something else: there are signatures, and this email goes without one |
| "A copy is leaving the firm" | For the regulated copy alone: see "The SharePoint warning", below |
| "This text is shortened here" | The text is longer than 1,500 characters or 20 lines. The line says how much is not shown, and **Show all** shows it. All of it is sent, whether you open it or not |
| **Files (2)** | Every file that goes along, with its size and where it is from: SharePoint, OneDrive, Microsoft 365 where Microsoft does not say which, an earlier email, the forwarded email, or written by Claude. The pictures of your signature are not counted |
| **Open** | Opens the file at Microsoft in your browser. Claude asks "Open external link" first. There is no such button where Microsoft gives an address the connector does not know, which can be so for a personal account |
| "Recommended:" under a file | Which way the connector recommends for it, and why. Where another way is possible both are buttons, with the one in use marked: see "Copy or link", below |
| "Goes as a link to where the file is kept" | The email has the file's own Microsoft address, below the text. Nobody is given access by it |
| "Groups may include people from outside" | Every address is inside your firm's own domain, but one of them can be a group with members from outside. The connector does not look into groups |
| "You have not viewed this file" | Claude wrote this text file. **View** shows all of it, and the line goes. A character that cannot be seen is shown as its number, such as `[U+200B]` |
| "Sent as a link" | The file is too large for the email. The people in To and Cc get a link for viewing only, until the date given, in UTC. If you change the file later, they see it changed. The link is made only after you press **Send** |
| "Below it goes the earlier message" | Who wrote the message you answer or forward, when, and its subject. **Show** shows its text |
| "Inside the earlier message, not counted as files" | Pictures in the text of the earlier message, which go along with it. If a name there does not look like a picture, look at the message in Outlook first |

An invite and a Teams message have a few lines of their own:

| On the card | What it means |
|---|---|
| **Attendees** | Everyone who is invited. Microsoft sends the invitations as soon as you press **Send** |
| **Start**, **End** | The day and time, with the time zone they are in. That is the zone of the invite, not always your own |
| **Place** none, **Online meeting** none | The connector cannot set either. Put a place in the text, or add one of them in Outlook afterwards |
| **Chat** | One-to-one, or a new group chat with everyone in **To** |
| **Team**, **Channel**, **People** | The full names as Teams has them. Everyone who can read the channel can read the message; the card cannot list them |

**When the card says "Drawn anew",** the same card is open in another window, or was opened again from the chat, after a signature or another way for a file was chosen on it. Only the newest one has buttons. Open the chat again to get it. Nothing was sent from the older one.

**Copy or link.** On the standard copy each file on the card goes one of three ways:

| The way | What it means |
|---|---|
| **Attached copy** | The file as it is now goes in the email. All copies and pictures together can be 25 MB |
| **Link to the file** | Only the file's own Microsoft address goes in the email. The connector makes no sharing link and gives nobody access, so people without access have to ask for it when they open it. If you change the file later, they see it changed |
| **View-only link for the recipients** | A sharing link, as under "Sharing links for larger files", below. Only for files that do not fit as copies, and only if Claude asked for it |

The connector recommends one, and uses it unless you or Claude say otherwise:

| When | Recommended |
|---|---|
| Everyone is inside, and the file is in a SharePoint library | Link to the file, whatever its size |
| Everyone is inside, and the file is in OneDrive, the Claude Work Area included | Attached copy, because others usually have no access there |
| Anyone in To, Cc or Bcc is outside | Attached copy |
| The account is a personal one | Attached copy: nobody counts as inside |
| The copies do not fit in 25 MB | View-only link, with the rules it always had |
| The file is from an email, or Claude wrote it | Always an attached copy |
| Microsoft does not say where the file is, or gives an address the connector does not know | Attached copy, with no link to the file to choose |

"Inside" means the same address domain as the account's own. Another domain of the same firm counts as outside.

To change the way, press the other one on the card. The card is drawn anew, and **Send** then sends what it shows. A way that is not possible has no button, and the card says why. You can also tell Claude beforehand, such as "send it as a link". This gives the card no more time than its 30 minutes. Where the card cannot be shown, files go as they did before: as copies, or as a view-only link if asked for. On the regulated copy there is no choice: every file goes as a copy.

**The SharePoint warning.** It is for the regulated copy alone, and is seen there only with the card switched on. On the standard copy there is none. Beside the name of a file the card says "A copy is leaving the firm", with the name of the SharePoint site, when all of this is so:

- The file is in a SharePoint library, or Microsoft does not say where it is. A file in OneDrive has no warning.
- It goes along as a copy.
- At least one person in To, Cc or Bcc has an address outside the firm's own domain.

The file is still attached, and **Send** still works: whether it may leave is for you to decide. If the site's name cannot be read, the warning comes without it. It does not catch a copy that was saved elsewhere before, such as in the Claude Work Area or in an earlier email. The box, the full page and a draft on request do not show it.

**When a sharing link is refused.** You pressed **Send**, and Microsoft did not make the link or did not let the people in. The card then says **Not sent**, names the file, and says which links are there now. No email was sent. **Send** is gone, and two buttons are left:

- **Save as draft** saves the email without any file that was to go as a link. The card names what is missing. Add it another way in Outlook, and send it there.
- **Discard** saves nothing.

To end a link that is left, see "End a link early" under "Sharing links for larger files", below.

**When the card says "Not sent" and that a draft stays,** a file could not be added, or the email that Microsoft made was not what the card showed. The email is in **Drafts**: see "A draft that was not sent", below.

**The first live try.** Do this once, with your own address and CEC-TEST in the subject. Leave every sending tool on **Always ask** in Claude until all of it works.

1. In a normal chat in the desktop app, ask Claude to send a short email without a file from `work` to yourself. A card must appear. If a link comes instead, see "If a link comes instead of the card", below.
2. Compare the card with what you asked for, press **Send**, and check that exactly that email arrives, once. Note whether Claude asks anything between your press and the sending.
3. Ask for another and press **Discard**. Ask for a third and leave it alone. Nothing is in Sent Items or Drafts.
4. Ask for another and press **Save as draft**. One draft is in Drafts, and nothing is in Sent Items. Delete it in Outlook.
5. Ask for another, and ask Claude to press **Send** itself. It must not be able to. If it is, switch the card off and open an issue.
6. Close the chat and open it again. The first card says "Sent" with the time and has no button.
7. Ask for one email with a small file from the work area and a short text file that Claude writes. Press **Open** and **View**, then **Send**. Both files arrive, and the text is what **View** showed.
8. Reply to one email, reply to all on another, and forward one with a file. Compare the people and the files on each card with what arrives.
9. Ask for an email with a file from a SharePoint library to your own `work` address alone: the card recommends **Link to the file**. Ask again with your personal address added: it recommends **Attached copy**. Switch each once, press **Send**, and check that each arrives the way the card last showed.
10. With `invitesEnabled` and `teamsEnabled` on: send one invite, one chat message and one channel post, one press each. Compare the day, the time and the people with the calendar and with Teams.

If all of it works, set `cec_send_mail`, `cec_reply_mail`, `cec_forward_mail`, `cec_create_event`, `cec_send_chat_message` and `cec_post_channel_message` to **Always allow**, for this connector only. The card is then the one approval. **Set them back to Always ask before you ever switch the approval box off.**

**If a link comes instead of the card,** Claude does not tell the connector that it can show cards. In the main chat of a project that is how it is meant to be. In a regular chat, try this. It needs no new build:

1. Check that `CEC_APPROVAL_CARD_ENABLED` is `true` on the running app, and that you started a new conversation. If either was wrong, try again first.
2. Set `approvalCardAssumed` to `true` in the same way, and start a new conversation. The connector now takes every client as able to show a card.
3. Do the live try again. If Claude says that a card is waiting but none appears, this app cannot show it: set `approvalCardAssumed` back to `false`, and the link to the page is back. Nothing was sent.

While `approvalCardAssumed` is on, no app gets the page, the main chat of a project included. So no email can be sent from an app that cannot show cards, and it is not saved as a draft either. Whether the web and phone apps show the card is not known yet: try each before you rely on it.

### The approval page

Where Claude cannot show the card, its answer has a link to a page of the connector. Open it in your browser. It shows everything the card or the box would, and an email as it will look. For a change, such as to a meeting, a contact, a task or a file, it has the title of the card and the words of its two buttons. There is no switch of its own: it comes with the approval card.

If you are not signed in to the connector in that browser, the page offers it. After the sign-in you come back to the same approval by yourself, or see what became of it if it has ended. Signing in approves nothing.

| You | What happens |
|---|---|
| **Send**, within 10 minutes | Exactly what the page shows is sent, once. If anything changed since, nothing is sent and the page says so |
| **Don't send** | Nothing is sent and nothing is saved |
| The first button of a change, such as **Change**, **Save** or **Cancel meeting**, within 10 minutes | Exactly what the page shows is done, once. If anything changed since, nothing is done and the page says so |
| **Don't** or **Keep it** | Nothing is done |
| Say in the chat that you do not want it, or want it changed | Claude withdraws it. Nothing is sent and nothing is saved, and **Send** is off, also on a page that is open already |
| Leave it alone for 10 minutes | Nothing is sent and nothing is saved, whatever it was for |

- **The page and the chat always agree.** Once an approval has ended, no press on any page sends it. The page says when it ends, in the time zone of your mailbox. If the connector cannot read that zone or does not know its name, the time is in UTC, and the page says so. While it waits, the page loads itself anew every 30 seconds.
- **A page left alone leaves nothing in Drafts**. At the end of its 10 minutes the connector asks nothing of Microsoft and lets go of what the page showed. If you want a draft, ask Claude for one: see "Drafts on request", below. Only a send that failed after your press can leave a draft, and then the page and Claude say so.
- **Asked twice.** If Claude asks for exactly the same thing while the first one waits, you get the same link. If the same message was sent in the last 60 minutes, or may have been, the page says so with the time. It still needs a press of its own.
- **"This approval is not there any more"** means that it ended more than a while ago, that the app was restarted, or that you are signed in as somebody else. After a restart nothing is sent and nothing is saved. If you had pressed **Send**, look in Sent Items and **Drafts** first. Then ask Claude for it again if you still want it. An approval is remembered for 60 minutes from its start.
- **"Sending did not finish"** means that it may or may not have gone. Look in Sent Items, the calendar or Teams before you ask again. For a change the page says **Not finished**, and where to look.
- **How it went.** Claude does not see your press. Tell it, or ask it: it looks with `cec_approval_status`, which can also withdraw an approval that still waits. It can never approve, send or lengthen one, so you can set it to **Always allow**.
- **On the page there is nothing to choose.** A signature or the way a file goes can be chosen on the card alone. For the page, tell Claude beforehand which signature you want. Files go as copies, or as a view-only link if you asked for that.

**The live try.** Do this once, with your own address and CEC-TEST in the subject:

1. In the main chat of a project, ask Claude to send a short email from `work` to yourself. Open the link in a browser where you are not signed in to the connector. Sign in: you must come back to the same approval, with nothing sent. Press **Send**, and check that exactly that email arrives, once.
2. Ask for another, open the page, and then say in the chat that it should not go. The page must say within 30 seconds that it was called off. Nothing is in Sent Items or Drafts.
3. Ask for a third and leave it alone. After 10 minutes the page must say "Not sent, and nothing was saved", and Claude the same when you ask. Nothing is in Sent Items or **Drafts**.
4. With `invitesEnabled` on, ask for one invite to yourself. Compare the day, the time, the time zone and the people on the page with the calendar.
5. In a regular chat ask for one more email. The card must still come. Press **Discard**.
6. In the main chat of a project, with items marked [CEC-TEST]: change a contact, save a task in the plan "CEC Test" with three new checklist items, and change the time of a test meeting of your own that only you are on, with cec_change_event. Compare each page with what then is in Outlook and Planner. Ask for one more change and leave its page alone: after 10 minutes it must say **Expired**, and nothing is changed.

### Pictures between the lines

Ask Claude to put a chart or a screenshot between the lines of an email. It works in a new email, a reply, a forward and a draft, with formatted text.

- **It needs** `approvalCardEnabled` and `sendEnabled` on. Claude hands a picture over from its workspace with `cec_hand_over_picture`. It can also name one by a link, or a file of an email if the copy reads mail.
- **PNG or JPG only,** at most 10 in one email, and 25 MB together with its files. At most 10 pictures and 25 MB can wait for you at a time.
- **What you see is what goes.** The card shows up to 1 MB of pictures, those of the signature included. With more, Claude gives you the link to the approval page. Below each picture stand its description, size and pixels, which are for you alone. The description goes with the email as well, for people who cannot see the picture.
- **A picture goes out with whatever its file holds,** such as the place where a photo was taken. Use a screenshot of the photo if nobody should know that.
- **They do not stay.** The connector deletes a picture once its email was sent or saved as a draft, and otherwise an hour after it was asked for. After a restart none is left: Claude must hand it over again.
- **"This is no longer exactly what the card showed"** can mean that a picture is not there any more. Nothing was sent. Ask Claude for the email again.

You can set `cec_hand_over_picture` to **Always allow**: it sends nothing and changes nothing at Microsoft.

### Drafts on request

Ask Claude for a draft, and it saves one complete email in **Drafts** with `cec_draft_mail`: a new one, a reply, a reply to all or a forward. The people, the subject, the text, the files and the earlier messages are in it, and a reply stays in its conversation. A new email has your signature. A reply, a reply to all and a forward have one only if you tell Claude which. There is no card and no question first, because this tool cannot send anything. You send the draft in Outlook, or delete it there: the connector can do neither.

- **It needs** `approvalCardEnabled` and `sendEnabled` on. A reply, a reply to all and a forward need `mailReadEnabled` too. An app that cannot show cards has the tool as well.
- **The answer** says "Saved as a draft, not sent", with the account, the people, the subject, the signature it has and the address that opens the draft in Outlook on the web. If Microsoft gives an address the connector does not know, the answer leaves it out: open **Drafts** yourself.
- **A file that is too large:** on a work account with sharing links switched on, a file from the work area or from a link is left out, and the answer names it. In every other case files over 25 MB are refused and no draft is saved. A draft never gets a sharing link. Add the file another way in Outlook, or ask Claude to send the email instead, on a card.
- **Each file goes the recommended way,** as under "Copy or link", above, unless you told Claude another. The answer says for each file whether it is an attached copy or a link to the file.
- **A read-only account** refuses it.
- If the answer says that you must check the draft first, it names what is missing or differs. See "A draft that was not sent", below.
- "Saving the draft did not finish" can leave an unfinished draft. Look in **Drafts** before you ask again.

In Claude you can set `cec_draft_mail` to **Always allow**: the worst it can do is to leave a draft you did not want. In the audit log such a call is `done` with `none` as its approval.

**The first try:** ask for one draft of each kind, with a file in one of them. Compare each in Outlook with what you asked for, and check that nothing is in Sent Items. Then ask for five drafts in a row: no question may come.

### Sharing links for larger files

With this switch on, a file that does not fit in the 25 MB can go as a sharing link in the email. It is for the standard copy and the `work` account only: Microsoft does not support a link for named people on a personal account, and the regulated copy does not start with it on.

| In `params.json` | On the running app |
|---|---|
| `sharingLinksEnabled` | `CEC_SHARING_LINKS_ENABLED` |

Switch it on or off as the three under "Switch one on or off". It is off unless you switch it on, and it does nothing while `sendEnabled` is off. Switching it off makes no more links. Those that are there keep working until they end.

**What happens.** Claude has to ask for it. Only a file from the work area or from a link you gave can go this way, and only as many as needed, the largest first. The box, the page and the preview say which: "goes as a link below the text: view only, for the recipients named above, ends on" a date 30 days ahead, and "later changes to the file show to them". Dates are in UTC. Before your yes nothing is made. After it the connector makes the link, asks Microsoft for it again and checks it. Only then does it give access to everyone the email goes to, Cc included, and send the email.

**Not with anybody in Bcc.** An email with somebody in Bcc cannot send a file as a link. It is refused before you are asked, and nothing is made. Take the people out of Bcc, send them an email of their own, or send the file another way. Bcc works as always when all files fit in the email.

**What to know before you say yes.**

- The link leads to the file itself, not to a copy. If you change the file later, the people see it changed. If you delete it, the link leads nowhere.
- People outside your company may have to prove their address to Microsoft before the file opens.
- Forwarding the email does not give anyone else access.

**When it is stopped.** Nothing is sent in any of these cases:

| The answer says | What to do |
|---|---|
| `"work" does not allow this` | Your company's settings, or your rights to the file, do not allow the link or these people. Ask whoever runs your company's Microsoft 365, or send the file another way |
| The link "lets in somebody else already" | Microsoft gave a link that was there before, with other people in it. End that link, below, and ask Claude again |
| The link "has no end date", "ends later", "is not for viewing only" or "is not for named people only" | End that link and ask again. If it comes back, open an issue which words it said |
| "The sharing link to 1 file exists now" | The link was made and people may have access, but the email did not go or may not have gone. The answer names the file, the people and the end date. Look in Sent Items first. If the email did not go, end the link |

In every one of them a link can be left in OneDrive. The answer names the files whose links were made and given to nobody, and the file that stopped it. End those links too.

Where no box can be shown, or you do not answer, the draft has no link. The answer names the file that is missing from it.

**End a link early.** With the file tools switched on you can ask Claude to end it: see "Files in OneDrive and SharePoint", below. Without them, or to shut out one person only:

1. Open [OneDrive](https://onedrive.com) as the account. For a file in a SharePoint library, open that library.
2. Find the file, open its menu (three dots) and choose **Manage access**.
3. Under **Links**, find the one for specific people and delete it. To shut out one person only, take that person out of the link.
4. Look under **People** too. If somebody from the email is there, take them out as well.

**The first try,** from `work`, with CEC-TEST in the subject. None of this has been tried with Microsoft yet.

1. Put a file of more than 25 MB in the work area. Ask Claude to send it to your own address outside your company as a sharing link. Check the box, then accept.
2. Open the link in the email that arrives. The file opens for viewing and cannot be changed.
3. In **Manage access**, check that the link is for you alone, for viewing, and ends on the date the box gave.
4. Open the link in a private window and sign in as somebody else, or not at all. The file does not open.
5. End the link, and check that it no longer opens.

### Set a signature

Each linked account that can send can have up to 10 signatures, with formatting, links and pictures. One of them is the default: the connector adds it to every new email from that account, sent or saved as a draft. Replies and forwards start without one: see "Which one an email gets", below. Another goes out in its place on its days, or when it is chosen: see "Promotional signatures", below. Without any, a new email stays plain text. Only you can set them: Claude cannot see what is in one, or change it. The page is there only while `sendEnabled` is on. The signature an account had before is called "Default" and goes out as before until you save it again.

**Get to the page** in one of three ways:

- **From the card of an email:** press **Manage signatures**, or **Add a signature** where the account has none. Claude may ask first whether to open the link. The card goes on waiting, but it does not follow a change by itself: ask Claude for a new one afterwards. If you change the signature the card has in use, **Send** on the old card sends nothing and says so. An invite and a Teams message have no signature, so their cards have no such button.
- **From the chat:** tell Claude that you want to change your signature or open the settings. It gives you the address of the page of each account that can send, from `cec_list_accounts`.
- **From the Linked accounts page:** press **Set or change** on the account's row.

If the browser is not signed in to the connector, or was signed in more than an hour ago, you first choose an account and sign in at Microsoft. Then the signature page you asked for opens by itself. If it is of an account that is not linked to you, the Linked accounts page opens instead. A sign-in leads to no other place than these two, except back to Claude when you connect it.

There is no such button or address for an account that is for files alone, and none at all while `sendEnabled` is off.

The page needs scripts in the browser. It runs only the connector's own, and is the only page that runs one.

**From Outlook:**

1. In Outlook, open an email that has the signature. Select the signature alone and copy it.
2. Open the signature page of the account, as above. If there are signatures already, press **New signature**, or **Open** beside the one to change.
3. Click in the box and paste. The connector cleans what you pasted and draws the page anew. It names what it took out, such as scripts, hidden parts and styles that emails cannot rely on. Nothing is saved yet.
4. Outlook for Windows often does not hand its pictures to the browser. Each picture that is missing keeps its place, with a dashed line around it. Choose its file under **File for this place**, or tick **Take this picture out**. The connector never fetches a picture from a web address.
5. Give each picture a description, and a link if it should have one.
6. Change the text in the box if you want to. Below it you see how the signature looks under an email.
7. Give it a name and press **Save**. If the page says "Nothing was saved", it says why, and what you had in the box is still there. Only files you had chosen have to be chosen again if the page asks for them.

**From a file,** such as `signature.html`:

1. Open the file in the browser, by a double click.
2. Click in the page, press Ctrl+A and then Ctrl+C.
3. Go on with step 2 above. Pictures that lie beside the file, or on a website, have to be chosen one by one.

**The limits:**

| What | At most |
|---|---|
| Pictures | 8, PNG or JPG, shown up to 600 pixels wide |
| All pictures together | 500 KB. From 150 KB on the page warns, because they go with every email |
| Links | 15. Neighbors that lead to the same address, with nothing or only a space between them, become one and count as one |
| Text | 4,000 characters |
| Formatting, without the pictures | 100 KB |
| One request to the page | 2 MB. Above that nothing is sent: use smaller pictures |

**Promotional signatures.** For an event or an offer, give a signature a first and a last day on its page.

- From the first day to the last, both included, it goes out by itself. Afterwards the default is back. There is nothing to switch.
- The days are those of the time zone of the browser you saved it from. The list names that time zone. After a move, save it again.
- The days of two signatures of one account cannot overlap, and the default cannot have days: the page refuses both and says why. For one day, give the same day twice.
- A signature without days that is not the default is used only when it is chosen.

**Which one an email gets,** in this order: the one you choose on the card; the one you tell Claude to use; a promotional one on its days; the default. The last two are for new emails. A reply, a reply to all, a forward and a draft of one get none by themselves, on the days of a promotional one too. Only in an app that cannot show the card does a reply or a forward that is sent still get one as a new email does, because nobody could choose there. You can say "with the signature Event" or "without a signature". With the card on, Claude sees the names of your signatures and nothing else of them. If it gives a name that is not there, nothing is prepared and it gets the list. If the days of a signature begin or end between the card and your press, nothing is sent and the card says so: ask Claude for a new one.

**The first try:** save a signature with today as its first and last day. Ask Claude for an email to yourself: the card shows that one, marked as in use. Choose another on the card, press **Send**, and check that the email that arrives has the one you chose. Then take the days out again.

**The other buttons.** **Make default** changes which one goes out on all other days. **Copy to** takes over a signature of another account that is linked on the same copy, without its days; a later change to one does not change the other. **Remove** deletes one for good, after a question. The default can only be removed last: make another one the default first. Unlinking the account removes all of its signatures.

Then send one email to your own Outlook address and one to a Gmail address of yours, and look at both. A yes is for the signature as it was when you were asked: if you change it in between, ask Claude again.

### A draft that was not sent

These answers mean that an email is in **Drafts** of that account and was not sent:

- "The person did not answer", or that this client cannot show the connector's approval box or the link to its full page: nobody said yes. This is for a copy with the card off alone. The draft holds what the page or the box would have sent. If the answer adds that the person must check it first, it also names what differs.
- "File 1 of 2 is missing from it", or the like: a file could not be fetched or added, or it changed meanwhile. Or it is too large, and its sharing link is made only after a yes. The answer gives its name.
- "The draft that Microsoft made is not what the person approved": the connector reads the draft of a reply, a forward or an email with files back before it sends it. The answer names what differs: the people, the files or the earlier message.

"Sending did not finish" and "Saving the draft did not finish" can leave a draft too, and of a reply, a forward or an email with files an unfinished one: see "After a failed send", below.

Open the draft in Outlook and compare its people, files and text with what you asked for. Then send it there, or delete it: the connector can do neither. Do not ask Claude to send it again while the draft is there, or it may go twice.

If replies are stopped like this again and again although the drafts look right, note which part the answer names and open an issue. In the audit log such a call is `failed`, and the app's log says "the draft reads back differently" with the same part.

### After a failed send

"Sending did not finish" means that the message may or may not have gone. The app never tries again by itself. Before anyone asks Claude to send it again:

1. In Outlook, look in **Sent Items** of that account. If the message is there, Microsoft took it: do not send it again.
2. If it is not there, wait a few minutes and look again, also in **Outbox**. Then look in **Drafts**. A draft that is still there has not gone: send it from Outlook, or delete it and ask Claude again. The connector cannot delete it. The draft of a reply, a forward or an email with files may be unfinished: it can lack your text, the people, the files or the signature. Compare it with what you asked for first, or delete it.
3. If it is in none of them, it most likely was never made. Ask Claude again.

"Nothing was sent" means just that. If the answer says that Microsoft no longer accepts the stored sign-in, link the account again on the Linked accounts page. The code is used up, so ask for a new preview.

The app's log in the Azure portal has one line for each failure, such as "Tool call failed: Microsoft Graph answered 503". It never holds a recipient, a subject or any text. In the audit log the call is `failed`, with the message's ID if Microsoft had given one.

### After a failed invite

"Creating the event did not finish" means that the event and its invitations may or may not have gone. Microsoft sends the invitations as soon as it saves the event, and the app never tries again by itself. Before anyone asks Claude to create it again:

1. In Outlook, open that account's **Calendar** at the day and time of the event. If the event is there, Microsoft saved it and sends the invitations: do not create it again, or everyone is invited twice.
2. If it is not there, wait a few minutes and look again. If it is still not there, it most likely was never made: ask Claude again.
3. To call off an event that should not have been made, cancel it in Outlook, which tells the people invited. The connector cannot change, cancel or delete an event.

"Nothing was done" means just that. The sign-in, the used code and the app's log work as described above for email. In the audit log the call is `failed`, without an ID, even if the event was made.

### After a failed chat message

"Sending did not finish" means that something may have been made in Teams. A chat message takes two steps: Microsoft gives the chat, then takes the message. The app never tries either again by itself. The answer says which step failed:

- "The message was not sent, but the chat may or may not have been made": the first step failed.
- "The message may or may not have gone, and the chat may exist without it": the second step failed.

Before anyone asks Claude to send it again:

1. In Teams, signed in as that account, open **Chat** and look for the chat with those people. If the message is there, it has gone: do not send it again.
2. If it is not there, wait a few minutes and look again.
3. If there is still no message, but a new group chat without one, write the message there yourself. Asking Claude again makes a second group chat with the same people. The connector cannot delete a chat or a message.
4. For one person, or if there is no new chat, ask Claude again. With one person Microsoft uses the chat that is already there.

"Nothing was done" means just that: also when the people could not be looked up, or when one of them is not in the firm's directory, is a guest or is named twice. The answer names that person by their place in the list. The sign-in works as described above for email.

When a step at Microsoft failed, a lookup included, the app's log has a line as for email, and in the audit log the call is `failed`, without an ID, even if the chat was made or the message went. When a person was refused, the audit log says `refused-input` and the app's log has no line.

### After a failed channel post

"Posting did not finish" means that the message may or may not have gone. The app never tries again by itself. Before anyone asks Claude to post it again:

1. In Teams, signed in as that account, open the team and the channel and look for the message. If it is there, it has gone: do not post it again.
2. If it is not there, wait a few minutes and look again. If it is still not there, it most likely never went: ask Claude again.
3. To take back a post that should not have gone, delete it in Teams. The connector cannot edit or delete a message.

"Nothing was done" means just that: also when the team or the channel could not be looked up, or was refused. The answer says why:

- No team or channel has that ID or that whole name. The answer lists the names to choose from, at most 50. The connector never takes the closest one.
- Several have that name. The answer lists each with its ID: ask Claude again with the ID.
- The team is archived, or the channel is a shared one, which can hold people outside the firm. Write there in Teams yourself, if at all.
- Microsoft's list of teams or channels is too long to search, more than 10 pages, or goes on at an address outside Microsoft Graph.

The sign-in and the used code work as described above for email. When a step at Microsoft failed, a lookup included, the app's log has a line as for email. In the audit log the call is `failed`, without an ID if the lookup failed. If the post itself failed, the row holds the IDs of the team and the channel, even if the message went. It holds the same two if the sign-in stopped working just before the post: then nothing was posted, and the answer says so. When a team or channel was refused, the audit log says `refused-input` and the app's log has no line.

## Files in OneDrive and SharePoint

One switch gives Claude tools for the files of the linked accounts: to find, copy, move, save, replace and open them, and to see and end sharing links. It is for the standard copy only: the regulated copy does not start with it on, and has a switch of its own for saving alone: see "The switches of the regulated copy".

| In `params.json` | On the running app |
|---|---|
| `filesEnabled` | `CEC_FILES_ENABLED` |

Switch it on or off as the three under "Switch one on or off". It is off unless you switch it on, and the app does not start with it on while the approval card is off. Then start a new conversation in Claude. `cec_save_attachments` is there only with `mailReadEnabled` on as well.

**Before the first use:**

1. Take back what Microsoft allowed before for `personal`, and link it again: see "The personal account", above. No further permission should be needed. That has not been tried with Microsoft yet.
2. Under **Changes allowed** on the Linked accounts page, switch read-only off for each account whose files Claude may change.
3. In Claude, allow the workspace to reach the connector's web address (Settings, Capabilities). Without that, saving from Claude and opening a file do not work.
4. In Claude, set **Files: open in Claude's workspace** to **Always ask**, and the other file tools that show no card to **Always allow** if you like.

**What reaches what.** `work` reaches its own OneDrive and the SharePoint libraries that you can open. `personal` reaches its own OneDrive alone. Files go from `personal` to `work` on a card, and never from `work` to `personal`.

| In Claude | Tool | What it does | Asks you |
|---|---|---|---|
| Files: find | `cec_find_files` | Finds by words, or lists one folder | No |
| Files: check progress | `cec_file_job` | Says what became of a copy, or of files that are being saved | No |
| Files: see who can open | `cec_file_access` | Lists who can open one file, and its sharing links. It never gives the address of a link | No |
| Files: copy, Files: move | `cec_copy_files`, `cec_move_files` | Up to 10 files between private folders of one OneDrive | No |
| Files: save from Claude | `cec_save_file` | Saves one file of up to 237 MB (249,000,000 bytes) from Claude's workspace into a private folder | No |
| Files: save attachments | `cec_save_attachments` | Saves the files of one email of `work` into a private folder | No |
| Files: open in Claude's workspace | `cec_open_file` | Lets Claude's workspace fetch one file of up to 250 MB | Only if Claude is set to ask |
| Files: copy, move or replace with approval | `cec_share_files` | Up to 50 files, also into a SharePoint library or a shared folder, or from `personal` to `work`. Replaces the content of a file, on `work` alone | On a card |
| Files: end a sharing link | `cec_end_link` | Ends one link that is set on the file itself | On a card |

**What holds for all of them.**

- **No file is ever deleted.** Where a copy takes the place of a move, the original stays, and you can delete it yourself.
- **A name that is in use is refused.** Nothing is replaced unless you press **Replace** on a card. The earlier version then stays in the version history at Microsoft.
- **A folder counts as private** only when Microsoft says clearly that nobody but you can open it. Anything else needs the card.
- **Read-only** stops every change to an account. Finding, seeing who can open, and opening a file still work.
- **A card** lasts 30 minutes and works once. If anything changed since it was drawn, nothing is done and the card says so. An app that cannot show cards gets a link to the approval page for the two tools with a card.

**Opening a file.** Claude gets an address that works once and for one hour, and a new one ends the last. The connector passes the file on and keeps nothing of it. Whoever has the address can fetch that one file, so the address is never logged. What is in the file goes into Claude's workspace, and from there into the conversation if Claude reads it. If Claude wants to open a file that you did not name, refuse it: something it read may have told it to.

**Ending a link.** Ask Claude who can open the file, and which link to end. A link that comes from a folder is refused, and Claude names the folder: end it there yourself, in OneDrive or SharePoint, because it opens everything in that folder. An ended link cannot be brought back.

**The temporary disk.** Four tools keep a copy on the app's own disk for as long as the file is on its way: saving from Claude, saving attachments, replacing, and copying from `personal` to `work`.

- It is one file at a time for each person, and at most 500 MB in all. Each copy is deleted when it is done or has failed, after an hour, and when the app starts. It is never in the `state` share.
- "Another file of this person is on its way already" means to wait: ask Claude for the progress. An address that nobody used gives its place back after an hour.
- "The connector has no temporary disk now" means that the app could not write there. The other tools go on working. Restart the app, as in step 3 under "The signing key". If it stays so, open an issue.
- After a restart the connector does not know what became of a file that was on its way. Look in the folder.

For each file that was saved or opened, the app's log has a line with its size, the time it took and the most memory used so far. It has no name and no address.

**Sign out.** With the switch on, the Linked accounts page has a **Sign out** button. It ends the sign-in of that browser and nothing else: accounts, signatures and read-only stay as they are, and Claude goes on working.

**Going back.** To stop the file tools at once, use the command for the running app under "A new version, or a changed setting", with `CEC_FILES_ENABLED=false`, and put `false` in `params.json` too. That starts the app anew. Every waiting card and every address ends, and a file that is being saved at that moment may or may not be there: look in the folder. What was copied, moved, replaced or saved before stays as it is, and so does an ended link. To go back to an image from before the file tools, first delete the line `filesEnabled` from `params.json` and use the `standard.bicep` that belongs to that image.

**The first try,** with files marked CEC-TEST only. None of this has been tried with Microsoft yet:

1. Find a file and list a folder, on both accounts.
2. Copy one file and move another, between ordinary folders of one OneDrive. No card may come. If one is asked for, open an issue: Microsoft may describe an ordinary folder in another way than expected.
3. On a card, copy a file into a library, and replace a file. Check in SharePoint that the earlier version can be restored.
4. Save a file of 50 MB and one of 249,000,000 bytes (237 MB, the most) from Claude, to each account. Save one under a name that is in use: it is refused, and the old file is as it was.
5. Save an attachment of an email. Then send an email from `work` to your own address with a file from `personal`, and check that the card names both accounts.
6. Open a file in Claude's workspace, and one of 250 MB. Azure may cut off a transfer that takes longer than 4 minutes: Claude then says that the file did not arrive whole.
7. Make a sharing link for a test file. Ask who can open the file, end the link, and check that it no longer opens. Do the same with a link on the folder that the file is in: it must be refused, and the folder named.
8. Sign out, and check that the accounts and signatures are still there.

## Calendar and mailbox

Three switches give Claude tools for the calendar, the mail folders and the out-of-office reply. They are for work accounts, so for `work` and never for `personal`. The regulated copy has the same three: see "The switches of the regulated copy".

| In `params.json` | On the running app | What it switches on |
|---|---|---|
| `calendarEnabled` | `CEC_CALENDAR_ENABLED` | Seeing the calendar, finding people and free times, and own entries. With `invitesEnabled` on as well: more for invites, changing a meeting and answering an invitation |
| `cancelEnabled` | `CEC_CANCEL_ENABLED` | Cancelling a meeting. It also needs `calendarEnabled` and `invitesEnabled` |
| `mailboxEnabled` | `CEC_MAILBOX_ENABLED` | Mail folders, filing mail and the out-of-office reply |

Switch them on or off as the three under "Switch one on or off". Each is off unless you switch it on. The app does not start with one of them on while the approval card is off, or with `cancelEnabled` on while `calendarEnabled` is off. Then start a new conversation in Claude. No new permission is needed at Microsoft.

**Before the first use:**

1. Under **Changes allowed** on the Linked accounts page, switch read-only off for `work`. Reading works without that.
2. In Claude, set all thirteen tools below to **Always allow**. Whatever others get or see waits for your press on the card.

| In Claude | Tool | What it does | Asks you |
|---|---|---|---|
| Calendar: list events | `cec_list_events` | Events between two days, up to 31 days. An entry marked private is listed by its time alone | No |
| Calendar: read an event | `cec_read_event` | One event with its people and text | No |
| Calendar: find people | `cec_find_people` | Colleagues by name, and who is in a group | No |
| Calendar: find free times | `cec_find_times` | When up to 20 colleagues are free or busy, and times that suit all. Never what they are doing | No |
| Calendar: save an own entry | `cec_save_entry` | Makes or changes an entry with nobody else on it, and marks it as private or not | No |
| Calendar: create an event | `cec_create_event` | Sends an invite, if asked for with a Teams link, repeats, optional people, rooms and marked as private | On a card |
| Calendar: change a meeting | `cec_change_event` | Changes subject, time, place, people or the private mark of your own meeting | On a card |
| Calendar: cancel a meeting | `cec_cancel_event` | Cancels your own meeting, one date of it or the whole series | On a card |
| Calendar: answer an invitation | `cec_answer_invite` | Accepts, accepts as tentative or declines | On a card |
| Email: list folders | `cec_list_mail_folders` | The mail folders, with those inside them | No |
| Email: file in a folder | `cec_file_mail` | Moves up to 10 emails into a folder | No |
| Email: file many in a folder | `cec_file_many_mails` | Moves 11 to 50 emails into a folder | On a card |
| Email: out-of-office reply | `cec_out_of_office` | Shows the reply that is set, and switches it on or off. With off it can also clear the saved texts and change who outside gets a reply | On a card, but not for showing it |

**What holds for all of them.**

- **Nothing is deleted.** Microsoft moves a cancelled meeting to Deleted Items, and no tool empties that. An own entry you delete yourself, in Outlook.
- **No mail goes into Deleted Items, Junk, Drafts, Sent Items or Outbox,** or into a folder inside one of them, and none is moved out of the last three.
- **Moving ends at the first email that fails.** Claude says which were moved. Only a move that Microsoft was too busy for is tried once more: see "When Microsoft is busy", below.
- **An out-of-office reply always has an end,** at most one year after its start. The card for switching it on also shows a saved text that the new one takes the place of, under "Saved now, will be replaced".
- **Switching the reply off keeps its texts in Outlook,** and who outside the firm gets one. If you want more, say so: "and clear the texts" empties the one for colleagues and the one for others, and "and nobody outside" changes who gets a reply. The card then shows each text that goes, and the new setting beside the one of now. This also works while the reply is off: the card asks "Change your saved out-of-office reply?", and it stays off.
- **A room is not booked until it has accepted.** Look at the meeting in Outlook.
- **The text of a meeting with an online link is never changed,** because the link is inside it.
- **Read-only** stops every change. Reading still works, and so does showing the out-of-office reply.
- **A card** lasts 30 minutes and works once. If anything changed since it was drawn, nothing is done and the card says so. If it says **Not finished**, look in the calendar, the mail folders or the automatic replies in Outlook before you ask again.

**Going back.** To stop the tools at once, use the command for the running app under "A new version, or a changed setting", with the switch on `false`, and put `false` in `params.json` too. That starts the app anew, and every waiting card ends. What was sent, changed, moved or switched on before stays as it is: a reply that is on goes on until its end, or until you switch it off in Outlook. To go back to an image from before these tools, first delete the lines of the three switches from `params.json` and use the `standard.bicep` that belongs to that image.

**The first try,** with items marked [CEC-TEST], and invites to your own addresses only. None of this has been tried with Microsoft yet:

1. Compare one week with Outlook: a repeating meeting, a whole-day event and a week in which the clocks change.
2. Ask for the free times of one colleague. The answer must hold no subject and no place. If it does, switch the calendar off and open an issue.
3. On cards: send a repeating invite with a Teams link and an optional person, change its time, cancel one date, and cancel the rest. After the change, check that everybody is still on it and that the link still works.
4. Send an invitation from your personal address to `work`, and answer it. Check that the answer arrives with its message, and what becomes of the event after declining.
5. File 10 emails into a folder and find them again. Then ask for 11: the card must come, and after **Move** all 11 are in the folder. Ask for one into Deleted Items: it must be refused.
6. On a card, switch the reply on for a day in the future. Compare both texts, the start and the end in Outlook, and check that nothing else in the settings changed. Switch it off again, and check that Outlook still has the texts. Then ask to clear them: the card must show both, and Outlook must have neither afterwards.

## Teams, contacts and tasks

Three switches give Claude tools for reading Teams, for the contacts and for the tasks in To Do and Planner. They are for work accounts, so for `work` and never for `personal`. The regulated copy has the same three: see "The switches of the regulated copy".

| In `params.json` | On the running app | What it switches on |
|---|---|---|
| `teamsReadEnabled` | `CEC_TEAMS_READ_ENABLED` | Listing, reading and searching chats and channels |
| `contactsEnabled` | `CEC_CONTACTS_ENABLED` | Finding, adding and changing contacts |
| `tasksEnabled` | `CEC_TASKS_ENABLED` | Tasks in To Do and in the basic plans of Planner |

Switch them on or off as the three under "Switch one on or off". Each is off unless you switch it on. The app does not start with the one for contacts or for tasks on while the approval card is off. Reading Teams and sending in Teams (`teamsEnabled`) do not need each other. Then start a new conversation in Claude. No new permission is needed at Microsoft.

**Before the first use:**

1. Under **Changes allowed** on the Linked accounts page, switch read-only off for `work`. Reading works without that.
2. In Claude, set all thirteen tools below to **Always allow**. Whatever others get or see waits for your press on the card.

| In Claude | Tool | What it does | Asks you |
|---|---|---|---|
| Teams: list chats | `cec_list_chats` | Up to 50 chats, by their last message | No |
| Teams: read a chat | `cec_read_chat` | Up to 50 messages of one chat at a time, newest first | No |
| Teams: list teams and channels | `cec_list_channels` | Your teams, or the channels of one, also those that other teams share | No |
| Teams: read a channel | `cec_read_channel` | The newest posts of one channel, up to 20, with their replies, also of a shared one | No |
| Teams: search messages | `cec_search_teams` | Messages by words, sender and dates, up to 25, each with its chat, or its team and channel. The newest may not be found yet | No |
| Contacts: find | `cec_find_contacts` | Contacts by name, company or address, in the main contacts folder | No |
| Contacts: save | `cec_save_contact` | Makes a contact, or adds to one. It never replaces or empties anything | No |
| Contacts: change | `cec_change_contact` | Replaces or empties a field, with old and new for each | On a card |
| Tasks: list | `cec_list_tasks` | The lists and tasks of To Do, and the tasks in Planner that you have | No |
| Tasks: read a task | `cec_read_task` | One task with its notes and checklist, and in Planner who has it | No |
| Tasks: list plans | `cec_list_plans` | Your basic plans, or the columns and tasks of one | No |
| Tasks: save own tasks | `cec_save_tasks` | Adds, changes or ticks off up to 10 tasks in To Do lists that nobody else sees | No |
| Tasks: save shared tasks | `cec_save_shared_tasks` | The same in shared To Do lists and in Planner | On a card |

The exact names in the first column are in Claude's list of tools; the second column is what the audit log has.

**Answering in Teams.** With `teamsEnabled` and the approval card on, Claude can also write into a chat that is there already, and under a post in a channel. The card or page then shows the topic, everybody in the chat and the text, and warns with name and mail domain of whoever is outside the firm. Read that line before you press: a guest, and somebody whose firm Microsoft does not give, count as outside. If somebody joins between the card and your press, nothing is sent. Where Microsoft does not give the people of a chat, or does not say that it is a one-to-one, group or meeting chat, nothing can be sent there. A channel is never written into as if it were a chat.

**What holds for all of them.**

- **Nothing is deleted.** No tool deletes a message, a contact or a task, or takes an item out of a checklist. Do that yourself, in Outlook, To Do, Planner or Teams.
- **Everything that you can open in Teams can be read,** also chats with people outside the firm.
- **Shared channels** can be read, and nothing can be posted there. The list of teams also has those in which you are only in a shared channel, marked "Only shared channels", and "In another firm" where that is so. The list of a team's channels also has those that other teams share with it, with the ID of the team that they belong to. If Microsoft does not give these, the answer says "Channels shared by others could not be listed" and has the rest all the same.
- **A post found by search** names its team and channel. "Team: not found" means that the channel is in none of your teams, as a shared one can be, or that Microsoft did not give a list.
- **A list counts as shared** when Microsoft says so, when it belongs to somebody else, or when Microsoft does not say. Then only the card can change it.
- **Planner tells people by email** when a task is given to them. The card says so beside each new person. Only colleagues can be added, and at most 20 people can be named in one call.
- **Who has a task in Planner** is given by name and address when Claude reads that task, at most 20 people. Whoever is not in the firm's directory is counted. In the list of a plan's tasks it is a number.
- **A checklist in Planner** is read in the order that Planner's own screen shows. New items come below those that are there, in the order in which you gave them.
- **Premium plans cannot be seen.**
- **Tasks of the list for flagged emails** can only be ticked off. **A repeating task** keeps its repeats.
- **Somebody else's change is never overwritten in Planner.** If a task changed after the card was drawn, nothing is done and the card says so.
- **Saving several tasks ends at the first that fails.** Claude says which were saved. Nothing is tried again by itself. In Planner the notes and the checklist are saved after the task: if that fails, the task is there without them.
- **In an app or chat that cannot show the card,** such as one of a project, a tool that needs it gives a link to the approval page instead. So does a Teams message. Nothing is done before you press the button there.
- **Read-only** stops every change. Reading still works.
- **A card** lasts 30 minutes and works once. If it says **Not finished**, look at the contact in Outlook, or in To Do and Planner, before you ask again.

**Limits at Microsoft.** Contacts and To Do count with the mailbox: see "When Microsoft is busy", below. In Teams and in Planner the connector makes one request at a time for each person, and in Teams it waits a second between two for the same chat or channel. So reading a very long chat, or saving 10 tasks in Planner, can take a while.

**Going back.** To stop the tools at once, use the command for the running app under "A new version, or a changed setting", with the switch on `false`, and put `false` in `params.json` too. Every waiting card ends then. What was saved or sent before stays as it is. To go back to an image from before these tools, first delete the lines of the three switches from `params.json` and use the `standard.bicep` that belongs to that image.

**The first try,** with items marked [CEC-TEST]. None of this has been tried with Microsoft yet:

1. Compare the five newest chats and one channel with Teams, and search for a known test message. Search for a known post too: Claude must name its team and channel, and never a chat. Read a post without replies: it must say "Replies: none". A chat that was unread must still be unread in Teams afterwards. If it is not, open an issue.
2. List your teams. If one says "Only shared channels", list its channels and read one. If a team has a channel that another team shares with it, read that too. open an issue what Microsoft did not give, above all for a channel of another firm.
3. On a card, answer in a group chat and under a post, to people you name first. If there is a chat with somebody outside the firm that you may use, the warning must name them.
4. Add a contact, add a number to it and find it. On a card, replace its address. Check in Outlook that everything else in the contact is as before, notes included.
5. Look at one list of your own in To Do: Claude must say "Shared: no". If it says "not known", every change needs the card: open an issue. Then add 10 tasks in one call, change them and tick them off, and tick off one flagged email. Compare the days in To Do.
6. On a card, in the plan "CEC Test": add 2 tasks, one of them for yourself with a day, notes and a checklist of three items, and tick one off. Compare the day and the order of the checklist in Planner, and see whether an email came. Read a task that several people have: Claude must name them. Leave one card alone: nothing may be changed.
7. In a chat of a project: reading must work, and a tool of the card must give a link to the approval page.
8. In the app's log there must be no message, name, title or address.

## The switches of the regulated copy

The regulated copy may have most of what the standard copy has. Every switch is off in `infra/regulated.bicep`, so decide on each. With all of them off, approval is by the preview, its one-time code and Claude's own question. One thing is there all the same, whatever the switches say: the storage account for the locked copy of the audit log, to which every tool call writes. While it takes no line, no tool does anything: see "The locked copy of the audit log", below.

| In the parameters file | On the running app | What it switches on there | Needs |
|---|---|---|---|
| `approvalBoxEnabled` | `CEC_APPROVAL_BOX_ENABLED` | The approval box | |
| `approvalCardEnabled` | `CEC_APPROVAL_CARD_ENABLED` | The approval card, the approval page and drafts on request | `approvalBoxEnabled`, and the locked copy of the audit log, below |
| `calendarEnabled` | `CEC_CALENDAR_ENABLED` | The calendar | `approvalCardEnabled` |
| `cancelEnabled` | `CEC_CANCEL_ENABLED` | Cancelling a meeting, with `invitesEnabled` on as well | `calendarEnabled` |
| `mailboxEnabled` | `CEC_MAILBOX_ENABLED` | Mail folders, filing mail and the out-of-office reply | `approvalCardEnabled` |
| `teamsReadEnabled` | `CEC_TEAMS_READ_ENABLED` | Reading Teams | |
| `contactsEnabled` | `CEC_CONTACTS_ENABLED` | Contacts | `approvalCardEnabled` |
| `tasksEnabled` | `CEC_TASKS_ENABLED` | Tasks in To Do and Planner | `approvalCardEnabled` |
| `fileSavingEnabled` | `CEC_FILE_SAVING_ENABLED` | Finding files and saving new ones: see below | `approvalCardEnabled` |

The switches for email, invites, Teams messages and reading mail are the same as on the standard copy. Cc, Bcc, the signature and attachments come with the one for email.

- **Switch the box and the card on together.** With the card on, your one press takes the place of the two approvals. With the box alone, one answer in the box does.
- **The app does not start** with a switch on whose need is off. It never starts on this copy with `CEC_SHARING_LINKS_ENABLED`, `CEC_APPROVAL_CARD_ASSUMED` or `CEC_FILES_ENABLED` on: sharing links, a card for an app that does not say it can show one, and the other file tools are not for it. The app's log names the setting.
- **What the sections above say of `work`** holds there for `regulated`, the one account of that copy. There is no `personal`, and no file comes from another account.
- **A SharePoint file for somebody outside** goes as a copy, with a warning on the card: see "The SharePoint warning".
- **In a chat,** whoever is not surely of the firm of the `regulated` account counts as outside, and the card names them.
- **A meeting that is running** keeps its end: Claude cannot make it longer or shorter. Do that in Outlook or Teams. Two things are still possible, as on the standard copy: moving it to a later start, and changing the time of the whole series that it belongs to. With others on it, both need your press on the card. An own entry with nobody else on it can be moved without one.

**Saving files without the other file tools.** `fileSavingEnabled` gives Claude **Files: find**, **Files: save from Claude**, **Files: check progress** and, with `mailReadEnabled` on, **Files: save attachments**. What "Files in OneDrive and SharePoint" says of these four holds here too, with the temporary disk and the **Sign out** button. The differences:

- Claude saves new files into private folders of the account's own OneDrive alone. To have one in a library or a shared folder, move it there yourself.
- Nothing is replaced. A name that is in use is refused, and there is no tool on this copy that could replace a file on a card.
- Claude cannot copy, move, share or open a file there, or end a link.
- For saving from Claude, allow the workspace to reach the web address of this copy (Settings, Capabilities).

On a copy with `filesEnabled` on, this switch changes nothing. `infra/standard.bicep` does not have it.

## The locked copy of the audit log

On the regulated copy every row of the audit log also goes to a storage account of its own, where the app can add lines and do nothing else. `infra/regulated.bicep` makes it: the account `stcecregulatedaudit`, the container `audit`, a policy that keeps every file for 1,827 days, and a role for the app's identity that can only add. It gives the app the address as `CEC_AUDIT_COPY_URL`. The app does not start there with the card on and without that setting. The standard copy has none, and does not start with that setting. The rows in the `state` share stay as they are.

The commands of this section are for the regulated subscription, by a person who may use it, in a Cloud Shell session of its own:

```bash
az account set --subscription "<subscription name of the regulated copy>"
GROUP=rg-cec-regulated
AUDIT=stcecregulatedaudit
```

### When the store takes no line

**"The audit log cannot be written. Nothing was done."** Each line is written before the tool does anything, so without the store no tool does anything there, reading included. The app tries a line three times within 10 seconds.

- **Right after the first deployment** this is normal for some minutes, until Azure knows the new role.
- **The app's log** says of which kind the failure was, and nothing else: "The locked copy of the audit log was not written: it refused the app", for example. "Refused the app" or "got no pass" means the role or the identity: deploy again, which puts the role back. "Did not answer in time", "could not be reached" and "answered with an error" mean Azure: look at its status page, and wait.
- **Something that was done stays done.** Where only the last line of a call fails, the person gets the true answer. That line is kept in the folder `audit-owed` of the `state` share and written before any other one, at the next call or the next start. Never empty that folder.
- **A press on the card** that came to nothing for this reason can be made again. On the approval page it cannot: ask Claude for a new link.

### Read the copy

There is no key for this account, and an Owner cannot read it without a role either. Give yourself the role for reading once, and wait a few minutes:

```bash
az role assignment create --role "Storage Blob Data Reader" --assignee "$(az ad signed-in-user show --query id -o tsv)" \
  --scope "$(az storage account show -g $GROUP -n $AUDIT --query id -o tsv)"
```

Then download, for example, one month:

```bash
mkdir copy && cd copy
az storage blob download-batch --account-name $AUDIT --source audit --destination . --pattern '2027-01-*' --auth-mode login --output none
```

There is one file for each UTC day, `2027-01-31.jsonl`, and on a day with very many lines a second one, `2027-01-31-2.jsonl`. Each line is one row as it was at that moment, with the fields that "Export the audit log" explains and two more: `id`, which is also in the name of the row's file in the `state` share, and `number`, which counts up from 0.

- **What became of a call is the line with the highest `number` for its `id`.** The lines before it show how far it had come. A last line that says `failed` with no other after it can be a call that a restart cut off.
- **Order by `number`, not by the place in the file.** A line that is there twice is the same line, written again because Azure's answer got lost.
- **A line with the number 1000000** was written after a start, because the small file with what was owed was damaged. It is the row as the app's own disk has it. Where that could not be read either, the line has only `id`, `number`, `time` and the outcome `missing`: what became of that call is not known, and the lines before it show how far it had come.
- **A call around midnight** can have its last line in the file of the next day, and a line that was owed is in the file of the day on which it was written.

This gives the last line of each row, oldest first:

```bash
node -e '
const { readFileSync, readdirSync, writeFileSync } = require("node:fs");
const last = new Map();
for (const name of readdirSync(".").filter((each) => each.endsWith(".jsonl")))
  for (const line of readFileSync(name, "utf8").split("\n").filter(Boolean).map((each) => JSON.parse(each)))
    if (line.number >= (last.get(line.id)?.number ?? -1)) last.set(line.id, line);
const rows = [...last.values()].sort((a, b) => (a.time < b.time ? -1 : 1));
writeFileSync("rows.jsonl", rows.map((row) => JSON.stringify(row)).join("\n") + "\n");
console.log(rows.length + " rows");
'
```

Delete the folder from Cloud Shell when you have finished.

### Lock it

The policy is made **unlocked**. The app can already change nothing, but an administrator can still shorten the policy or take it away. The lock ends that. Do it only after the test day and on the owner's word at that time, because **nobody can undo it, Microsoft included**:

- For 1,827 days no file can be changed or deleted, by anybody. New lines can still be added.
- The period can then only be made longer, and that only a few times. It can never be made shorter.
- The container, the storage account and the resource group with it cannot be deleted while a file in it is kept. They cost a little for as long.
- Anything that went in by mistake stays as well.

1. Look at the policy. It must say `1827`, `true` for `allowProtectedAppendWrites`, and `Unlocked`:

   ```bash
   az storage container immutability-policy show -g $GROUP --account-name $AUDIT --container-name audit
   ```

   If `allowProtectedAppendWrites` is not `true`, stop: with a lock on that, the app could write no line any more.

2. Call `cec_list_accounts` in Claude, and check that its line is in the file of today ("Read the copy", above).

3. Lock it, with the `etag` that step 1 gave:

   ```bash
   az storage container immutability-policy lock -g $GROUP --account-name $AUDIT --container-name audit --if-match '<etag>'
   ```

4. Repeat step 1, which must now say `Locked`, and step 2.

After the lock, open an issue before the next deployment of `infra/regulated.bicep`. That file sets the policy each time, and it has not been tried whether Azure takes that for a locked one.

## When Microsoft is busy

Microsoft takes only a few requests at once for one mailbox, and answers any more with 429, "too many requests". So the connector has at most 3 under way at once for each mailbox, over all chats and tools together, and the others wait for their turn. Files in OneDrive and SharePoint have another limit and do not wait for that turn. This is the same on every copy.

- **"Microsoft was busy and did not answer in time. Nothing was done. Try again in a minute."** This is no fault of yours and nothing is broken. Wait a minute and ask Claude again. What only reads, and the move of an email, was tried once more if Microsoft asked for a wait that fits in the 20 seconds that one call waits at most. Nothing else was tried again.
- **Filing that ended in the middle** says how many were moved, and "Microsoft was busy". Ask Claude to file the rest.
- **What sends, saves or changes anything is never tried a second time,** so that nothing goes twice. The one exception is the move of an email. If Microsoft was busy for one of those, the answer says that nothing was done, or how far it came; where the connector cannot be sure, it says where to look first.
- **It keeps coming back?** The app's log then has lines that end in `Microsoft Graph answered 429`. They hold no name, address or subject. If they come all day although nobody files much, another program may be using the same mailbox: open an issue.

## Export the audit log

Every tool call leaves one row: time, person, the person's Microsoft account ID, account name, tool, item IDs, outcome, whether a confirm code was used and how the action was approved. It never holds subjects, bodies, file names or contents. The rows are small files in the `state` share, in a folder for each UTC day. The regulated copy has a second one that can be locked: see "The locked copy of the audit log".

1. Download them into a new folder. For one month, use a pattern such as `audit/2027-01-*`.

   ```bash
   mkdir export && cd export
   az storage file download-batch --account-name $STORAGE --source state --destination . --pattern 'audit/*' \
     --account-key "$(az storage account keys list -g $GROUP -n $STORAGE --query '[0].value' -o tsv)" --output none
   ```

   Keep the pattern: without it you also download the account records.

2. Put them in one file, oldest first, that Excel can open:

   ```bash
   node -e '
   const { readdirSync, readFileSync, writeFileSync } = require("node:fs");
   const columns = ["time", "user", "alias", "fromAlias", "tool", "itemIds", "outcome", "confirmCodeUsed", "approval", "microsoftAccount"];
   const cell = (value) => JSON.stringify(String(value ?? "")).replaceAll("\\\"", "\"\"");
   const rows = readdirSync("audit", { recursive: true }).filter((name) => name.endsWith(".json")).sort()
     .map((name) => JSON.parse(readFileSync("audit/" + name, "utf8")));
   const lines = [columns, ...rows.map((row) => columns.map((key) => row[key]))].map((row) => row.map(cell).join(","));
   writeFileSync("audit.csv", lines.join("\n") + "\n");
   console.log(rows.length + " rows");
   '
   ```

3. Download `audit.csv` (Manage files, Download), then delete the `export` folder from Cloud Shell.

How to read it:

- `user` is the connector's own ID for the person, not a name. The files in the share's `accounts` folder link the ID to a sign-in name, but only while that person has an account linked.
- `microsoftAccount` ties the row to a person: `<tenant ID>.<object ID>`. It is the person's work account, also in a row about another account, and the object ID is then the one of the user in Entra ID. Where there is no work account it is the first one linked, and the ID of a personal account is not in the firm's directory. It is empty where nothing was linked any more, and in rows from before it was added.
- `approval` says how the person approved: `code`, `box`, `page`, `card` or `none`. Rows from before the approval box do not have it.
- `asked` means the box, the link to a page or a card was given to Claude to show. The answer is in a row of its own: `declined`, `not-answered`, `saved-as-draft`, or what came of the yes. On the approval page such a row comes when you press. One that is left alone there has its `asked` row alone.
- `withdrawn` is a row of `cec_approval_status`: Claude called off an approval that was waiting on the page. Nothing was sent or saved. A `done` row of that tool means that Claude asked how it went, never that something was sent. `refused-code` is also an answer that was too late, used before or not for that exact action.
- On the approval card, each time it is drawn has a row `cec_card_show`, and each press a row `cec_card_press`: `done` with `card` for Send, `saved-as-draft` for Save as draft, `declined` for Discard, and `refused-code` for a press that did nothing because the card was used, replaced or expired or no longer right, or because Claude's app drew an earlier version of the card. That last one can be on a row of `cec_card_show` too.
- Send on the full page has a row of its own, with `page`. When Claude then asks how it went, that call has a row too, with the same outcome, but with `none` and no IDs. To count what was sent, take the `done` rows whose `approval` is not `none`. A `done` row of `cec_draft_mail` is a draft that was saved, never something sent.
- `failed` means the call did not finish or could not be recorded. A change may have been partly made.
- `refused-files-only` means that the account is for OneDrive files only and the tool is for something else. Nothing was done. See "The personal account", above.
- `refused-input` means the tool does not take what Claude gave it, such as a malformed address. Nothing was done, and the row does not say what was given.
- For a sent email, `done` means that Microsoft accepted it, not that it was delivered. `itemIds` holds the message's ID, which stays the same when it moves from Drafts to Sent Items.
- For a reply or a forward, `itemIds` holds the ID of the message that was answered, and after it that of the new one once Microsoft has made it.
- For an email with a sharing link, `itemIds` starts with the ID of each file that went as a link, before anything is changed about it. So a `failed` row with a file's ID alone can mean that a link was made. The link itself and the people are not recorded.
- For an invite, `done` means that Microsoft saved the event, not that the invitations were delivered. `itemIds` holds the event's ID.
- For a Teams chat message, `done` means that Microsoft accepted it, not that it was read. `itemIds` holds the message's ID alone: neither the chat nor the people are recorded.
- For the tools that read Teams, `itemIds` holds the IDs of the messages that were given, and never that of a chat or channel. The row of a list of chats, teams, channels or plans has none. For contacts and tasks it holds their IDs, and never the search words, a name or a title.
- For a channel post, `done` means that Microsoft accepted it, not that it was read. `itemIds` holds the IDs of the team, the channel and the message, in that order. The row of a preview already holds the first two.
- `fromAlias` is filled in only where files come from another account, which is only read. `alias` is always the account that is changed.
- For the file tools, `itemIds` holds the IDs of the files and of the folder. A file that is saved or opened has two rows: one for the call that gave the address or began the job, and one for what became of it. For a copy that Microsoft makes, `done` means that Microsoft accepted it, not that it is finished. For a link that was ended, `itemIds` holds the file's ID: which link it was is not recorded.
- For a search, `itemIds` holds the IDs of the messages it listed, and for a message or a conversation that was opened, the ID of each message in it, also when Claude was given one part of the text. The search words, the sender, the dates and the folder are not recorded. `approval` is `none`, as reading needs no yes.
- For a search or an opened message, `failed` means that Microsoft did not give it, and `refused-input` can also mean that there is no such message, folder or part. Neither row says what was asked for.
- An empty `alias` or `tool` means Claude named one that does not exist, or the tool takes no account.

Rows older than 5 years are removed by the app itself, a day at a time. The period is `auditRetentionYears`, which can be added to `params.json`. Lowering it deletes older rows for good on the next tool call.
