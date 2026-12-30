# Set up your own copy

This guide starts from nothing. At the end you have a copy of the connector that runs in your own Azure subscription, signs in to your own Microsoft 365, and is connected to Claude.

**Why there is so much to set up.** Nobody runs this connector for you. Microsoft lets a program into a mailbox only when the company it belongs to has registered that program and approved what it may do. The connector also needs a place to run. So there are three parts:

| Part | What it is | Who can do it |
|---|---|---|
| Microsoft Entra | A registration that says which permissions the connector asks for and who may sign in | Somebody who may register apps, and an administrator who approves the permissions |
| Azure | The place where the connector runs and keeps the sign-ins | An **Owner** of an Azure subscription |
| Claude | The connector's address, added as a custom connector | You, or an owner of your Claude Team or Enterprise plan |

At a small company one person may be all three. At a larger one, show this page to IT first: without the administrator's approval in step 3 nothing works.

## What has been tried, and what has not

- The author uses this connector every day. It was set up with an earlier version of these files, in which some names were different.
- **Nobody outside has followed this guide from start to finish yet.** The commands were checked against the Azure command line and Microsoft's documentation, not run in a new, empty tenant. If a step fails or is unclear, please open an issue, without IDs, addresses or tokens from your company.
- Microsoft and GitHub change their screens. A button may have another name than here.
- This guide is for the **standard** setup. The other one, `infra/regulated.bicep`, is a draft that expects some Azure resources to exist already: read its first lines and the runbook before you consider it.

## What you need

- **Microsoft 365 for work or school**, with a mailbox. A personal Outlook.com mailbox is not enough: a personal account can be added for its OneDrive files only.
- **An Azure subscription in the same Microsoft Entra tenant** as that Microsoft 365. This is a must: the connector proves who it is with an identity in Azure, and Microsoft accepts one only [from the registration's own tenant](https://learn.microsoft.com/entra/workload-id/workload-identity-federation-config-app-trust-managed-identity). You need the role Owner, because the setup gives the connector access to its own vault.
- **An administrator** of the tenant who can approve the permissions: a Cloud Application Administrator, Application Administrator, Privileged Role Administrator or Global Administrator.
- **A GitHub account**, to build the program's container image. It is free.
- **A Claude plan with custom connectors.** [Claude's help page](https://support.claude.com/en/articles/11175166) says which plans have them. On a Team or Enterprise plan an owner adds the connector for everyone.

**Cost.** Azure bills you for it. The app is small but always on, and the setup file adds an alert at 20 a month in your billing currency. That it stays below is an estimate, not a promise: check with the [Azure pricing calculator](https://azure.microsoft.com/pricing/calculator/). The alert only sends mail. It does not stop anything.

**Time.** Plan half a day the first time, plus the wait for whoever has to approve.

## 1. Make your own copy of the code and build the image

1. On GitHub, press **Fork** on this repository. Your copy is public, as this one is. That is fine as long as you never put your own values in it: they go in a file that you keep elsewhere (step 4).
2. In your copy, open **Actions**. GitHub switches workflows off in a new fork, so press the button that enables them.
3. Choose **Build the image**, then **Run workflow**. It takes a few minutes.
4. Open the finished run. Its summary shows the **Image**, such as `ghcr.io/your-name/enhanced-connector-m365:0123456789ab`. Note it down.
5. Make the token with which Azure fetches the image. In GitHub open Settings, Developer settings, Personal access tokens, **Tokens (classic)**. Make one with the scope `read:packages` and no other, and an expiry of 90 days. Keep it in a password manager, and put a reminder in your calendar 2 weeks before it ends: the [runbook](runbook.md#the-pull-token) says how to replace it.

## 2. Open Azure Cloud Shell

All commands below run in [Azure Cloud Shell](https://shell.azure.com), in the browser. Choose **Bash**. Sign in with the work account that is Owner of the subscription.

```bash
az account set --subscription "<name of your subscription>"
az account show --query "{subscription:name, tenant:tenantId}" -o table
```

Check that this is the tenant of your Microsoft 365. Then get the code, and set the names that later commands use:

```bash
git clone https://github.com/<your GitHub name>/enhanced-connector-m365
cd enhanced-connector-m365/infra
GROUP=rg-m365-connector
```

Cloud Shell forgets such names when it closes, and it may forget files too. If you come back later, run `az account set`, `cd` and `GROUP=` again, and fetch the code again if it is gone.

In a subscription that has not been used for this before, switch on the Azure services that the connector needs:

```bash
for SERVICE in Microsoft.App Microsoft.OperationalInsights Microsoft.KeyVault Microsoft.Storage Microsoft.ManagedIdentity Microsoft.Consumption; do
  az provider register --namespace $SERVICE --wait
done
```

## 3. Register the connector with Microsoft

### Make the registration

`work-permissions.json` in the `infra` folder holds the permissions listed below. These commands make a registration for your own tenant only, without a client secret, that lets in nobody whom you have not named:

```bash
WORK_CLIENT_ID=$(az ad app create --display-name "Enhanced Connector for Microsoft 365" \
  --sign-in-audience AzureADMyOrg \
  --required-resource-accesses @work-permissions.json --query appId -o tsv)
az ad sp create --id $WORK_CLIENT_ID --output none
az ad sp update --id $WORK_CLIENT_ID --set appRoleAssignmentRequired=true
echo $WORK_CLIENT_ID
```

Note down the ID that the last line shows. It is not a secret. If the first command says that you have insufficient privileges, your company does not let you register apps: ask the administrator to do step 3.

**The same by hand:** in the [Microsoft Entra admin center](https://entra.microsoft.com) open App registrations, **New registration**, and choose accounts in this organizational directory only. Under **API permissions** add each permission below as Microsoft Graph, **Delegated**. Then open the app under **Enterprise apps**, **Properties**, and set **Assignment required** to **Yes**.

### Name the people who may use it

In the Entra admin center open **Enterprise apps**, the connector, **Users and groups**, **Add user/group**. Add yourself and whoever else may use this copy. Everyone signs in as themselves and reaches only their own mailbox and what they can already open. Whoever is not on this list is refused by Microsoft.

### Have an administrator approve the permissions

In the Entra admin center, the administrator opens **App registrations**, **All applications**, the connector, **API permissions**, checks the list and presses **Grant admin consent**.

Do not skip this. At Microsoft's current default setting, people [cannot approve access to their own mail, calendar, chats, contacts, tasks and files themselves](https://learn.microsoft.com/entra/identity/enterprise-apps/manage-app-consent-policies), and two of the permissions always need an administrator. Without the approval the sign-in ends on a page that says "Need admin approval".

What the administrator should know:

- All of them are **delegated** permissions: the connector acts only as the person who signed in, and never on a mailbox that this person cannot open. It asks for no application permission, which would reach every mailbox.
- The approval is given for the whole company, but **Assignment required** still keeps out everybody who is not named above.
- The connector asks for all of them at each sign-in, also for functions that you leave switched off. If one is missing here, the sign-in fails. What it really does is decided by its own switches, in step 6.

| Permission | What it is for | Always needs an administrator |
|---|---|---|
| `openid`, `profile`, `email`, `offline_access` | Signing in, and staying signed in | |
| `User.Read` | Your own name and address | |
| `User.ReadBasic.All` | Finding colleagues by name | |
| `Mail.ReadWrite` | Searching, reading, drafting and filing your mail | |
| `Mail.Send` | Sending as you | |
| `MailboxSettings.ReadWrite` | Time zone and out-of-office reply | |
| `Contacts.ReadWrite` | Your contacts | |
| `Calendars.ReadWrite` | Your calendar and invitations | |
| `Calendars.Read.Shared` | Finding times when others are free | |
| `Files.ReadWrite.All` | Files that you can open in OneDrive and SharePoint | |
| `Sites.Read.All` | Finding SharePoint sites | |
| `Tasks.ReadWrite`, `Tasks.ReadWrite.Shared` | To Do and Planner | |
| `GroupMember.Read.All` | Seeing who is in a group | Yes |
| `Team.ReadBasic.All`, `Channel.ReadBasic.All` | Listing your teams and channels | |
| `ChannelMessage.Read.All` | Reading posts in channels that you can open | Yes |
| `ChannelMessage.Send` | Posting in a channel | |
| `Chat.ReadWrite`, `Chat.Create` | Reading your chats and writing in them | |

To add the OneDrive of a personal Microsoft account as well, do the [last part of this guide](#optional-the-onedrive-of-a-personal-account) when everything else works.

## 4. Create the Azure resources

1. Next to `standard.bicep`, make a file `params.json` with your values. In Cloud Shell, `code params.json` opens an editor. It holds no secret, but keep it out of the repository, and **keep a copy on your own computer**: every later change needs the same file.

   ```json
   {
     "$schema": "https://schema.management.azure.com/schemas/2019-04-01/deploymentParameters.json#",
     "contentVersion": "1.0.0.0",
     "parameters": {
       "containerImage": { "value": "<the image from step 1>" },
       "registryUsername": { "value": "<your GitHub name>" },
       "workClientId": { "value": "<the ID from step 3>" },
       "budgetAlertEmails": { "value": ["<who gets the cost alert>"] },
       "budgetStartDate": { "value": "<first day of this month, yyyy-mm-01>" }
     }
   }
   ```

2. Give the GitHub token for this session. Type this line on its own, press Enter, paste the token and press Enter again. Nothing shows while you paste. Never type the token in a command or put it in `params.json`.

   ```bash
   read -rs REGISTRY_TOKEN
   ```

3. Make everything except the app. The app comes later, because it cannot start until the vault holds its signing key. Choose a [region](https://azure.microsoft.com/explore/global-infrastructure/products-by-region/) near you that has Azure Container Apps, such as `eastus2` or `westeurope`. The second command only shows what would be made.

   ```bash
   az group create --name $GROUP --location <region>
   az deployment group what-if -g $GROUP --template-file standard.bicep --parameters @params.json registryToken="$REGISTRY_TOKEN" deployApp=false
   az deployment group create -g $GROUP --name connector --template-file standard.bicep --parameters @params.json registryToken="$REGISTRY_TOKEN" deployApp=false --output none
   az deployment group show -g $GROUP --name connector --query properties.outputs
   ```

   Keep what the last one shows. `mcpAddress` is the address for Claude, and `accountsPage` is where you manage your account.

4. Tell the registration where people come back to after signing in, and that this Azure identity may speak for it. The second takes the place of a client secret.

   ```bash
   out() { az deployment group show -g $GROUP --name connector --query "properties.outputs.$1.value" -o tsv; }
   az ad app update --id $WORK_CLIENT_ID --web-redirect-uris "$(out microsoftRedirectAddress)"
   az ad app federated-credential create --id $WORK_CLIENT_ID --parameters "{
     \"name\": \"connector-identity\",
     \"issuer\": \"https://login.microsoftonline.com/$(az account show --query tenantId -o tsv)/v2.0\",
     \"subject\": \"$(az identity show -g $GROUP -n "$(out identityName)" --query principalId -o tsv)\",
     \"audiences\": [\"api://AzureADTokenExchange\"]
   }"
   ```

   If Cloud Shell was closed since step 3, first set `WORK_CLIENT_ID=<the ID from step 3>` again.

   **The same by hand:** in the registration, under **Authentication**, add a **Web** redirect address, the `microsoftRedirectAddress` output. Under **Certificates & secrets**, **Federated credentials**, add one for the scenario **Managed identity** and choose the identity in the `identityName` output.

5. <a id="signing-key"></a>Make the signing key. First give yourself access to the vault, and wait a few minutes for it to take effect:

   ```bash
   VAULT=$(out vaultName)
   az role assignment create --role "Key Vault Secrets Officer" \
     --assignee "$(az ad signed-in-user show --query id -o tsv)" \
     --scope "$(az keyvault show -n $VAULT --query id -o tsv)"
   ```

   Then store the key. It goes straight into the vault and is not shown. If the command says Forbidden, wait and run it again.

   ```bash
   node -e 'const { privateKey } = require("node:crypto").generateKeyPairSync("ec", { namedCurve: "P-256" }); process.stdout.write(JSON.stringify(privateKey.export({ format: "jwk" })))' \
     | az keyvault secret set --vault-name $VAULT --name signing-key --file /dev/stdin --output none
   ```

6. Start the app:

   ```bash
   az deployment group create -g $GROUP --name connector --template-file standard.bicep --parameters @params.json registryToken="$REGISTRY_TOKEN" --output none
   unset REGISTRY_TOKEN
   ```

7. Take your access to the vault away again. While you have it, you can read every stored Microsoft sign-in.

   ```bash
   az role assignment delete --role "Key Vault Secrets Officer" \
     --assignee "$(az ad signed-in-user show --query id -o tsv)" \
     --scope "$(az keyvault show -n $VAULT --query id -o tsv)"
   ```

8. Check that it answers:

   ```bash
   curl -i --max-time 60 "$(out mcpAddress)"
   ```

   The answer must be `401`, with a `www-authenticate` line that contains `resource_metadata`. That is right: nobody has signed in yet.

## 5. Connect Claude and link your account

1. In Claude, open **Settings**, then **Connectors** (some versions call it Plugins), and add a **custom connector**. On a Team or Enterprise plan an owner does this in **Organization settings**, **Connectors**. Give it the name **Enhanced Connector for Microsoft 365** and the `mcpAddress`, which ends in `/mcp`. Leave the client ID and secret empty.
2. Press **Connect**. Choose **Work account** and sign in with an account that you named in step 3. The browser then goes back to Claude.
3. In a new chat, ask: "Which accounts does the Enhanced Connector have?" Claude should answer with your address and the name `work`.

That is all the connector does at first. It starts **read-only and with every function switched off**.

## 6. Switch on what you want

Add lines to `params.json`, under `parameters`. Leave out what you don't want. This is the whole set with the approval card, where nothing goes to another person until you press **Send**:

```json
    "approvalBoxEnabled": { "value": true },
    "approvalCardEnabled": { "value": true },
    "mailReadEnabled": { "value": true },
    "sendEnabled": { "value": true },
    "invitesEnabled": { "value": true },
    "calendarEnabled": { "value": true },
    "cancelEnabled": { "value": true },
    "mailboxEnabled": { "value": true },
    "teamsReadEnabled": { "value": true },
    "teamsEnabled": { "value": true },
    "contactsEnabled": { "value": true },
    "tasksEnabled": { "value": true },
    "filesEnabled": { "value": true }
```

A good order is `mailReadEnabled` alone first, and the rest when that works. The two approval lines belong together, and most of the others need them. The [runbook](runbook.md#searching-and-reading-mail) says what each one does, what to know before you switch it on, and how to try it.

Then deploy again: give the token as in step 4.2, and run the command of step 4.6. After that:

- **Start a new chat in Claude**, so that it sees the new tools. If they are missing, disconnect the connector and connect it again.
- **Allow changes:** open the `accountsPage` address and switch **Read-only** off for your account. Only you can do that, not Claude.
- **Try it on yourself first:** ask Claude to send a test email to your own address, and check the card before you press **Send**.

For the people who will use it, there is a ready-made [user guide](user-guide.html). For everything after the first day, such as a new version, a new token, or switching it off, see the [runbook](runbook.md).

## If something goes wrong

| What you see | What it usually is |
|---|---|
| "Need admin approval" at Microsoft | The administrator's approval in step 3 is missing, or a permission was added after it. Approve again |
| "AADSTS50105", or that you are not assigned to a role | You are not under **Users and groups** in step 3 |
| "AADSTS50011", or that the redirect address does not match | The address in step 4.4 is missing or differs. It ends in `/microsoft/callback` |
| "Sign-in didn't finish" on the connector's own page | Often the federated credential in step 4.4: wrong identity or tenant. It can also take some minutes to work after you make it |
| Microsoft refuses the sign-in because of a policy | A Conditional Access rule of your company. Ask IT |
| The app does not start | In the Azure portal open the container app, then **Log stream**. The log names a setting that is missing or wrong. If the image could not be fetched, the token has ended, or `registryUsername` or `containerImage` is wrong |
| A deployment fails on the budget | `budgetStartDate` must be the first day of the current month at the first deployment. Some kinds of subscription do not allow budgets |

To remove everything, delete the resource group and the registration. That also deletes the audit log, for good: see [What must not be deleted](runbook.md#what-must-not-be-deleted).

## Optional: the OneDrive of a personal account

One personal Microsoft account can be linked under the name `personal`, for the files in its OneDrive only: no mail, no calendar. Without this part the copy simply has no such account.

1. In the Entra admin center, in the same tenant, make a second registration: **New registration**, for **Personal Microsoft accounts only**. Under **Authentication** add the same **Web** redirect address as in step 4.4, and under **Certificates & secrets** the same federated credential. Do not make a client secret. At the sign-in it asks for `openid`, `profile`, `email`, `offline_access`, `User.Read` and `Files.ReadWrite`, which the person approves for themselves.
2. Find the object ID of the personal account, as below.
3. Add both to `params.json`, and deploy again as in step 6. One without the other stops the app.

   ```json
    "personalClientId": { "value": "<application ID of the second registration>" },
    "personalObjectId": { "value": "<object ID of the personal account>" }
   ```

4. Open the `accountsPage` address, press **Link another account** and choose the personal one. The connector refuses every other personal account.

**Find the object ID.** The connector never shows it, so read it once from a real sign-in:

1. In the second registration, under Authentication, add the Web redirect address `https://localhost` and tick **ID tokens**. Nothing answers at that address, so the token stays in your browser.
2. In a private browser window, open this address with the registration's application ID filled in, and sign in with the personal account. It must ask for the scope `openid profile`, as here, or the token holds no object ID.

   ```text
   https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize?client_id=<application ID>&response_type=id_token&redirect_uri=https%3A%2F%2Flocalhost&scope=openid%20profile&nonce=once
   ```

3. The browser then says that it cannot open the page. That is expected. Copy the whole address from its address bar: it holds the token, so paste it nowhere but in the next step.
4. In Cloud Shell, type this line on its own, press Enter, paste the address and press Enter again. Nothing shows while you paste.

   ```bash
   read -rs SIGNED_IN
   ```

5. Show the object ID, and forget the address:

   ```bash
   node -e '
   const address = require("node:fs").readFileSync(0, "utf8");
   const claims = /[#&]id_token=[^.&]+\.([^.&]+)/.exec(address)?.[1];
   console.log(claims ? JSON.parse(Buffer.from(claims, "base64url")).oid : "No ID token in that address");
   ' <<< "$SIGNED_IN"
   unset SIGNED_IN
   ```

6. Close the private window, remove that redirect address and untick **ID tokens**.
