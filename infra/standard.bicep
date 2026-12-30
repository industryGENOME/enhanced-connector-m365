// The standard copy of Enhanced Connector for Microsoft 365: everything it needs, in the one resource group it is deployed to.
// docs/runbook.md says how to deploy it. Nothing here may point to another subscription or
// tenant.

@description('Azure region. The resource group\'s own unless given.')
param location string = resourceGroup().location

@description('Set to false for the first deployment only: the app cannot start until the vault holds a signing key.')
param deployApp bool = true

@description('Address of the container image to run, with its tag or digest.')
param containerImage string

@description('GitHub user name the pull token belongs to.')
@minLength(1)
param registryUsername string

@description('GitHub token that can only read packages. Give it at every deployment, as docs/runbook.md shows. Never write it in a file.')
@secure()
@minLength(1)
param registryToken string

@description('Application ID of the work registration.')
param workClientId string

@description('Application ID of the personal-accounts registration. Empty, with personalObjectId empty as well, means a copy without a personal account.')
param personalClientId string = ''

@description('Object ID of the one personal Microsoft account that may be linked. Empty where there is none.')
param personalObjectId string = ''

@description('Who is mailed when the month\'s cost reaches 50, 80 and 100 percent of the budget.')
@minLength(1)
param budgetAlertEmails string[]

@description('First day of the month of the first deployment, as yyyy-mm-01. Keep the same value afterwards.')
param budgetStartDate string

@description('How many years audit rows are kept.')
@minValue(1)
param auditRetentionYears int = 5

@description('Whether this copy may send email. Off unless set to true.')
param sendEnabled bool = false

@description('Whether this copy may create calendar events and so send invites. Off unless set to true.')
param invitesEnabled bool = false

@description('Whether this copy may send Teams messages. Off unless set to true.')
param teamsEnabled bool = false

@description('Whether this copy may search and read mail. Off unless set to true.')
param mailReadEnabled bool = false

@description('Whether the person approves each send in the connector\'s own box instead of with a one-time code. Off unless set to true.')
param approvalBoxEnabled bool = false

@description('Whether a file that is too large for an email may go as a sharing link, for viewing only and for its recipients alone. Off unless set to true.')
param sharingLinksEnabled bool = false

@description('Whether the person approves on a card in the chat, where Claude can show one. It needs approvalBoxEnabled. Off unless set to true.')
param approvalCardEnabled bool = false

@description('Whether every client is taken as able to show the approval card, for when Claude shows cards but does not say so. Off unless set to true.')
param approvalCardAssumed bool = false

@description('Whether this copy has the file tools and the Sign out button. It needs approvalCardEnabled. Off unless set to true.')
param filesEnabled bool = false

@description('Whether this copy has the calendar tools. It needs approvalCardEnabled. Off unless set to true.')
param calendarEnabled bool = false

@description('Whether this copy may cancel a meeting. It needs calendarEnabled. Off unless set to true.')
param cancelEnabled bool = false

@description('Whether this copy has the tools for mail folders and out-of-office. It needs approvalCardEnabled. Off unless set to true.')
param mailboxEnabled bool = false

@description('Whether this copy may read Teams. Sending there is teamsEnabled. Off unless set to true.')
param teamsReadEnabled bool = false

@description('Whether this copy has the contact tools. It needs approvalCardEnabled. Off unless set to true.')
param contactsEnabled bool = false

@description('Whether this copy has the task tools. It needs approvalCardEnabled. Off unless set to true.')
param tasksEnabled bool = false

@description('The name this copy shows in Claude, in one line of plain text. Empty means "Enhanced Connector for Microsoft 365".')
@maxLength(80)
param connectorTitle string = ''

@description('Which accounts this copy serves and which it does not, in one line of plain text for Claude. Empty means a line made from the copy\'s own aliases.')
@maxLength(400)
param connectorScope string = ''

var appName = 'cec-connector'
var stateDir = '/state'
var signingKeyName = 'signing-key'
// Storage and vault names must be unique across all of Azure.
var suffix = uniqueString(resourceGroup().id)

// Key Vault Secrets Officer, built in: the app sets, deletes and purges secrets as well as reading them.
var secretsOfficer = subscriptionResourceId('Microsoft.Authorization/roleDefinitions', 'b86a8fe4-44ce-4948-aee5-eccb2c155cd7')

/** The app's own identity. It opens the vault and stands in for a client secret at Microsoft. */
resource identity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: '${appName}-identity'
  location: location
}

resource logs 'Microsoft.OperationalInsights/workspaces@2023-09-01' = {
  name: '${appName}-logs'
  location: location
  properties: {
    sku: { name: 'PerGB2018' }
    // The app's console output only. The audit log is in the state share.
    retentionInDays: 30
  }
}

resource vault 'Microsoft.KeyVault/vaults@2023-07-01' = {
  name: 'cec-vault-${suffix}'
  location: location
  properties: {
    tenantId: subscription().tenantId
    sku: { family: 'A', name: 'standard' }
    enableRbacAuthorization: true
    enableSoftDelete: true
    softDeleteRetentionInDays: 7
    // Purge protection is left out on purpose: with it, unlinking could not delete a stored sign-in for good.
  }
}

resource vaultAccess 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  name: guid(vault.id, identity.id, secretsOfficer)
  scope: vault
  properties: {
    roleDefinitionId: secretsOfficer
    principalId: identity.properties.principalId
    principalType: 'ServicePrincipal'
  }
}

resource storage 'Microsoft.Storage/storageAccounts@2023-05-01' = {
  name: 'cec${suffix}'
  location: location
  kind: 'StorageV2'
  sku: { name: 'Standard_LRS' }
  properties: {
    minimumTlsVersion: 'TLS1_2'
    supportsHttpsTrafficOnly: true
    allowBlobPublicAccess: false
    // Container Apps can mount a file share with the account key only.
    allowSharedKeyAccess: true
  }
}

resource fileService 'Microsoft.Storage/storageAccounts/fileServices@2023-05-01' = {
  parent: storage
  name: 'default'
  properties: {
    // For a share deleted by mistake. It does not bring back single files.
    shareDeleteRetentionPolicy: { enabled: true, days: 7 }
  }
}

/** Refresh-token records, account records, confirm codes and the audit log. Never a token. */
resource stateShare 'Microsoft.Storage/storageAccounts/fileServices/shares@2023-05-01' = {
  parent: fileService
  name: 'state'
  properties: { shareQuota: 5 }
}

resource environment 'Microsoft.App/managedEnvironments@2024-03-01' = {
  name: '${appName}-env'
  location: location
  properties: {
    appLogsConfiguration: {
      destination: 'log-analytics'
      logAnalyticsConfiguration: {
        customerId: logs.properties.customerId
        sharedKey: logs.listKeys().primarySharedKey
      }
    }
    workloadProfiles: [{ name: 'Consumption', workloadProfileType: 'Consumption' }]
  }
}

resource stateMount 'Microsoft.App/managedEnvironments/storages@2024-03-01' = {
  parent: environment
  name: 'state'
  properties: {
    azureFile: {
      accountName: storage.name
      accountKey: storage.listKeys().keys[0].value
      shareName: stateShare.name
      accessMode: 'ReadWrite'
    }
  }
}

var origin = 'https://${appName}.${environment.properties.defaultDomain}'

resource app 'Microsoft.App/containerApps@2024-03-01' = if (deployApp) {
  name: appName
  location: location
  identity: {
    type: 'UserAssigned'
    userAssignedIdentities: { '${identity.id}': {} }
  }
  properties: {
    environmentId: environment.id
    workloadProfileName: 'Consumption'
    configuration: {
      activeRevisionsMode: 'Single'
      ingress: { external: true, targetPort: 8080, allowInsecure: false }
      secrets: [{ name: 'registry-token', value: registryToken }]
      registries: [{ server: 'ghcr.io', username: registryUsername, passwordSecretRef: 'registry-token' }]
    }
    template: {
      containers: [
        {
          name: 'connector'
          image: containerImage
          resources: { cpu: json('0.25'), memory: '0.5Gi' }
          env: concat([
            { name: 'CEC_ORIGIN', value: origin }
            // A managed identity can stand in for a registration of its own tenant only, so the work tenant is
            // always the one this is deployed in.
            { name: 'CEC_WORK_TENANT_ID', value: subscription().tenantId }
            { name: 'CEC_WORK_CLIENT_ID', value: workClientId }
            { name: 'CEC_MANAGED_IDENTITY_CLIENT_ID', value: identity.properties.clientId }
            { name: 'CEC_KEY_VAULT_URL', value: vault.properties.vaultUri }
            { name: 'CEC_SIGNING_KEY_NAME', value: signingKeyName }
            { name: 'CEC_STATE_DIR', value: stateDir }
            { name: 'CEC_AUDIT_RETENTION_YEARS', value: string(auditRetentionYears) }
            // Not string(sendEnabled): that gives True or False, and the app takes the lower-case words only.
            { name: 'CEC_SEND_ENABLED', value: sendEnabled ? 'true' : 'false' }
            { name: 'CEC_INVITES_ENABLED', value: invitesEnabled ? 'true' : 'false' }
            { name: 'CEC_TEAMS_ENABLED', value: teamsEnabled ? 'true' : 'false' }
            { name: 'CEC_MAIL_READ_ENABLED', value: mailReadEnabled ? 'true' : 'false' }
            { name: 'CEC_APPROVAL_BOX_ENABLED', value: approvalBoxEnabled ? 'true' : 'false' }
            { name: 'CEC_SHARING_LINKS_ENABLED', value: sharingLinksEnabled ? 'true' : 'false' }
            { name: 'CEC_APPROVAL_CARD_ENABLED', value: approvalCardEnabled ? 'true' : 'false' }
            { name: 'CEC_APPROVAL_CARD_ASSUMED', value: approvalCardAssumed ? 'true' : 'false' }
            { name: 'CEC_FILES_ENABLED', value: filesEnabled ? 'true' : 'false' }
            { name: 'CEC_CALENDAR_ENABLED', value: calendarEnabled ? 'true' : 'false' }
            { name: 'CEC_CANCEL_ENABLED', value: cancelEnabled ? 'true' : 'false' }
            { name: 'CEC_MAILBOX_ENABLED', value: mailboxEnabled ? 'true' : 'false' }
            { name: 'CEC_TEAMS_READ_ENABLED', value: teamsReadEnabled ? 'true' : 'false' }
            { name: 'CEC_CONTACTS_ENABLED', value: contactsEnabled ? 'true' : 'false' }
            { name: 'CEC_TASKS_ENABLED', value: tasksEnabled ? 'true' : 'false' }
          ], empty(personalClientId) && empty(personalObjectId) ? [] : [
            // Both or neither: the app stops on one alone.
            { name: 'CEC_PERSONAL_CLIENT_ID', value: personalClientId }
            { name: 'CEC_PERSONAL_OBJECT_ID', value: personalObjectId }
          ], empty(connectorTitle) ? [] : [
            // Left out when empty: the app stops on an empty one.
            { name: 'CEC_CONNECTOR_TITLE', value: connectorTitle }
          ], empty(connectorScope) ? [] : [
            { name: 'CEC_CONNECTOR_SCOPE', value: connectorScope }
          ])
          volumeMounts: [{ volumeName: 'state', mountPath: stateDir }]
          probes: [
            // The app answers only once it has read its key from the vault: it gets about 50 seconds for that.
            { type: 'Startup', httpGet: { path: '/health', port: 8080, scheme: 'HTTP' }, periodSeconds: 5, timeoutSeconds: 3, failureThreshold: 10 }
            { type: 'Readiness', httpGet: { path: '/health', port: 8080, scheme: 'HTTP' }, periodSeconds: 10, timeoutSeconds: 3, failureThreshold: 3 }
            { type: 'Liveness', httpGet: { path: '/health', port: 8080, scheme: 'HTTP' }, periodSeconds: 30, timeoutSeconds: 5, failureThreshold: 3 }
          ]
        }
      ]
      volumes: [{ name: 'state', storageType: 'AzureFile', storageName: stateMount.name }]
      // Always on. Never more than one: the records in the state folder are safe with a single
      // writer only.
      scale: { minReplicas: 1, maxReplicas: 1 }
    }
  }
  dependsOn: [vaultAccess]
}

/** Counts this resource group, which is the whole copy. In the subscription's billing currency. */
resource budget 'Microsoft.Consumption/budgets@2023-11-01' = {
  name: '${appName}-monthly'
  properties: {
    category: 'Cost'
    amount: 20
    timeGrain: 'Monthly'
    timePeriod: { startDate: budgetStartDate }
    notifications: {
      half: {
        enabled: true
        operator: 'GreaterThanOrEqualTo'
        threshold: 50
        thresholdType: 'Actual'
        contactEmails: budgetAlertEmails
      }
      most: {
        enabled: true
        operator: 'GreaterThanOrEqualTo'
        threshold: 80
        thresholdType: 'Actual'
        contactEmails: budgetAlertEmails
      }
      reached: {
        enabled: true
        operator: 'GreaterThanOrEqualTo'
        threshold: 100
        thresholdType: 'Actual'
        contactEmails: budgetAlertEmails
      }
    }
  }
}

output mcpAddress string = '${origin}/mcp'
output accountsPage string = '${origin}/accounts'
output microsoftRedirectAddress string = '${origin}/microsoft/callback'
output identityName string = identity.name
output vaultName string = vault.name
output storageAccountName string = storage.name
