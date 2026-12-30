// The regulated copy of Enhanced Connector for Microsoft 365, deployed to its own resource group, rg-cec-regulated, in
// the regulated firm's subscription. Nothing here may point to a resource of another copy, or to another subscription
// or tenant.
//
// DRAFT: compiled offline, never deployed. Three things to know before it is:
// - It needs an image that knows CEC_COPY (src/settings.ts). Build it from this repository.
// - The identity, the vault and the storage account were made by hand and are only referred to here, with one
//   exception: in the storage account this file adds the state share and keeps deleted shares for 7 days,
//   replacing any other period set there. The account has key access off; it must be on before the app is
//   deployed, or the state folder cannot be mounted. The storage account of the locked copy of the audit log is
//   another one, which this file does make, and that one has key access off for good.
// - The vault has purge protection on, so a sign-in that is unlinked stays recoverable there for 90 days.
//
// The budget alert already exists (budget-cec-regulated-monthly), so there is none here.

@description('Azure region. The resource group\'s own unless given.')
param location string = resourceGroup().location

@description('Set to false for the first deployment only: the app cannot start until the registry holds its image and the vault holds a signing key.')
param deployApp bool = true

@description('Tag of the connector\'s image in this copy\'s own registry. Give each image its own tag.')
@minLength(1)
param imageTag string

@description('Application ID of the regulated registration.')
@minLength(1)
param regulatedClientId string

@description('The app\'s own identity, which already exists. It has its vault role already.')
param identityName string = 'id-cec-regulated'

@description('The key vault, which already exists.')
param vaultName string = 'kv-cec-regulated'

@description('The storage account, which already exists.')
param storageAccountName string = 'stcecregulated'

@description('The storage account to make for the locked copy of the audit log, and for nothing else. It must be unique across all of Azure.')
@minLength(3)
@maxLength(24)
param auditStorageAccountName string = 'stcecregulatedaudit'

@description('Name of the container registry to make. It must be unique across all of Azure.')
param registryName string = 'crcecregulated'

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

@description('Whether the person approves in the connector\'s own box, in place of the one-time code. Off unless set to true.')
param approvalBoxEnabled bool = false

@description('Whether the person approves on a card in the chat, once, in place of the two approvals. Off unless set to true. It needs approvalBoxEnabled.')
param approvalCardEnabled bool = false

@description('Whether this copy has the calendar tools. Off unless set to true. It needs approvalCardEnabled.')
param calendarEnabled bool = false

@description('Whether this copy may cancel a meeting. Off unless set to true. It needs calendarEnabled.')
param cancelEnabled bool = false

@description('Whether this copy has the tools for mail folders and out-of-office. Off unless set to true. It needs approvalCardEnabled.')
param mailboxEnabled bool = false

@description('Whether this copy may read Teams. Off unless set to true.')
param teamsReadEnabled bool = false

@description('Whether this copy has the contact tools. Off unless set to true. It needs approvalCardEnabled.')
param contactsEnabled bool = false

@description('Whether this copy has the task tools. Off unless set to true. It needs approvalCardEnabled.')
param tasksEnabled bool = false

@description('Whether this copy may find files and save new ones, and nothing else of the file tools. Off unless set to true. It needs approvalCardEnabled.')
param fileSavingEnabled bool = false

@description('The name this copy shows in Claude, in one line of plain text. Empty means "Enhanced Connector for Microsoft 365".')
@maxLength(80)
param connectorTitle string = ''

@description('Which accounts this copy serves and which it does not, in one line of plain text for Claude. Empty means a line made from the copy\'s own aliases.')
@maxLength(400)
param connectorScope string = ''

var appName = 'cec-regulated'
var imageRepository = 'enhanced-connector-m365'
var stateDir = '/state'
var signingKeyName = 'signing-key'

// AcrPull, built in: fetch images from the registry, nothing else.
var acrPull = subscriptionResourceId('Microsoft.Authorization/roleDefinitions', '7f951dda-4ed3-4680-a7ca-43fe172d538d')

resource identity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' existing = {
  name: identityName
}

resource vault 'Microsoft.KeyVault/vaults@2023-07-01' existing = {
  name: vaultName
}

resource storage 'Microsoft.Storage/storageAccounts@2023-05-01' existing = {
  name: storageAccountName
}

/** Holds the connector's image. No password: the app fetches it with its own identity. */
resource registry 'Microsoft.ContainerRegistry/registries@2023-07-01' = {
  name: registryName
  location: location
  sku: { name: 'Basic' }
  properties: { adminUserEnabled: false }
}

resource registryAccess 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  name: guid(registry.id, identity.id, acrPull)
  scope: registry
  properties: {
    roleDefinitionId: acrPull
    principalId: identity.properties.principalId
    principalType: 'ServicePrincipal'
  }
}

resource logs 'Microsoft.OperationalInsights/workspaces@2023-09-01' = {
  name: 'log-cec-regulated'
  location: location
  properties: {
    sku: { name: 'PerGB2018' }
    // The app's console output only. The audit log is in the state share, and its locked copy in an account of its own.
    retentionInDays: 30
    workspaceCapping: { dailyQuotaGb: json('0.1') }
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

/** The locked copy of the audit log. No key opens it: the app adds to it with its own identity. */
resource auditStorage 'Microsoft.Storage/storageAccounts@2023-05-01' = {
  name: auditStorageAccountName
  location: location
  kind: 'StorageV2'
  // Three copies, all in this one region.
  sku: { name: 'Standard_LRS' }
  properties: {
    allowSharedKeyAccess: false
    allowBlobPublicAccess: false
    minimumTlsVersion: 'TLS1_2'
    supportsHttpsTrafficOnly: true
  }
}

resource auditBlobs 'Microsoft.Storage/storageAccounts/blobServices@2023-05-01' = {
  parent: auditStorage
  name: 'default'
}

resource auditContainer 'Microsoft.Storage/storageAccounts/blobServices/containers@2023-05-01' = {
  parent: auditBlobs
  name: 'audit'
  properties: { publicAccess: 'None' }
}

/**
 * Nothing in the container can be changed or deleted for 5 years, and the files of the days can still grow. It is made
 * unlocked, so an administrator can still take it away. Nothing here locks it: the runbook has the steps, and they need
 * a go of their own, because a lock can never be undone.
 */
resource auditPolicy 'Microsoft.Storage/storageAccounts/blobServices/containers/immutabilityPolicies@2023-05-01' = {
  parent: auditContainer
  name: 'default'
  properties: {
    immutabilityPeriodSinceCreationInDays: 1827
    allowProtectedAppendWrites: true
  }
}

/** Adding, and nothing else: not writing over, not reading, not deleting. Azure has no built-in role like it. */
resource auditAdder 'Microsoft.Authorization/roleDefinitions@2022-04-01' = {
  name: guid(resourceGroup().id, 'audit-adder')
  properties: {
    roleName: 'CEC audit copy: add only (${appName})'
    description: 'Makes new files and adds to files in the locked copy of the audit log. It cannot write over, read or delete.'
    type: 'CustomRole'
    assignableScopes: [resourceGroup().id]
    permissions: [
      {
        actions: []
        notActions: []
        dataActions: ['Microsoft.Storage/storageAccounts/blobServices/containers/blobs/add/action']
        notDataActions: []
      }
    ]
  }
}

resource auditAccess 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  name: guid(auditContainer.id, identity.id, auditAdder.id)
  scope: auditContainer
  properties: {
    roleDefinitionId: auditAdder.id
    principalId: identity.properties.principalId
    principalType: 'ServicePrincipal'
  }
}

resource environment 'Microsoft.App/managedEnvironments@2024-03-01' = {
  name: 'cae-cec-regulated'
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
      registries: [{ server: registry.properties.loginServer, identity: identity.id }]
    }
    template: {
      containers: [
        {
          name: 'connector'
          // Always from this copy's own registry, never from another copy's image store.
          image: '${registry.properties.loginServer}/${imageRepository}:${imageTag}'
          resources: { cpu: json('0.25'), memory: '0.5Gi' }
          env: concat([
            { name: 'CEC_ORIGIN', value: origin }
            { name: 'CEC_COPY', value: 'regulated' }
            // A managed identity can stand in for a registration of its own tenant only, so the regulated tenant
            // is always the one this is deployed in.
            { name: 'CEC_REGULATED_TENANT_ID', value: subscription().tenantId }
            { name: 'CEC_REGULATED_CLIENT_ID', value: regulatedClientId }
            { name: 'CEC_MANAGED_IDENTITY_CLIENT_ID', value: identity.properties.clientId }
            { name: 'CEC_KEY_VAULT_URL', value: vault.properties.vaultUri }
            { name: 'CEC_SIGNING_KEY_NAME', value: signingKeyName }
            { name: 'CEC_STATE_DIR', value: stateDir }
            { name: 'CEC_AUDIT_RETENTION_YEARS', value: string(auditRetentionYears) }
            // Always, also with every switch off: the copy can then be tried before the card is on.
            { name: 'CEC_AUDIT_COPY_URL', value: '${auditStorage.properties.primaryEndpoints.blob}${auditContainer.name}' }
            // Not string(sendEnabled): that gives True or False, and the app takes the lower-case words only.
            { name: 'CEC_SEND_ENABLED', value: sendEnabled ? 'true' : 'false' }
            { name: 'CEC_INVITES_ENABLED', value: invitesEnabled ? 'true' : 'false' }
            { name: 'CEC_TEAMS_ENABLED', value: teamsEnabled ? 'true' : 'false' }
            { name: 'CEC_MAIL_READ_ENABLED', value: mailReadEnabled ? 'true' : 'false' }
            { name: 'CEC_APPROVAL_BOX_ENABLED', value: approvalBoxEnabled ? 'true' : 'false' }
            { name: 'CEC_APPROVAL_CARD_ENABLED', value: approvalCardEnabled ? 'true' : 'false' }
            { name: 'CEC_CALENDAR_ENABLED', value: calendarEnabled ? 'true' : 'false' }
            { name: 'CEC_CANCEL_ENABLED', value: cancelEnabled ? 'true' : 'false' }
            { name: 'CEC_MAILBOX_ENABLED', value: mailboxEnabled ? 'true' : 'false' }
            { name: 'CEC_TEAMS_READ_ENABLED', value: teamsReadEnabled ? 'true' : 'false' }
            { name: 'CEC_CONTACTS_ENABLED', value: contactsEnabled ? 'true' : 'false' }
            { name: 'CEC_TASKS_ENABLED', value: tasksEnabled ? 'true' : 'false' }
            { name: 'CEC_FILE_SAVING_ENABLED', value: fileSavingEnabled ? 'true' : 'false' }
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
      // Always on. Never more than one: the records in the state folder are safe with a single writer
      // only.
      scale: { minReplicas: 1, maxReplicas: 1 }
    }
  }
  // Without its role the app can add no line, and then no tool does anything.
  dependsOn: [registryAccess, auditAccess, auditPolicy]
}

output mcpAddress string = '${origin}/mcp'
output accountsPage string = '${origin}/accounts'
output microsoftRedirectAddress string = '${origin}/microsoft/callback'
output registryName string = registry.name
output registryServer string = registry.properties.loginServer
