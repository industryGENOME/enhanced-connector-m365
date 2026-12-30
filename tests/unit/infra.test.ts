import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readdirSync, readFileSync } from 'node:fs';
import { beforeAll, describe, expect, test } from 'vitest';
import { readConfig } from '../../src/settings.js';
import { STORE_ADDRESS } from '../sample-store.js';

interface Resource {
  type: string;
  scope?: string;
  properties: Record<string, unknown>;
  [key: string]: unknown;
}

interface Template {
  $schema: string;
  variables: Record<string, unknown>;
  parameters: Record<string, { type: string; defaultValue?: unknown; metadata?: { description: string } }>;
  resources: Resource[];
  outputs: Record<string, unknown>;
}

/** Key Vault Secrets Officer, a role ID that is the same in every Azure tenant. */
const OFFICER_ROLE_ID = 'b86a8fe4-44ce-4948-aee5-eccb2c155cd7';

/** AcrPull, built in as well: it may fetch images and nothing else. */
const PULL_ROLE_ID = '7f951dda-4ed3-4680-a7ca-43fe172d538d';

/** The standard copy's file, which most tests here are about. */
let template: Template;
let regulated: Template;

/** Compiles offline, as `npm run infra:build` does. Nothing is signed in to and nothing is deployed. */
function compile(file: string): Template {
  const build = spawnSync('bicep', ['build', `infra/${file}`, '--stdout'], { encoding: 'utf8' });
  // Bicep reports errors and warnings on stderr. A warning can be a property Azure does not know.
  expect(build.stderr).toBe('');
  expect(build.status).toBe(0);
  const compiled = JSON.parse(build.stdout) as Omit<Template, 'resources'> & { resources: Record<string, Resource> };
  // Bicep keys the resources by their name in the file, or lists them.
  return { ...compiled, resources: Object.values(compiled.resources) };
}

beforeAll(() => {
  template = compile('standard.bicep');
  regulated = compile('regulated.bicep');
}, 180_000);

const only = (type: string, from = template): Resource => {
  const found = from.resources.filter((resource) => resource.type === type);
  expect(found, type).toHaveLength(1);
  return found[0] as Resource;
};

interface Setting {
  name: string;
  value: string;
}

/** The arguments of a call in a compiled template, such as `createArray(...)`, as they are written there. */
function argumentsOf(name: string, call = ''): string[] {
  expect(call.startsWith(`${name}(`) && call.endsWith(')'), `${name}: ${call.slice(0, 80)}`).toBe(true);
  const found: string[] = [];
  let depth = 0;
  let inText = false;
  let current = '';
  for (const mark of call.slice(name.length + 1, -1)) {
    // A quote inside a text is doubled, which ends the text and starts it again.
    if (mark === "'") inText = !inText;
    else if (!inText && mark === '(') depth += 1;
    else if (!inText && mark === ')') depth -= 1;
    if (mark === ',' && !inText && depth === 0) {
      found.push(current.trim());
      current = '';
    } else {
      current += mark;
    }
  }
  return current.trim() ? [...found, current.trim()] : found;
}

/**
 * The settings a setup file gives the app. Two of them are left out when they are empty, so Bicep writes the whole
 * list as one expression. It is taken apart here into the names and values the list holds.
 */
function settingsOf(from: Template) {
  const { template: app } = only('Microsoft.App/containerApps', from).properties as {
    template: { containers: { env: string }[] };
  };
  const text = (value = '') => (/^'[^']*'$/.test(value) ? value.slice(1, -1) : `[${value}]`);
  const list = (array?: string): Setting[] =>
    argumentsOf('createArray', array).map((entry) => {
      const [nameKey, name, valueKey, value, ...others] = argumentsOf('createObject', entry);
      expect([nameKey, valueKey, others]).toEqual(["'name'", "'value'", []]);
      return { name: text(name), value: text(value) };
    });
  const [always, ...optional] = argumentsOf('concat', app.containers[0]?.env.slice(1, -1));
  return {
    always: list(always),
    optional: optional.map((choice) => {
      const [condition, whenTrue, whenFalse] = argumentsOf('if', choice);
      return { condition, whenTrue: list(whenTrue), whenFalse: list(whenFalse) };
    }),
  };
}

test('T-D1: container app, key vault, storage and logs are defined in one resource group', () => {
  // This schema is a deployment into a resource group; one for a whole subscription has another name.
  expect(template.$schema).toMatch(/\/deploymentTemplate\.json#$/);
  for (const type of [
    'Microsoft.App/containerApps',
    'Microsoft.App/managedEnvironments',
    'Microsoft.KeyVault/vaults',
    'Microsoft.Storage/storageAccounts',
    'Microsoft.OperationalInsights/workspaces',
  ]) {
    only(type);
  }
});

test('D1: the app is always on and never has more than one replica', () => {
  const { template: app } = only('Microsoft.App/containerApps').properties as {
    template: { scale: unknown };
  };
  expect(app.scale).toEqual({ minReplicas: 1, maxReplicas: 1 });
});

test('D1: the state folder is the mounted file share, not the container disk', () => {
  const { template: app } = only('Microsoft.App/containerApps').properties as {
    template: {
      containers: { volumeMounts: unknown[] }[];
      volumes: { name: string; storageType: string }[];
    };
  };
  const container = app.containers[0];
  const stateDir = settingsOf(template).always.find(({ name }) => name === 'CEC_STATE_DIR')?.value;
  expect(stateDir).toBeDefined();
  expect(app.volumes).toMatchObject([{ name: 'state', storageType: 'AzureFile' }]);
  expect(container?.volumeMounts).toEqual([{ volumeName: 'state', mountPath: stateDir }]);
  const storage = only('Microsoft.App/managedEnvironments/storages').properties;
  expect(storage).toMatchObject({ azureFile: { accessMode: 'ReadWrite' } });
});

test('D1: the app is given every setting it reads, and no other', () => {
  const names = (text: string) => text.match(/\bCEC_[A-Z_]+\b/g) ?? [];
  const source = readdirSync('src', { recursive: true, encoding: 'utf8' })
    .filter((name) => name.endsWith('.ts'))
    .map((name) => readFileSync(`src/${name}`, 'utf8'))
    .join('\n');
  const given = [template, regulated].map((from) => {
    const { always, optional } = settingsOf(from);
    const settings = [...always, ...optional.flatMap(({ whenFalse }) => whenFalse)];
    const env = Object.fromEntries(settings.map(({ name, value }) => [name, value]));
    // Starts this copy on the settings its file gives, and notes each one it asks for.
    const read = new Set(names(readFileSync('src/main.ts', 'utf8')));
    readConfig(
      new Proxy(env, {
        get: (all, name: string) => {
          if (name in all) read.add(name);
          if (name === 'CEC_ORIGIN') return 'https://cec.sample.test';
          // Of an account that the file makes, which T-X8 checks.
          if (name === 'CEC_AUDIT_COPY_URL' && name in all) return STORE_ADDRESS;
          // Compiled, a switch is a choice between two words, which T-F12 and T-G2 check. The app takes either.
          return /^CEC_(SEND|INVITES|TEAMS|MAIL_READ|APPROVAL_BOX|SHARING_LINKS|APPROVAL_CARD|FILES|FILE_SAVING|CALENDAR|CANCEL|MAILBOX|TEAMS_READ|CONTACTS|TASKS)_ENABLED$|^CEC_APPROVAL_CARD_ASSUMED$/.test(name) && name in all ? 'false' : all[name];
        },
      }),
    );
    expect(Object.keys(env).sort()).toEqual([...read].sort());
    return Object.keys(env);
  });
  expect([...new Set(given.flat())].sort()).toEqual([...new Set(names(source))].sort());
});

test('T-F12: both setup files leave sending off unless told otherwise, and give the app exactly true or false', () => {
  for (const from of [template, regulated]) {
    expect(from.parameters.sendEnabled).toMatchObject({ type: 'bool', defaultValue: false });
    const given = settingsOf(from).always.filter(({ name }) => name === 'CEC_SEND_ENABLED');
    // Bicep's own text for a boolean is capitalised, which the app would refuse.
    expect(given).toEqual([{ name: 'CEC_SEND_ENABLED', value: "[if(parameters('sendEnabled'), 'true', 'false')]" }]);
  }
});

test('T-G2: both setup files leave invites, Teams and reading mail off unless told otherwise, and give the app exactly true or false', () => {
  for (const from of [template, regulated]) {
    const { always } = settingsOf(from);
    for (const [setting, parameter] of [
      ['CEC_INVITES_ENABLED', 'invitesEnabled'],
      ['CEC_TEAMS_ENABLED', 'teamsEnabled'],
      ['CEC_MAIL_READ_ENABLED', 'mailReadEnabled'],
    ] as const) {
      expect(from.parameters[parameter]).toMatchObject({ type: 'bool', defaultValue: false });
      const given = always.filter(({ name }) => name === setting);
      expect(given).toEqual([{ name: setting, value: `[if(parameters('${parameter}'), 'true', 'false')]` }]);
    }
  }
});

test('H1-2: the approval box is a switch of the standard file, off unless told otherwise, given as exactly true or false', () => {
  expect(template.parameters.approvalBoxEnabled).toMatchObject({ type: 'bool', defaultValue: false });
  const given = settingsOf(template).always.filter(({ name }) => name === 'CEC_APPROVAL_BOX_ENABLED');
  expect(given).toEqual([
    { name: 'CEC_APPROVAL_BOX_ENABLED', value: "[if(parameters('approvalBoxEnabled'), 'true', 'false')]" },
  ]);
});

test('H5-1: sharing links are a switch of the standard file alone, off unless told otherwise, given as exactly true or false', () => {
  expect(template.parameters.sharingLinksEnabled).toMatchObject({ type: 'bool', defaultValue: false });
  const given = settingsOf(template).always.filter(({ name }) => name === 'CEC_SHARING_LINKS_ENABLED');
  expect(given).toEqual([
    { name: 'CEC_SHARING_LINKS_ENABLED', value: "[if(parameters('sharingLinksEnabled'), 'true', 'false')]" },
  ]);
  expect(JSON.stringify(regulated)).not.toMatch(/sharing_?links/i);
});

test('J1-1: the card has two switches in the standard file, and only the first in that of the regulated copy, off unless told otherwise, given as exactly true or false', () => {
  for (const [parameter, name] of [
    ['approvalCardEnabled', 'CEC_APPROVAL_CARD_ENABLED'],
    ['approvalCardAssumed', 'CEC_APPROVAL_CARD_ASSUMED'],
  ] as const) {
    expect(template.parameters[parameter]).toMatchObject({ type: 'bool', defaultValue: false });
    expect(settingsOf(template).always.filter((given) => given.name === name)).toEqual([
      { name, value: `[if(parameters('${parameter}'), 'true', 'false')]` },
    ]);
  }
  expect(JSON.stringify(regulated)).not.toMatch(/card_?assumed/i);
});

test('T-K2: the file tools are a switch of the standard file alone, off unless told otherwise, given as exactly true or false', () => {
  expect(template.parameters.filesEnabled).toMatchObject({ type: 'bool', defaultValue: false });
  const given = settingsOf(template).always.filter(({ name }) => name === 'CEC_FILES_ENABLED');
  expect(given).toEqual([{ name: 'CEC_FILES_ENABLED', value: "[if(parameters('filesEnabled'), 'true', 'false')]" }]);
  expect(JSON.stringify(regulated)).not.toMatch(/files_?enabled/i);
});

test('T-M1: the calendar, cancelling and the mailbox are switches of the standard file, off unless told otherwise, given as exactly true or false', () => {
  for (const [parameter, name] of [
    ['calendarEnabled', 'CEC_CALENDAR_ENABLED'],
    ['cancelEnabled', 'CEC_CANCEL_ENABLED'],
    ['mailboxEnabled', 'CEC_MAILBOX_ENABLED'],
  ] as const) {
    expect(template.parameters[parameter]).toMatchObject({ type: 'bool', defaultValue: false });
    expect(settingsOf(template).always.filter((given) => given.name === name)).toEqual([
      { name, value: `[if(parameters('${parameter}'), 'true', 'false')]` },
    ]);
  }
});

test('T-Q1: reading Teams, contacts and tasks are switches of the standard file, off unless told otherwise, given as exactly true or false', () => {
  for (const [parameter, name] of [
    ['teamsReadEnabled', 'CEC_TEAMS_READ_ENABLED'],
    ['contactsEnabled', 'CEC_CONTACTS_ENABLED'],
    ['tasksEnabled', 'CEC_TASKS_ENABLED'],
  ] as const) {
    expect(template.parameters[parameter]).toMatchObject({ type: 'bool', defaultValue: false });
    expect(settingsOf(template).always.filter((given) => given.name === name)).toEqual([
      { name, value: `[if(parameters('${parameter}'), 'true', 'false')]` },
    ]);
  }
});

test('X1-4: the regulated file has every switch that copy may have, each off unless told otherwise and given as exactly true or false, and no other', () => {
  const switches = {
    ...{ CEC_SEND_ENABLED: 'sendEnabled', CEC_INVITES_ENABLED: 'invitesEnabled', CEC_TEAMS_ENABLED: 'teamsEnabled', CEC_MAIL_READ_ENABLED: 'mailReadEnabled' },
    ...{ CEC_APPROVAL_BOX_ENABLED: 'approvalBoxEnabled', CEC_APPROVAL_CARD_ENABLED: 'approvalCardEnabled' },
    ...{ CEC_CALENDAR_ENABLED: 'calendarEnabled', CEC_CANCEL_ENABLED: 'cancelEnabled', CEC_MAILBOX_ENABLED: 'mailboxEnabled' },
    ...{ CEC_TEAMS_READ_ENABLED: 'teamsReadEnabled', CEC_CONTACTS_ENABLED: 'contactsEnabled', CEC_TASKS_ENABLED: 'tasksEnabled' },
    CEC_FILE_SAVING_ENABLED: 'fileSavingEnabled',
  };
  const given = settingsOf(regulated).always.filter(({ value }) => /'true'/.test(value));
  expect(Object.fromEntries(given.map(({ name, value }) => [name, value]))).toEqual(
    Object.fromEntries(Object.entries(switches).map(([name, parameter]) => [name, `[if(parameters('${parameter}'), 'true', 'false')]`])),
  );
  const all = Object.entries(regulated.parameters).filter(([name, { type }]) => type === 'bool' && name !== 'deployApp');
  expect(all.map(([name]) => name).toSorted()).toEqual(Object.values(switches).toSorted());
  for (const [name, { defaultValue }] of all) expect(defaultValue, name).toBe(false);
  // Saving alone is for that copy: the standard file has the switch for all file tools.
  expect(JSON.stringify(template)).not.toMatch(/file_?saving/i);
});

test('H1b-3: both setup files take a title and a scope for the connector, and pass on neither when it is empty', () => {
  for (const from of [template, regulated]) {
    expect(from.parameters.connectorTitle).toMatchObject({ type: 'string', defaultValue: '', maxLength: 80 });
    expect(from.parameters.connectorScope).toMatchObject({ type: 'string', defaultValue: '', maxLength: 400 });
    expect(settingsOf(from).optional.filter(({ whenFalse }) => whenFalse.length === 1)).toEqual(
      [
        ['CEC_CONNECTOR_TITLE', 'connectorTitle'],
        ['CEC_CONNECTOR_SCOPE', 'connectorScope'],
      ].map(([name, parameter]) => ({
        condition: `empty(parameters('${parameter}'))`,
        whenTrue: [],
        whenFalse: [{ name, value: `[parameters('${parameter}')]` }],
      })),
    );
  }
});

test('a copy without a personal account is given neither of its two settings, and one with it always gets both', () => {
  for (const name of ['personalClientId', 'personalObjectId']) expect(template.parameters[name]).toMatchObject({ type: 'string', defaultValue: '' });
  expect(settingsOf(template).optional.filter(({ whenFalse }) => whenFalse.length !== 1)).toEqual([
    {
      condition: "and(empty(parameters('personalClientId')), empty(parameters('personalObjectId')))",
      whenTrue: [],
      whenFalse: [
        { name: 'CEC_PERSONAL_CLIENT_ID', value: "[parameters('personalClientId')]" },
        { name: 'CEC_PERSONAL_OBJECT_ID', value: "[parameters('personalObjectId')]" },
      ],
    },
  ]);
  expect(settingsOf(regulated).optional.every(({ whenFalse }) => whenFalse.length === 1)).toBe(true);
});

test('D1: only the app identity gets the secrets role, on this vault alone, and a purge is possible', () => {
  const role = only('Microsoft.Authorization/roleAssignments');
  expect(role.properties.roleDefinitionId).toBe("[variables('secretsOfficer')]");
  expect(template.variables.secretsOfficer).toContain(OFFICER_ROLE_ID);
  only('Microsoft.ManagedIdentity/userAssignedIdentities');
  expect(role.properties.principalId).toBe("[reference('identity').principalId]");
  expect(role.scope).toContain('Microsoft.KeyVault/vaults');
  const vault = only('Microsoft.KeyVault/vaults').properties;
  expect(vault.enableRbacAuthorization).toBe(true);
  // With purge protection on, unlinking could not delete a stored sign-in for good.
  expect(vault).not.toHaveProperty('enablePurgeProtection');
});

test('D1: no key leaves through the deployment outputs', () => {
  expect(JSON.stringify(template.outputs)).not.toMatch(/listKeys|sharedKey|accountKey/i);
});

test('T-E4: the app has health probes on /health at port 8080', () => {
  const { template: app } = only('Microsoft.App/containerApps').properties as {
    template: { containers: { probes?: { type: string; httpGet?: unknown }[] }[] };
  };
  const probes = app.containers[0]?.probes ?? [];
  expect(probes.map(({ type }) => type).sort()).toEqual(['Liveness', 'Readiness', 'Startup']);
  for (const probe of probes) expect(probe.httpGet).toEqual({ path: '/health', port: 8080, scheme: 'HTTP' });
});

test('T-E5: the image is pulled from ghcr.io with a username and a token that is only ever a secret', () => {
  const { configuration } = only('Microsoft.App/containerApps').properties as {
    configuration: { registries: unknown; secrets: unknown };
  };
  expect(configuration.registries).toEqual([
    { server: 'ghcr.io', username: "[parameters('registryUsername')]", passwordSecretRef: 'registry-token' },
  ]);
  expect(configuration.secrets).toEqual([{ name: 'registry-token', value: "[parameters('registryToken')]" }]);
  expect(template.parameters.registryToken?.type).toBe('securestring');
  expect(template.parameters.registryToken).not.toHaveProperty('defaultValue');
  // Used once, as that secret's value: in no output, variable, setting or other resource.
  const { resources, variables, outputs } = template;
  expect(JSON.stringify({ resources, variables, outputs }).match(/registryToken/g)).toHaveLength(1);
  expect(JSON.stringify(outputs)).not.toContain('registry-token');
});

test('T-D2: a monthly budget of 20 USD', () => {
  expect(only('Microsoft.Consumption/budgets').properties).toMatchObject({
    amount: 20,
    timeGrain: 'Monthly',
    category: 'Cost',
  });
});

test('T-F24: the budget has exactly three alerts, at 50, 80 and 100 percent of actual cost', () => {
  const { notifications } = only('Microsoft.Consumption/budgets').properties as {
    notifications: Record<string, { threshold: number }>;
  };
  const alerts = Object.values(notifications).sort((a, b) => a.threshold - b.threshold);
  expect(alerts).toEqual(
    [50, 80, 100].map((threshold) => ({
      enabled: true,
      operator: 'GreaterThanOrEqualTo',
      threshold,
      thresholdType: 'Actual',
      contactEmails: "[parameters('budgetAlertEmails')]",
    })),
  );
  // Whoever deploys names the recipient: no address is written in the repository.
  expect(template.parameters.budgetAlertEmails).not.toHaveProperty('defaultValue');
  // What that person reads about it says the same.
  expect(template.parameters.budgetAlertEmails?.metadata?.description).toContain('50, 80 and 100 percent of the budget');
});

test('T-D3: nothing in the Bicep files points to another subscription or tenant', () => {
  expect(readdirSync('infra').filter((name) => name.endsWith('.bicep')).sort()).toEqual(['regulated.bicep', 'standard.bicep']);
  for (const [from, roleId] of [[template, OFFICER_ROLE_ID], [regulated, PULL_ROLE_ID]] as const) {
    const text = JSON.stringify(from);
    // A subscription or tenant is named by its ID or its path. The one ID allowed is the built-in role's.
    const ids = text.match(/[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}/gi) ?? [];
    expect(new Set(ids)).toEqual(new Set([roleId]));
    expect(text).not.toMatch(/\/subscriptions\/|managementGroup|tenantResourceId|onmicrosoft\.com/i);
    // Without an ID argument this function means the subscription being deployed to.
    for (const [call] of text.matchAll(/subscriptionResourceId\([^)]*\)/g)) {
      expect(call).toBe(`subscriptionResourceId('Microsoft.Authorization/roleDefinitions', '${roleId}')`);
    }
    expect(Object.keys(from.parameters).filter((name) => /tenant|subscription/i.test(name))).toEqual([]);
    for (const resource of from.resources) {
      expect(resource.type).not.toBe('Microsoft.Resources/deployments');
      expect(resource).not.toHaveProperty('subscriptionId');
      expect(resource).not.toHaveProperty('resourceGroup');
    }
  }
  // Both tenants the template names are the one it is deployed in.
  expect(only('Microsoft.KeyVault/vaults').properties.tenantId).toBe('[subscription().tenantId]');
  expect(settingsOf(template).always).toContainEqual({ name: 'CEC_WORK_TENANT_ID', value: '[subscription().tenantId]' });
});

describe('the regulated copy', () => {
  test('is always on, with one replica at most', () => {
    const { template: app } = only('Microsoft.App/containerApps', regulated).properties as { template: { scale: unknown } };
    expect(app.scale).toEqual({ minReplicas: 1, maxReplicas: 1 });
  });

  test('takes its image from its own registry, with its identity and no stored password', () => {
    const { configuration, template: app } = only('Microsoft.App/containerApps', regulated).properties as {
      configuration: { registries: Record<string, unknown>[]; secrets?: unknown };
      template: { containers: { image: string }[] };
    };
    expect(configuration.registries).toHaveLength(1);
    expect(Object.keys(configuration.registries[0] ?? {}).sort()).toEqual(['identity', 'server']);
    expect(configuration.registries[0]?.server).toContain('Microsoft.ContainerRegistry/registries');
    expect(app.containers[0]?.image).toContain('Microsoft.ContainerRegistry/registries');
    expect(configuration).not.toHaveProperty('secrets');
    expect(only('Microsoft.ContainerRegistry/registries', regulated)).toMatchObject({
      sku: { name: 'Basic' },
      properties: { adminUserEnabled: false },
    });
    const roles = regulated.resources.filter(({ type, scope }) => type === 'Microsoft.Authorization/roleAssignments' && scope?.includes('Microsoft.ContainerRegistry/registries'));
    expect(roles.map(({ properties }) => properties.roleDefinitionId)).toEqual(["[variables('acrPull')]"]);
  });

  test('names nothing of the standard copy, and does not make the vault, identity or storage account of the state folder again', () => {
    expect(JSON.stringify(regulated)).not.toMatch(/ghcr\.io|cec-(connector|vault)|CEC_WORK_|CEC_PERSONAL_/i);
    const types = regulated.resources.map(({ type }) => type);
    expect(types).not.toContain('Microsoft.KeyVault/vaults');
    expect(types).not.toContain('Microsoft.ManagedIdentity/userAssignedIdentities');
    // The one it makes is that of the locked copy.
    expect(only('Microsoft.Storage/storageAccounts', regulated).name).toBe("[parameters('auditStorageAccountName')]");
    expect(regulated.parameters.auditStorageAccountName?.defaultValue).not.toBe(regulated.parameters.storageAccountName?.defaultValue);
    expect(JSON.stringify(regulated.outputs)).not.toMatch(/listKeys|sharedKey|accountKey/i);
  });
});

describe('T-X8: the locked copy of the audit log', () => {
  const CONTAINERS = 'Microsoft.Storage/storageAccounts/blobServices/containers';

  test('has a storage account of its own: general purpose v2, one region, no account key, no public access, TLS 1.2', () => {
    const account = only('Microsoft.Storage/storageAccounts', regulated);
    expect(account).toMatchObject({ kind: 'StorageV2', location: "[parameters('location')]" });
    expect(['Standard_LRS', 'Standard_ZRS']).toContain((account.sku as { name: string }).name);
    expect(account.properties).toMatchObject({ allowSharedKeyAccess: false, allowBlobPublicAccess: false, minimumTlsVersion: 'TLS1_2', supportsHttpsTrafficOnly: true });
    expect(only(CONTAINERS, regulated).properties).toEqual({ publicAccess: 'None' });
    // The one key the file asks for is that of the state folder, as before.
    const text = JSON.stringify(regulated);
    const keys = text.split('listKeys(').slice(1).map((call) => call.slice(0, 120));
    expect(keys.filter((call) => call.includes("parameters('storageAccountName')"))).toHaveLength(1);
    expect(keys.filter((call) => /audit/i.test(call))).toEqual([]);
  });

  test('has a policy of 1,827 days in which files may still grow, unlocked, and nothing in the repository locks it', () => {
    const policy = only(`${CONTAINERS}/immutabilityPolicies`, regulated);
    expect(policy.properties).toEqual({ immutabilityPeriodSinceCreationInDays: 1827, allowProtectedAppendWrites: true });
    const files = ['src', 'infra'].flatMap((folder) => readdirSync(folder, { recursive: true, withFileTypes: true }).filter((entry) => entry.isFile()).map((entry) => readFileSync(`${entry.parentPath}/${entry.name}`, 'utf8')));
    for (const text of [...files, readFileSync('package.json', 'utf8')]) expect(text).not.toMatch(/immutability-?polic(?:y|ies)[ /'"]+lock|state:\s*'Locked'/i);
  });

  test('may be added to by the app alone, by a role of its own on that container, which can do nothing else', () => {
    const role = only('Microsoft.Authorization/roleDefinitions', regulated);
    expect(role.properties).toMatchObject({
      type: 'CustomRole',
      assignableScopes: ['[resourceGroup().id]'],
      permissions: [{ actions: [], notActions: [], dataActions: [`${CONTAINERS}/blobs/add/action`], notDataActions: [] }],
    });
    const given = regulated.resources.filter(({ type, scope }) => type === 'Microsoft.Authorization/roleAssignments' && !scope?.includes('Microsoft.ContainerRegistry'));
    expect(given).toHaveLength(1);
    expect(given[0]?.scope).toBe(`[resourceId('${CONTAINERS}', parameters('auditStorageAccountName'), 'default', 'audit')]`);
    expect(given[0]?.properties.roleDefinitionId).toContain('Microsoft.Authorization/roleDefinitions');
    expect(given[0]?.properties.principalId).toContain("parameters('identityName')");
  });

  test('is what the app is given, always, so that it is tried before any switch is on (T-X16)', () => {
    const [given, ...others] = settingsOf(regulated).always.filter(({ name }) => name === 'CEC_AUDIT_COPY_URL');
    expect(others).toEqual([]);
    expect(given?.value).toContain("parameters('auditStorageAccountName')");
    expect(given?.value).toContain('.blob');
    const app = only('Microsoft.App/containerApps', regulated);
    expect(JSON.stringify(app.dependsOn)).toContain('Microsoft.Authorization/roleAssignments');
  });

  test('leaves the standard file as it was', () => {
    expect(createHash('sha256').update(readFileSync('infra/standard.bicep')).digest('hex')).toBe('1142f669d436588caf4d3257be514b1defe9adc67e972a78607ca6987a932658');
  });
});
