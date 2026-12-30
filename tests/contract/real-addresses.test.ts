import { afterEach, expect, test, vi } from 'vitest';
import { listAccounts } from '../browser.js';
import { config, initializeParams, mcp, PERSONAL_NAME, type Harness } from '../helpers.js';
import { connectedMailBox, LONG_BODY, newer, pathOfPage } from '../sample-box.js';
import { connectedMail } from '../sample-mail.js';
import { auditRows, codeIn } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

test('T-H27: no address reaches the audit rows or the app’s log, whatever comes of a call', async () => {
  const logs = (['log', 'info', 'warn', 'error', 'debug'] as const).map((level) =>
    vi.spyOn(console, level).mockImplementation(() => undefined),
  );
  const workName = 'owner@own.test';
  let isDown = false;
  const graph = () => (isDown ? new Response(workName, { status: 503 }) : undefined);
  const { h, token, browser, call } = await connectedMailBox({ workName, graph });
  expect(await listAccounts(h, token)).toContain(workName);
  await call({}, { action: 'accept', state: (await call()).state });
  await call({}, { action: 'decline', state: (await call()).state });
  await call({}, { capabilities: {} });
  await browser.post(pathOfPage(await call({ body: LONG_BODY })), { answer: 'send' });
  await call({ body: LONG_BODY });
  await call({ alias: 'personal' });
  await call({ alias: workName });
  isDown = true;
  await call({}, { action: 'accept', state: (await call()).state });

  const code = await connectedMail({ workName });
  await code.send({ confirm_code: codeIn((await code.send()).text) });

  const rows = [...auditRows(h), ...auditRows(code.h)];
  const outcomes = rows.map(({ outcome }) => outcome);
  for (const outcome of ['done', 'asked', 'declined', 'saved-as-draft', 'refused-read-only', 'refused-alias', 'failed', 'previewed']) {
    expect(outcomes).toContain(outcome);
  }
  const kept = JSON.stringify([rows, logs.map((log) => log.mock.calls)]);
  expect(kept).toContain('Tool call failed');
  for (const secret of ['own.test', PERSONAL_NAME]) expect(kept).not.toContain(secret);
});

const TITLE = 'Sample Firm mail';
const SCOPE = 'For the Sample Firm accounts only. Never for the mail of any other firm';

interface About {
  serverInfo?: { name: string; title?: string };
  _meta?: Record<string, unknown>;
  instructions?: string;
}

/** What a client of each version is told about the connector, and the tools it is given. */
async function toldAbout(h: Harness, token: string) {
  const resultOf = async <T>(response: Response) => ((await response.json()) as { result: T }).result;
  const old = await resultOf<About>(await mcp(h, 'initialize', initializeParams, token));
  const now = await resultOf<About>(await newer(h, 'server/discover', {}, token));
  const descriptions: string[] = [];
  for (const ask of [mcp, newer]) {
    const { tools } = await resultOf<{ tools: { description: string }[] }>(await ask(h, 'tools/list', {}, token));
    descriptions.push(...tools.map(({ description }) => description));
  }
  return {
    servers: [old.serverInfo, now._meta?.['io.modelcontextprotocol/serverInfo']],
    instructions: [old.instructions, now.instructions],
    descriptions,
  };
}

test('T-H28: the title, instructions, descriptions and the wrong-alias error carry the copy’s own words, and a wrong alias never falls back', async () => {
  for (const approvalBoxEnabled of [false, true]) {
    const { h, token, call } = await connectedMailBox({
      approvalBoxEnabled,
      invitesEnabled: true,
      teamsEnabled: true,
      mailReadEnabled: true,
      config: { ...config, connectorTitle: TITLE, connectorScope: SCOPE },
    });
    const { servers, instructions, descriptions } = await toldAbout(h, token);
    for (const server of servers) expect(server).toMatchObject({ name: 'Enhanced Connector for Microsoft 365', title: TITLE });
    expect(instructions).toEqual([SCOPE, SCOPE]);
    // cec_list_accounts, the four sending tools, the work area, two for reading mail and two for answering it, in each version.
    expect(descriptions).toHaveLength(20);
    for (const description of descriptions) {
      // After the one sentence on what the tool does.
      expect(description.split('\n')[1]).toBe(SCOPE);
      expect(description.length).toBeGreaterThan(SCOPE.length + 20);
    }

    for (const alias of ['regulated', 'WORK', '', undefined]) {
      const refused = await call({ alias });
      expect(refused).toMatchObject({ isError: true, request: undefined });
      expect(refused.text.split('\n').slice(1)).toEqual([SCOPE, 'Linked: work, personal. Nothing was done.']);
    }
    expect(h.calls).toEqual([]);
  }
});

test('T-H28: without the settings the name is the connector’s own, the scope names the aliases, and no firm is named', async () => {
  const { h, token, send } = await connectedMail();
  const { servers, instructions, descriptions } = await toldAbout(h, token);
  for (const server of servers) expect(server).toMatchObject({ title: 'Enhanced Connector for Microsoft 365' });
  const scope = 'This connector serves only the Microsoft accounts linked to it as "work" and "personal", and no other account.';
  expect(instructions).toEqual([scope, scope]);
  for (const description of descriptions) expect(description.split('\n')[1]).toBe(scope);
  const refused = (await send({ alias: 'other' })).text;
  expect(refused).toContain(scope);
  for (const text of [...instructions, ...descriptions, refused]) expect(text).not.toMatch(/regulated|capital/);
});
