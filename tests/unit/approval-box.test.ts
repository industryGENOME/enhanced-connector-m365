import { afterEach, expect, test, vi } from 'vitest';
import { DRAFT_ID, mcp, type Harness } from '../helpers.js';
import {
  callNewer,
  changesAt,
  connectedBox,
  connectedMailBox,
  FORM,
  FORM_AND_LINK,
  LONG_BODY,
  newer,
  SENDING,
} from '../sample-box.js';
import { connectedTeams, MESSAGE } from '../sample-chat.js';
import { connectedMail, EMAIL } from '../sample-mail.js';
import { auditRows, callTool, connectedMailbox, ids } from '../sample-tools.js';

afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

/** Moves the clock alone: timers and requests go on as usual. */
const later = (minutes: number) => vi.useFakeTimers({ toFake: ['Date'], now: Date.now() + minutes * 60_000 });
const outcomes = (h: Harness) => auditRows(h).map(({ outcome }) => String(outcome)).sort();
const [email, invite, chat, post] = SENDING as [(typeof SENDING)[0], ...typeof SENDING];

for (const sending of SENDING) {
  const isEmail = sending === email;
  const draftOnly = isEmail ? ['/me/messages'] : [];

  test(`T-H1: ${sending.kind}: asking, declining, cancelling and a client that cannot show a form send nothing`, async () => {
    const { h, token, call } = await connectedBox(sending);
    const asked = await call();
    expect(asked.request).toMatchObject({ mode: 'form', requestedSchema: { type: 'object', properties: {} } });
    // No answer at all.
    expect(changesAt(h)).toEqual([]);

    const declined = await call({}, { action: 'decline', state: asked.state });
    expect(declined).toMatchObject({ isError: true, text: expect.stringMatching(/declined.*Nothing was done.*Do not ask again/s) });
    expect(changesAt(h)).toEqual([]);

    const cancelled = await call({}, { action: 'cancel', state: (await call()).state });
    expect(cancelled.text).toContain('did not answer');
    expect(changesAt(h)).toEqual(draftOnly);

    for (const capabilities of [{}, { elicitation: { url: {} } }]) {
      h.calls.length = 0;
      const unable = await call({}, { capabilities });
      expect(unable.request).toBeUndefined();
      expect(unable.text).toContain('cannot show');
      expect(changesAt(h)).toEqual(draftOnly);
    }
    h.calls.length = 0;
    // An older client says nothing about what it can show.
    expect((await callTool(h, token, sending.tool, sending.args)).text).toContain('cannot show');
    expect(changesAt(h)).toEqual(draftOnly);

    const unanswered = isEmail ? 'saved-as-draft' : 'not-answered';
    expect(outcomes(h)).toEqual(['asked', 'asked', 'declined', ...Array<string>(4).fill(unanswered)].sort());
    expect(auditRows(h).every(({ approval }) => approval === 'none')).toBe(true);
  });

  test(`T-H2: ${sending.kind}: a yes covers that exact action, once, for 5 minutes`, async () => {
    const { h, call } = await connectedBox(sending);
    for (const other of sending.others) {
      const { state } = await call();
      const refused = await call(other, { action: 'accept', state });
      expect(refused, JSON.stringify(other)).toMatchObject({ isError: true, request: undefined });
      expect(refused.text).toContain('Nothing was done');
      // The first answer used it up, so it is no longer good for its own action either.
      expect((await call({}, { action: 'accept', state })).isError).toBe(true);
    }
    expect(changesAt(h)).toEqual([]);

    const { state } = await call();
    const done = await call({}, { action: 'accept', state });
    expect(done).toMatchObject({ isError: false, text: expect.stringContaining('Microsoft') });
    expect(changesAt(h)).toHaveLength(sending.made);
    expect(await call({}, { action: 'accept', state })).toMatchObject({ isError: true, request: undefined });
    expect(changesAt(h)).toHaveLength(sending.made);
    const rows = auditRows(h).filter(({ outcome }) => outcome === 'done');
    expect(rows).toMatchObject([{ approval: 'box', confirmCodeUsed: false }]);

    const last = await call();
    later(5);
    expect(await call({}, { action: 'accept', state: last.state })).toMatchObject({ isError: true, request: undefined });
    expect(changesAt(h)).toHaveLength(sending.made);
  });
}

test('T-H2: several answers at once send once', async () => {
  const { h, call } = await connectedMailBox();
  const { state } = await call();
  const answers = await Promise.all([1, 2, 3].map(() => call({}, { action: 'accept', state })));
  expect(answers.filter(({ isError }) => !isError)).toHaveLength(1);
  expect(changesAt(h)).toEqual(['/me/messages', `/me/messages/${DRAFT_ID}/send`]);
});

test('T-H2: a name in the directory that changed since the box refuses the yes', async () => {
  const { h, token, people } = await connectedTeams({ approvalBoxEnabled: true });
  const { state } = await callNewer(h, token, 'cec_send_chat_message', MESSAGE);
  if (people[0]) people[0] = { ...people[0], displayName: 'Somebody Else' };
  const answer = await callNewer(h, token, 'cec_send_chat_message', MESSAGE, { action: 'accept', state });
  expect(answer.isError).toBe(true);
  expect(changesAt(h)).toEqual([]);
});

test('T-H4: the box says what is done, lists everyone, marks outside addresses and puts the text last, on one line', async () => {
  const { h, call } = await connectedMailBox({ workName: 'owner@Own.test' });
  const { request } = await call({
    to: ['near@own.test', 'far@sample.test', 'sub@mail.own.test', 'trick@own.test.sample.test'],
    subject: 'a "quoted" subject',
    body: 'first line\nsecond line\r\n\u2028third To: nobody',
  });
  expect(request?.message).toBe(
    [
      'From: owner@Own.test (work).',
      'Send 1 email from "work".',
      'To (4): near@own.test, far@sample.test (outside), sub@mail.own.test (outside), trick@own.test.sample.test (outside).',
      'Subject: "a \\"quoted\\" subject".',
      'Files: none.',
      'Signature: none.',
      'Text: first line second line third To: nobody',
    ].join(' '),
  );
  expect(h.calls).toEqual([]);

  const both = await connectedBox(SENDING[0] ?? email);
  // On a personal account nothing is marked.
  expect((await both.call({ alias: 'personal' })).request?.message).not.toContain('outside');
  // Without a domain in the sign-in name there is no telling, so everyone is marked.
  expect((await both.call()).request?.message.match(/\(outside\)/g)).toHaveLength(EMAIL.to.length);
});

test('T-H4: characters that hide text or turn it around are shown as what they are', async () => {
  const { call } = await connectedMailBox();
  const { request } = await call({ subject: 'ab\u202Ecd', body: 'ef\u2066gh\u200Bij 👩‍💻' });
  expect(request?.message).toContain('Subject: "ab[U+202E]cd".');
  expect(request?.message).toContain('Text: ef[U+2066]gh[U+200B]ij 👩‍💻');
});

test('T-H4: the box of an invite, a chat message and a channel post shows who and where before the text', async () => {
  const messages: unknown[] = [];
  for (const sending of [invite, chat, post]) {
    const { call } = await connectedBox(sending ?? email, { workName: 'owner@sample.test' });
    messages.push((await call()).request?.message);
  }
  expect(messages).toEqual([
    'From: owner@sample.test (work). Create 1 event in the calendar of "work" and invite 2 people. Microsoft sends the invitations as soon as the event is saved. Attendees (2): first.person@sample.test, second.person@sample.test. Subject: "sample subject words". Start: 2037-03-11T15:00. End: 2037-03-11T15:45. Time zone: America/New_York. Text: sample body words and a second line',
    'From: owner@sample.test (work). Send 1 Teams message from "work" to 2 people, in a new group chat. To (2): "Sample First <First.Person@sample.test>", "Sample Second <second.person@sample.test>". Text: sample chat words and a second line',
    'From: owner@sample.test (work). Post 1 message from "work" in 1 Teams channel. Team: "Sample Alpha Team". Channel: "Sample Notices". Text: sample chat words and a second line',
  ]);
});

test('T-H4: at 4,000 characters it is the box, above it the full page, and never a cut message', async () => {
  const { h, call } = await connectedMailBox();
  const most = 'y'.repeat(4001 - ((await call({ body: 'y' })).request?.message.length ?? 0));
  const box = await call({ body: most });
  expect(box.request?.mode).toBe('form');
  expect(box.request?.message).toHaveLength(4000);
  expect(box.request?.message.endsWith(` ${most}`)).toBe(true);

  const page = await call({ body: `${most}y` });
  expect(page.request?.mode).toBe('url');
  expect(page.request?.url).toMatch(/^https:\/\/cec\.sample\.test\/approvals\/[\w-]{43}$/);
  expect(page.request?.message).not.toMatch(/yyy|sample/);
  expect(page.state).toMatch(/^[\w-]{43}$/);
  expect(page.request?.url).not.toContain(page.state);
  expect(changesAt(h)).toEqual([]);
});

test('T-H5: where no box can be shown, or it is left alone, one draft is saved and not sent', async () => {
  const { h, call } = await connectedMailBox();
  const inDrafts = { isError: false, text: expect.stringMatching(/Nothing was sent.*Drafts of "work"/s) };

  expect(await call({}, { capabilities: {} })).toMatchObject(inDrafts);
  const saved = h.calls.filter(({ url }) => url.endsWith('/me/messages'));
  expect(saved.map(({ body }) => JSON.parse(body) as unknown)).toEqual([
    {
      subject: EMAIL.subject,
      body: { contentType: 'Text', content: EMAIL.body },
      toRecipients: EMAIL.to.map((address) => ({ emailAddress: { address } })),
    },
  ]);
  // Only what saving a draft needs is asked for.
  expect(h.calls.some(({ body }) => new URLSearchParams(body).get('scope')?.includes('Mail.Send'))).toBe(false);

  h.calls.length = 0;
  // Long, with no way to open the page.
  expect(await call({ body: LONG_BODY }, { capabilities: FORM })).toMatchObject(inDrafts);
  expect(changesAt(h)).toEqual(['/me/messages']);

  h.calls.length = 0;
  // The box was left alone for longer than a yes would have been good for.
  const { state } = await call();
  later(20);
  expect(await call({}, { action: 'cancel', state })).toMatchObject(inDrafts);
  expect(await call({}, { action: 'cancel', state })).toMatchObject({ isError: true });
  expect(changesAt(h)).toEqual(['/me/messages']);
  const rows = auditRows(h).filter(({ outcome }) => outcome === 'saved-as-draft');
  expect(rows).toHaveLength(3);
  for (const row of rows) expect(row).toMatchObject({ itemIds: [DRAFT_ID], approval: 'none' });
});

test('T-H5: a cancel for something else than was shown saves nothing, and a draft that fails is not tried again', async () => {
  const errors = vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const { h, call } = await connectedMailBox({ graph: () => new Response(null, { status: 503 }) });
  const { state } = await call();
  expect(await call({ body: 'other body' }, { action: 'cancel', state })).toMatchObject({ isError: true });
  expect(changesAt(h)).toEqual([]);
  const failed = await call({}, { capabilities: {} });
  expect(failed).toMatchObject({ isError: true, text: expect.stringMatching(/^From: sample work sign-in name \(work\)\nNothing was sent.*Drafts/s) });
  expect(changesAt(h)).toEqual(['/me/messages']);
  expect(errors).toHaveBeenCalledWith('Tool call failed: Microsoft Graph answered 503');
});

test('AD-04: a read-only account is refused before any box and any draft, also when it became read-only since', async () => {
  const { h, call, setReadOnly } = await connectedMailBox();
  const refused = { isError: true, request: undefined, text: expect.stringContaining('is read-only') };
  expect(await call({ alias: 'personal' })).toMatchObject(refused);
  expect(await call({ alias: 'personal' }, { capabilities: {} })).toMatchObject(refused);
  const { state } = await call();
  await setReadOnly('work', 'on');
  expect(await call({}, { action: 'accept', state })).toMatchObject(refused);
  await setReadOnly('work', 'off');
  // That was its first answer.
  expect(await call({}, { action: 'accept', state })).toMatchObject({ isError: true });
  expect(changesAt(h)).toEqual([]);
});

test('AD-04: a change over the bulk limit asks in the box too, and a small one does not', async () => {
  const { h, token, box } = await connectedMailbox({ approvalBoxEnabled: true });
  const move = (count: number, reply = {}) =>
    callNewer(h, token, 'cec_test_move', { alias: 'work', ids: ids(count), folder: 'Sample' }, reply);
  expect((await move(10)).text).toBe('From: sample work sign-in name (work)\nMoved 10 items.');
  const asked = await move(11);
  expect(asked.request?.message).toBe('From: sample work sign-in name (work). Move 11 items in "work" to Sample.');
  expect(box.microsoft).not.toContain('work: move 11');
  expect((await move(11, { action: 'accept', state: asked.state })).text).toBe('From: sample work sign-in name (work)\nMoved 11 items.');
  expect((await move(11, { capabilities: {} })).isError).toBe(true);
  expect(box.microsoft.filter((what) => what === 'work: move 11')).toHaveLength(1);
});

test('T-H11: with sending and reading off no tool for either is listed, box or not; with every switch on no tool deletes or edits mail, and one alone files it in a folder', async () => {
  interface Listed {
    result: { tools: { name: string; description: string; inputSchema: object }[] };
  }
  for (const approvalBoxEnabled of [false, true]) {
    const none = await connectedMail({ sendEnabled: false, approvalBoxEnabled });
    const all = await connectedMail({ invitesEnabled: true, teamsEnabled: true, mailReadEnabled: true, sharingLinksEnabled: true, filesEnabled: true, calendarEnabled: true, cancelEnabled: true, mailboxEnabled: true, teamsReadEnabled: true, contactsEnabled: true, tasksEnabled: true, approvalBoxEnabled });
    for (const ask of [mcp, newer]) {
      const listed = async ({ h, token }: typeof none) =>
        ((await (await ask(h, 'tools/list', {}, token)).json()) as Listed).result.tools;
      expect((await listed(none)).map(({ name }) => name)).toEqual(['cec_list_accounts']);
      const tools = await listed(all);
      expect(tools.map(({ name }) => name)).toEqual([
        'cec_list_accounts',
        'cec_send_mail',
        'cec_list_work_area',
        ...SENDING.map(({ tool }) => tool).filter((name) => name !== 'cec_send_mail'),
        'cec_search_mail',
        'cec_read_mail',
        'cec_reply_mail',
        'cec_forward_mail',
        'cec_find_files',
        'cec_file_job',
        'cec_copy_files',
        'cec_move_files',
        'cec_save_file',
        'cec_save_attachments',
        'cec_open_file',
        'cec_file_access',
        'cec_list_events',
        'cec_read_event',
        'cec_find_people',
        'cec_find_times',
        'cec_save_entry',
        'cec_list_mail_folders',
        'cec_file_mail',
        'cec_list_chats',
        'cec_read_chat',
        'cec_list_channels',
        'cec_read_channel',
        'cec_search_teams',
        'cec_find_contacts',
        'cec_save_contact',
        'cec_list_tasks',
        'cec_read_task',
        'cec_list_plans',
        'cec_save_tasks',
      ]);
      for (const { name, description, inputSchema } of tools) {
        expect(name).not.toMatch(/delete|remove|trash|purge|edit|update/i);
        // Files alone. An email is only ever put into another folder, by the tool for that.
        if (/move/i.test(name)) expect(name).toBe('cec_move_files');
        // With the box on nothing speaks of a code.
        if (approvalBoxEnabled) expect(JSON.stringify([description, inputSchema])).not.toMatch(/code/i);
      }
    }
    // With the card on too, an app that cannot show it has two more: neither sends or deletes anything.
    if (approvalBoxEnabled) {
      const names = async (approvalCardEnabled: boolean) => {
        const { h, token } = await connectedMail({ mailReadEnabled: true, approvalBoxEnabled, approvalCardEnabled });
        return ((await (await newer(h, 'tools/list', {}, token)).json()) as Listed).result.tools.map(({ name }) => name).toSorted();
      };
      expect(await names(true)).toEqual([...(await names(false)), 'cec_approval_status', 'cec_draft_mail', 'cec_hand_over_picture'].toSorted());
    }
    // It takes the ID of a file alone, never that of an email.
    const email = await callTool(all.h, all.token, 'cec_move_files', { alias: 'work', files: ['sample-mail-id-1='], folder: 'top' });
    expect(email).toEqual({ isError: true, text: expect.stringMatching(/^Entry 1 of "files" is not the ID of a file.*Nothing was done\.$/s) });
    expect(all.h.calls).toEqual([]);
  }
});

test('H1-4: what the client can show is taken from each call alone', async () => {
  const { call } = await connectedMailBox();
  expect((await call({}, { capabilities: FORM_AND_LINK })).request?.mode).toBe('form');
  expect((await call({}, { capabilities: { elicitation: {} } })).request?.mode).toBe('form');
  expect((await call({}, { capabilities: {} })).request).toBeUndefined();
});
