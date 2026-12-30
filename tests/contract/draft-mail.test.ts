import { afterEach, expect, test, vi } from 'vitest';
import { changesAt, FORM_AND_LINK, newer } from '../sample-box.js';
import { callCard, CARD, connectedCardFiles, LARGE, textOf } from '../sample-card.js';
import { connectedFiles, driveFile, MB } from '../sample-files.js';
import { EMAIL } from '../sample-mail.js';
import { ownPart, wrapped } from '../sample-reading.js';
import { DRAFT_PAGE, EARLIER, file, original, ORIGINAL_ID, peopleIn, REPLY_ID } from '../sample-reply.js';
import { png, saveSignature, SIGNATURE } from '../sample-signature.js';
import { auditRows } from '../sample-tools.js';

afterEach(() => {
  vi.restoreAllMocks();
});

const NEW = { kind: 'new', to: EMAIL.to, subject: EMAIL.subject, body: EMAIL.body };
const ANSWER = { message_id: ORIGINAL_ID, text: 'our new words' };
const OFFER = { work_area: 'offer.pdf' };

type Options = NonNullable<Parameters<typeof connectedCardFiles>[0]>;

/** `cec_draft_mail` with a message to answer and files in OneDrive. */
async function connectedDrafts(options: Options = {}) {
  const mail = await connectedCardFiles({ message: original({ attachments: [file('contract.pdf', 5000)] }), ...options });
  const draft = (args: object, capabilities: object = {}) =>
    callCard(mail.h, mail.token, 'cec_draft_mail', { alias: 'work', ...args }, capabilities);
  return { ...mail, draft };
}

interface Listed {
  name: string;
  description: string;
  inputSchema: { properties: Record<string, { enum?: string[] }>; required: string[] };
}
async function draftToolFor(options: Options, capabilities: object = CARD): Promise<Listed | undefined> {
  const { h, token } = await connectedFiles({ approvalCardEnabled: true, sharingLinksEnabled: true, ...options });
  const { result } = (await (await newer(h, 'tools/list', {}, token, capabilities)).json()) as { result: { tools: Listed[] } };
  return result.tools.find(({ name }) => name === 'cec_draft_mail');
}

for (const { args, people, subject, files, step } of [
  {
    args: { ...NEW, cc: ['third@sample.test'], bcc: ['quiet@sample.test'] },
    people: { to: EMAIL.to, cc: ['third@sample.test'], bcc: ['quiet@sample.test'] },
    subject: EMAIL.subject,
    files: [],
    step: '/me/messages',
  },
  {
    args: { kind: 'reply', ...ANSWER },
    people: { to: ['sender@sample.test'], cc: [], bcc: [] },
    subject: 'RE: sample subject 1',
    files: [],
    step: 'createReply',
  },
  {
    args: { kind: 'reply_all', ...ANSWER, cc: ['more@own.test'] },
    people: { to: ['sender@sample.test', 'other@sample.test'], cc: ['copied@sample.test', 'more@own.test'], bcc: [] },
    subject: 'RE: sample subject 1',
    files: [],
    step: 'createReplyAll',
  },
  {
    args: { kind: 'forward', ...ANSWER, to: ['new@sample.test'] },
    people: { to: ['new@sample.test'], cc: [], bcc: [] },
    subject: 'FW: sample subject 1',
    files: ['contract.pdf'],
    step: 'createForward',
  },
]) {
  const { kind } = args;
  test(`T-J17: ${kind}: a complete draft is saved at once, with no question, and is never sent`, async () => {
    const mail = await connectedDrafts();
    await saveSignature(mail.browser, { ...SIGNATURE, logo: png() });
    mail.h.calls.length = 0;
    // An answer gets one only when it is named.
    const signature = kind === 'new' ? {} : { signature: 'Default' };
    const answer = await mail.draft({ ...args, ...signature, attachments: [OFFER] }, FORM_AND_LINK);
    expect(answer.isError).toBeUndefined();
    const { draft, sent } = mail.box;
    expect(peopleIn(draft)).toEqual(people);
    expect(draft?.subject).toBe(subject);
    expect(mail.attached().toSorted()).toEqual([...files, 'picture-1.png', 'offer.pdf'].toSorted());
    const words = kind === 'new' ? 'sample body words' : 'our new words';
    expect(draft?.body.content).toMatch(new RegExp(`${words}.*Sample Owner${kind === 'new' ? '' : `.*${EARLIER}`}`, 's'));

    expect(sent).toBe(false);
    expect(changesAt(mail.h).join()).not.toMatch(/send|createLink|grant/i);
    expect(mail.scopes().join()).not.toContain('Mail.Send');
    // Made from the message itself, so that it stays in its conversation.
    expect(changesAt(mail.h)[0]?.endsWith(step)).toBe(true);

    const text = textOf(answer);
    expect(ownPart(text)).toMatch(/^From: owner@own\.test \(work\)\nSaved as a draft, not sent\. It is in Drafts of "work"/);
    for (const address of Object.values(people).flat()) expect(wrapped(text)).toContain(address);
    expect(wrapped(text)).toContain(`Subject: ${subject}`);
    expect(wrapped(text)).toContain(`Open it in Outlook on the web: ${DRAFT_PAGE}`);
    expect(auditRows(mail.h).at(-1)).toMatchObject({
      tool: 'cec_draft_mail',
      alias: 'work',
      outcome: 'done',
      approval: 'none',
      itemIds: kind === 'new' ? [REPLY_ID] : [ORIGINAL_ID, REPLY_ID],
    });
  });
}

test('T-J17: a file that is too large is left out and named, and no sharing link is made', async () => {
  for (const args of [NEW, { ...NEW, bcc: ['quiet@sample.test'] }, { ...NEW, share_large_files: true }, { kind: 'reply', ...ANSWER }]) {
    const mail = await connectedDrafts();
    const text = textOf(await mail.draft({ ...args, attachments: [LARGE, OFFER] }));
    expect(mail.attached()).toEqual(['offer.pdf']);
    expect(changesAt(mail.h).join()).not.toMatch(/createLink|grant|send$/);
    expect(ownPart(text)).toMatch(/not sent\..*must check it first.*File \d of \d is missing.*A draft never gets a sharing link/s);
    expect(wrapped(text)).toContain('Missing: "large.zip"');
  }
  // Each fits alone, but not both.
  const mail = await connectedDrafts();
  mail.drive.items = ['one.zip', 'two.zip'].map((name) => driveFile(name, { size: 15 * MB }));
  const both = [{ work_area: 'one.zip' }, { work_area: 'two.zip' }];
  expect(wrapped(textOf(await mail.draft({ ...NEW, attachments: both })))).toMatch(/Missing: /);
});

test('T-J17: a read-only account and wrong arguments are refused before anything reaches Microsoft', async () => {
  const mail = await connectedDrafts();
  for (const [args, why] of [
    [{ ...NEW, alias: 'personal' }, '"personal" is read-only.'],
    [{ ...NEW, alias: 'other' }, 'No account "other"'],
    [{ ...NEW, kind: undefined }, '"kind" must be'],
    [{ ...NEW, kind: 'send' }, '"kind" must be'],
    [{ ...NEW, message_id: ORIGINAL_ID }, 'With "new" this tool takes'],
    [{ kind: 'reply', ...ANSWER, to: ['new@sample.test'] }, 'With "reply" this tool takes'],
    [{ kind: 'reply', ...ANSWER, all: true }, 'With "reply" this tool takes'],
    [{ kind: 'forward', ...ANSWER }, '"to" must be a list'],
    [{ kind: 'reply_all', text: 'x' }, '"message_id" must be'],
    [{ ...NEW, to: ['no address'] }, 'Entry 1 of "to"'],
    [{ ...NEW, confirm_code: 'x' }, 'takes no confirm_code'],
  ] as const) {
    mail.h.calls.length = 0;
    const refused = await mail.draft(args);
    expect(refused.isError, why).toBe(true);
    expect(textOf(refused)).toContain(why);
    expect(textOf(refused)).toContain('Nothing was done.');
    expect(mail.h.calls).toEqual([]);
  }
});

test('T-J17: a draft that reads back differently or is not finished says so, and that nothing was sent', async () => {
  vi.spyOn(console, 'error').mockImplementation(() => undefined);
  const other = await connectedDrafts({ tamper: (draft) => void (draft.toRecipients = []) });
  const text = ownPart(textOf(await other.draft({ kind: 'reply', ...ANSWER })));
  expect(text).toMatch(/not sent\..*must check it first: the people differ/s);
  const failing = await connectedDrafts({ fails: `PATCH ${REPLY_ID}` });
  const failed = await failing.draft({ kind: 'reply', ...ANSWER });
  expect(failed.isError).toBe(true);
  expect(textOf(failed)).toMatch(/Nothing was sent\. Saving the draft did not finish: look in Drafts/);
});

test('T-J17: an address that is not Outlook on the web is not given', async () => {
  const wrong = ['http://outlook.office365.com/owa/?x', 'https://outlook.office365.com.other.test/', 'https://a@outlook.office.com/', 7, null];
  for (const webLink of wrong) {
    const mail = await connectedDrafts({ webLink });
    const text = textOf(await mail.draft(NEW));
    expect(text).toContain('Saved as a draft, not sent.');
    expect(text, String(webLink)).not.toMatch(/Open it in|http/);
  }
});

test('T-J17: the tool is there only with the card and sending on, and answers a message only with reading on', async () => {
  const listed = await draftToolFor({});
  expect(listed?.inputSchema.properties.kind?.enum).toEqual(['new', 'reply', 'reply_all', 'forward']);
  expect(listed?.inputSchema.required.toSorted()).toEqual(['alias', 'kind']);
  expect(listed?.description).toMatch(/never sends/i);
  // It asks for no approval, so a client that shows no card has it too.
  expect(await draftToolFor({}, {})).toEqual(listed);
  expect(await draftToolFor({ approvalCardEnabled: false })).toBeUndefined();
  expect(await draftToolFor({ sendEnabled: false })).toBeUndefined();
  const withoutReading = await draftToolFor({ mailReadEnabled: false });
  expect(withoutReading?.inputSchema.properties.kind?.enum).toEqual(['new']);
  expect(withoutReading?.inputSchema.properties).not.toHaveProperty('message_id');
  const mail = await connectedDrafts({ mailReadEnabled: false });
  expect(textOf(await mail.draft({ kind: 'reply', ...ANSWER }))).toContain('"kind" must be new. Nothing was done.');
});
