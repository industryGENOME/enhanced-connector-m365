/**
 * The words of a card for files. It is the email card's frame, but nothing on it is sent and there is no
 * draft of it, so its buttons and what became of it have words of their own. The cards of the calendar,
 * the mailbox, the contacts and the tasks have theirs here too.
 */
export type FileChange =
  | 'copy'
  | 'move'
  | 'replace'
  | 'bring'
  | 'endLink'
  | 'invite'
  | 'changeEvent'
  | 'cancelEvent'
  | 'cancelSeries'
  | 'acceptInvite'
  | 'tentativeInvite'
  | 'declineInvite'
  | 'fileMail'
  | 'officeOn'
  | 'officeOff'
  | 'officeChange'
  | 'changeContact'
  | 'saveTask'
  | 'saveTasks';

interface Words {
  button: string;
  /** The button that changes nothing, where it is not "Don't". */
  other?: string;
  running: string;
  not: string;
  /** A `#` in the title stands for how many there are. */
  done: { title: string; detail: string };
  /** Where to look when it is not certain what became of it, for what is no file. */
  look?: string;
}

const CANCELLED = 'Microsoft accepted it, and moves it to Deleted Items. That does not mean that everybody on it has heard of it.';
/** The three answers to an invitation differ in their button alone. */
const answerWords = (button: string, more = ''): Words => ({
  button,
  running: 'Being sent now',
  not: 'Nothing was changed',
  done: { title: 'Answer sent', detail: `Microsoft accepted it. That does not mean it was delivered.${more}` },
  look: 'the calendar',
});

/** One task or several, which differ in the title at the end alone. */
const taskWords = (title: string, running: string): Words => ({
  button: 'Save',
  running,
  not: 'Nothing was changed',
  done: { title, detail: 'Microsoft saved it.' },
  look: 'To Do and Planner',
});

const WORDS: Record<FileChange, Words> = {
  invite: {
    button: 'Send',
    other: 'Discard',
    running: 'Being sent now',
    not: 'Nothing was changed',
    done: { title: 'Invite sent', detail: 'Microsoft accepted it. That does not mean it was delivered.' },
    look: 'the calendar',
  },
  changeEvent: {
    button: 'Change',
    running: 'The meeting is being changed now',
    not: 'Nothing was changed',
    done: { title: 'Meeting changed', detail: 'Microsoft saved the change. That does not mean that everybody on it has heard of it.' },
    look: 'the calendar',
  },
  cancelEvent: {
    button: 'Cancel meeting',
    other: 'Keep it',
    running: 'The meeting is being cancelled now',
    not: 'Nothing was changed',
    done: { title: 'Meeting cancelled', detail: CANCELLED },
    look: 'the calendar',
  },
  cancelSeries: {
    button: 'Cancel series',
    other: 'Keep it',
    running: 'The series is being cancelled now',
    not: 'Nothing was changed',
    done: { title: 'Series cancelled', detail: CANCELLED },
    look: 'the calendar',
  },
  acceptInvite: answerWords('Accept'),
  tentativeInvite: answerWords('Tentative'),
  declineInvite: answerWords('Decline', ' The event may be gone from the calendar.'),
  fileMail: {
    button: 'Move',
    running: 'Being moved now',
    not: 'Nothing was changed',
    done: { title: '# emails moved', detail: 'They are in the folder.' },
    look: 'the mail folders',
  },
  officeOn: {
    button: 'Turn on',
    running: 'Being turned on now',
    not: 'Nothing was changed',
    done: { title: 'Out-of-office is on', detail: 'Microsoft saved it. It answers from the start to the end that the card showed.' },
    look: 'the automatic replies in Outlook',
  },
  officeOff: {
    button: 'Turn off',
    other: 'Keep it',
    running: 'Being turned off now',
    not: 'Nothing was changed',
    done: { title: 'Out-of-office is off', detail: 'Microsoft saved it.' },
    look: 'the automatic replies in Outlook',
  },
  officeChange: {
    button: 'Change',
    other: 'Keep it',
    running: 'Being changed now',
    not: 'Nothing was changed',
    done: { title: 'Out-of-office is changed', detail: 'Microsoft saved it. It stays off.' },
    look: 'the automatic replies in Outlook',
  },
  changeContact: {
    button: 'Change',
    running: 'The contact is being changed now',
    not: 'Nothing was changed',
    done: { title: 'Contact changed', detail: 'Microsoft saved the change.' },
    look: 'the contact in Outlook',
  },
  saveTask: taskWords('Task saved', 'The task is being saved now'),
  saveTasks: taskWords('# tasks saved', 'The tasks are being saved now'),
  copy: {
    button: 'Copy',
    running: 'Being copied now',
    not: 'Not copied',
    done: { title: 'Being copied', detail: 'Microsoft makes the copy in its own time. It is finished when it is in the folder.' },
  },
  // From another account. Microsoft has no copy between two, so the connector makes it.
  bring: {
    button: 'Copy',
    running: 'Being copied now',
    not: 'Not copied',
    done: { title: 'Being copied', detail: 'The connector copies one file after the other. Each is finished when it is in the folder, and Claude can ask what became of them.' },
  },
  move: { button: 'Move', running: 'Being moved now', not: 'Not moved', done: { title: 'Moved', detail: 'It is in the new folder.' } },
  replace: {
    button: 'Replace',
    running: 'Being replaced now',
    not: 'Not replaced',
    done: { title: 'Replaced', detail: 'The file has the new content. Its earlier version is in its version history at Microsoft.' },
  },
  endLink: {
    button: 'End link',
    running: 'The link is being ended now',
    not: 'Link not ended',
    done: { title: 'Link ended', detail: 'The file can no longer be opened with it. Whoever can open the file in another way still can.' },
  },
};

export const fileButtons = (change: FileChange) => ({ send: WORDS[change].button, discard: WORDS[change].other ?? "Don't" });
/** Whether it is a message to somebody, whose text the card shows. */
export const isMessage = (change: FileChange) => change === 'invite';
/** Undefined for files. */
export const whereToLook = (change: FileChange) => WORDS[change].look;
export const runningTitle = (change: FileChange) => WORDS[change].running;

/** For a card that an earlier version of its page asked for. */
export const OUTDATED_TITLE = 'This card is an earlier version';
/** It follows what was not done. */
export const OUTDATED =
  "Claude's app drew an earlier version of this card, which may not show everything. Ask Claude to do it again: you then get a page to approve it on.";

/** What the card says once it no longer waits. `count` is how many items it was about, where its title says so. */
export function fileCardEnd(change: FileChange, state: string, count = 0): { title: string; detail: string } {
  const { button, not, done, look = change === 'endLink' ? 'who can open the file' : 'the files and the folder' } = WORDS[change];
  const again = 'Nothing was done. Ask Claude for a new card if you still want it.';
  switch (state) {
    case 'sent':
      return { ...done, title: done.title.replace('#', String(count)) };
    case 'sending':
      return { title: 'Not finished', detail: `${button} had started, and it is not certain that it finished. Look at ${look} before you try again.` };
    case 'discarded':
      return { title: not, detail: 'Nothing was done.' };
    case 'replaced':
      return { title: 'Not this card', detail: 'Claude made a newer card for this. Nothing was done from this one.' };
    case 'expired':
      return { title: 'Expired', detail: again };
    case 'outdated':
      return { title: OUTDATED_TITLE, detail: `Nothing was done. ${OUTDATED}` };
    default:
      return { title: not, detail: again };
  }
}

/** What Claude is told, in place of the words for an email. */
export const FILES_WAITING =
  'A card is waiting for the person in this chat, with everything that would be done. Nothing was done yet. Only the person may press its buttons: never press them yourself, and do not do this another way. If the person sees no card, tell them that this app cannot show it.';
export const FILES_CHANGED = 'This is no longer exactly what the card showed. Nothing was done. It needs a new card.';
export const FILES_DECLINED = 'Nothing was done. Do not ask again unless the person says so.';
/** On a copy without the card. Its settings do not let it start with such a tool, so this is for safety alone. */
export const CARD_ONLY = 'This tool works only on a copy with the approval card, and this copy has none. Nothing was done.';

/**
 * The connector's own words about a card, for an app that gets a link to the approval page in its place. Never for
 * anything that came from Microsoft or from Claude.
 */
export const onThePage = (own: string) =>
  own
    .replace(/(?<=only prepares it: )(a card in the chat|nothing)/, (start) => `the answer has a link to a page of this connector, which you give the person. ${start === 'nothing' ? 'Nothing' : 'The page'}`)
    .replace(/\bcard\b/g, 'page');
/** The same for another tool that only names one of those. */
export const namesThePage = (own: string) => own.replaceAll('on a card', 'on a page of this connector');
