import { NO_DISK } from '../temp-files.js';

/** What the tools for saving files say that depends on the other file tools, so that none is named where it is not. */
export interface SavingWords {
  /** What to do for a folder that a file may not be saved into. */
  saveFirst: string;
  /** Why there is no temporary file. */
  noDisk: Record<keyof typeof NO_DISK, string>;
  /** The description of cec_file_job. */
  fileJob: string;
}

const WITH_ALL: SavingWords = {
  saveFirst:
    'Save it in a private folder first. cec_share_files can then copy it there or, for a work account, put its content into another file, once the person approves that on a card.',
  noDisk: NO_DISK,
  fileJob:
    'Tells whether files that were asked for have arrived. Microsoft makes a copy in its own time, so the answer of cec_copy_files, and of a copy approved on a card, names a job. This tool looks in the folder for the finished files, by name and size. For a file from cec_save_file it tells how much of it has arrived and whether it is saved, and for attachments and files from another account which of them are saved. Changes nothing.',
};

const ALONE: SavingWords = {
  saveFirst: 'For any other folder save it in a private one and tell the person, who can move it from there: this connector cannot.',
  noDisk: { ...NO_DISK, unusable: 'The connector has no temporary disk now, and saving a file needs it.' },
  fileJob:
    'Tells whether files that were asked for are saved. For a file from cec_save_file it tells how much of it has arrived and whether it is saved, and for the files of an email which of them are saved. Changes nothing.',
};

/** For a copy with all file tools, or with those for saving alone. */
export const savingWords = (hasAllFileTools: boolean): SavingWords => (hasAllFileTools ? WITH_ALL : ALONE);
