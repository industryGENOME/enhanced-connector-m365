import { randomUUID } from 'node:crypto';
import type { LinkedAccount } from '../accounts/store.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { ToolFailure, type ReadTool, type ToolResult } from '../tools.js';
import { fewAtATime, filePermissions, itemNamed, writeItemId, type ItemId } from './drive.js';
import { reasonOf, type GraphClient } from './graph.js';
import type { SavingWords } from './saving-words.js';

/** Our own choice of number. */
const KEPT_HOURS = 24;

/** Copies that Microsoft was asked for, which it makes in its own time. */
export interface CopyJob {
  folder: ItemId;
  files: readonly { name: string; size: number }[];
}

/** Files that the connector saves itself, so that it knows what became of them. */
export interface SaveJob {
  tell(): ToolResult;
}

type Job = CopyJob | SaveJob;
type Kept = Job & { owner: string; expiresAt: number };

/** One person's one Microsoft account: a job is known to no other. */
const ownerOf = (personId: string, { alias, identity }: LinkedAccount) => JSON.stringify([personId, alias, identity]);

/**
 * What still runs after the answer to Claude. In memory alone, because it holds names of files, which are written
 * nowhere. So after a new start of the app no job is known.
 */
export class FileJobs {
  readonly #jobs = new Map<string, Kept>();

  add(personId: string, account: LinkedAccount, job: Job): string {
    const now = Date.now();
    for (const [id, { expiresAt }] of this.#jobs) if (expiresAt <= now) this.#jobs.delete(id);
    const id = randomUUID();
    this.#jobs.set(id, { ...job, owner: ownerOf(personId, account), expiresAt: now + KEPT_HOURS * 60 * 60_000 });
    return id;
  }

  find(personId: string, account: LinkedAccount, id: string): Job | undefined {
    const job = this.#jobs.get(id);
    return job && job.owner === ownerOf(personId, account) && job.expiresAt > Date.now() ? job : undefined;
  }
}

/** For the answers that begin a job. */
export const askForJob = (id: string) => `Ask cec_file_job with "job" ${id} whether it is finished.`;

const UNKNOWN = `The connector does not know of this job. It forgets each one after ${KEPT_HOURS} hours, and all of them when it starts anew. What it was for may be done all the same: the folder is the place to look, with cec_find_files.`;
const AS_NAMED = 'exactly as the answer that began it named it';

/** cec_file_job. It exists only on a copy that saves files: see `createApp`. */
export function fileJobTool(graph: GraphClient, jobs: FileJobs, { fileJob }: SavingWords): ReadTool {
  return {
    kind: 'read',
    isFileTool: true,
    labels: { openWorldHint: false },
    name: 'cec_file_job',
    title: 'Files: check progress',
    description: fileJob,
    input: { job: { type: 'string', description: `The job, ${AS_NAMED}.` } },
    required: ['job'],
    problemWith({ job, ...others }) {
      if (Object.keys(others).length > 0) return 'This tool takes alias and job only.';
      return typeof job === 'string' && /^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/.test(job) ? undefined : `"job" must be a job ${AS_NAMED}.`;
    },

    async read(account, args, personId) {
      const job = jobs.find(personId, account, String(args.job));
      // Not a refusal: that would say that nothing was done.
      if (!job) return { itemIds: [], text: UNKNOWN };
      if ('tell' in job) return job.tell();
      const { files, folder } = job;
      const pass = await graph.passFor(personId, account, filePermissions(account), 'Nothing was read.');
      try {
        const looks = await fewAtATime(files, async ({ name, size }) => {
          const found = await itemNamed(graph, pass, folder, name);
          if (!found) return { line: `${name}: not there yet` };
          if (!found.file || found.size !== size) return { line: `${name}: something of that name is there, but not with the same size` };
          const id = String(found.id);
          return { id, line: `${name}: there · ID: ${writeItemId({ drive: folder.drive, id })}` };
        });
        const itemIds = looks.flatMap(({ id }) => id ?? []);
        const isOne = files.length === 1;
        const text =
          itemIds.length === files.length
            ? `${isOne ? 'The file is' : `All ${files.length} files are`} in the folder: the copy is finished.`
            : `${itemIds.length} of ${files.length} file${isOne ? '' : 's'} ${itemIds.length === 1 ? 'is' : 'are'} in the folder. Microsoft may still be copying: ask again in a while. The connector is not told when Microsoft gives up on a file, so if one is still missing after an hour, tell the person that it was not copied.`;
        return { itemIds, text, microsoftText: looks.map(({ line }) => onOneLine(line)).join('\n') };
      } catch (error) {
        throw new ToolFailure('Microsoft did not say what is in the folder. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
