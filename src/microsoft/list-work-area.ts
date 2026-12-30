import { onOneLine } from '../guardrails/untrusted.js';
import { ToolFailure, type ReadTool } from '../tools.js';
import { filePermissions, filesInWorkArea, WORK_AREA } from './drive.js';
import { reasonOf, type GraphClient } from './graph.js';
import { sizeOf } from './mail.js';

/** Where the folder is missing. The connector never makes it. */
export const noWorkArea = (alias: string) =>
  `There is no folder "${WORK_AREA}" at the top of the OneDrive of "${alias}". The person can create it there; the connector does not.`;

/** cec_list_work_area. It exists only on a copy where sending is switched on: see `createApp`. */
export function listWorkAreaTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    isFileTool: true,
    name: 'cec_list_work_area',
    title: 'Files: list the work area',
    description: `Lists the files in the work area. That is the folder "${WORK_AREA}" at the top of the OneDrive of a linked account. It gives the name, size and date of each file directly in it. The tools that send email can attach a file from there by its name. Changes nothing and opens no file.`,
    input: {},
    problemWith: (args) => (Object.keys(args).length > 0 ? 'This tool takes alias only.' : undefined),

    async read(account, _args, personId) {
      const { alias } = account;
      const pass = await graph.passFor(personId, account, filePermissions(account), 'Nothing was read.');
      try {
        const found = await filesInWorkArea(graph, pass);
        if (!found) return { refused: noWorkArea(alias) };
        const { files, isCut } = found;
        const count = files.length === 0 ? 'There are no files' : `${files.length} file${files.length === 1 ? '' : 's'}`;
        return {
          itemIds: files.map(({ id }) => id),
          text: `${count} directly in "${WORK_AREA}" of "${alias}". Folders inside it are left out.${isCut ? ' There are more than the connector lists.' : ''}`,
          ...(files.length > 0
            ? {
                microsoftText: files
                  .map(({ name, size, changedAt }) => `${onOneLine(name)} · ${sizeOf(size)} · ${typeof changedAt === 'string' ? onOneLine(changedAt) : '(no date)'}`)
                  .join('\n'),
              }
            : {}),
        };
      } catch (error) {
        throw new ToolFailure('Microsoft did not give the list of files. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
