import { onOneLine } from '../guardrails/untrusted.js';
import { ToolFailure, type ReadTool } from '../tools.js';
import { reasonOf, type GraphClient } from './graph.js';
import { problemWithPlanId, takesOnly } from './input.js';
import { listMessages } from './mail.js';
import {
  columnNameOf,
  isPlanTaskDone,
  PLAN_PERMISSIONS,
  planDayIn,
  planDayShown,
  planPath,
  PLANS_PATH,
  planStatusOf,
  priorityOf,
  readColumns,
  readPlanItem,
  whoHasIt,
} from './plans.js';
import { byDay, itemIdOf, problemWithTaskAccount, titleOf, type Item } from './tasks.js';
import { MAX_COUNT, MOST_TEXT, problemWithCount } from './teams.js';

const NAMES = ['plan_id', 'include_done', 'count'];

const describePlan = (plan: Item, index: number) => [`Plan ${index + 1}: ${titleOf(plan)}`, `Plan ID: ${onOneLine(itemIdOf(plan))}`].join('\n');
const describeColumn = (column: Item, index: number) => [`Column ${index + 1}: ${columnNameOf(column)}`, `Column ID: ${onOneLine(itemIdOf(column))}`].join('\n');

/** As many of them, from the first on, as there is room for. */
function thatFit(blocks: readonly string[], room: number): string[] {
  let left = room;
  const end = blocks.findIndex((block) => (left -= block.length + 2) < 0);
  return end < 0 ? [...blocks] : blocks.slice(0, end);
}

/** cec_list_plans. It exists only on a copy where the tools for tasks are switched on: see `createApp`. */
export function listPlansTool(graph: GraphClient): ReadTool {
  return {
    kind: 'read',
    name: 'cec_list_plans',
    title: 'Tasks: list plans',
    description: `Lists the basic plans in Planner of one linked work account, or the columns and tasks of one plan. It gives the title, column, due day, status and priority of each task and how many people have it, the earliest due first, with the IDs for cec_read_task and cec_save_shared_tasks. Only open tasks are given, unless done ones are asked for, at most ${MAX_COUNT}. Premium plans cannot be seen. Changes nothing.`,
    input: {
      plan_id: { type: 'string', description: 'The plan to look into: its ID exactly as this tool or cec_list_tasks gives it. Leave it out to list the plans.' },
      include_done: { type: 'boolean', description: 'Only with "plan_id": true for its done tasks as well.' },
      count: { type: 'integer', minimum: 1, maximum: MAX_COUNT, description: `Only with "plan_id": how many of its tasks to give. ${MAX_COUNT} if not given.` },
    },
    problemWith(args, account) {
      const problem = problemWithTaskAccount(account);
      if (problem !== undefined) return problem;
      if (Object.keys(args).some((name) => !NAMES.includes(name))) return takesOnly(['alias', ...NAMES], true);
      const { plan_id: planId, include_done: withDone, count } = args;
      if (planId === undefined) return withDone === undefined && count === undefined ? undefined : '"include_done" and "count" are only for one plan, with its "plan_id".';
      if (withDone !== undefined && typeof withDone !== 'boolean') return '"include_done" must be true or false.';
      return problemWithPlanId(planId) ?? problemWithCount(count);
    },

    async read(account, args, personId) {
      const { plan_id: planId, include_done: withDone = false, count = MAX_COUNT } = args as { plan_id?: string; include_done?: boolean; count?: number };
      const pass = await graph.passFor(personId, account, PLAN_PERMISSIONS, 'Nothing was read.');
      try {
        if (planId === undefined) {
          const { messages: plans, isCut } = await listMessages(graph, pass, PLANS_PATH, { what: 'plans' });
          const given = thatFit(plans.map(describePlan), MOST_TEXT);
          const own = [
            `${plans.length || 'No'} plan${plans.length === 1 ? '' : 's'} in Planner of "${account.alias}".`,
            ...(given.length < plans.length ? [`Only the first ${given.length} fit into one answer.`] : []),
            ...(isCut ? ['There are more, which were not looked at.'] : []),
            'Premium plans cannot be seen here.',
          ];
          return { itemIds: [], text: own.join(' '), ...(given.length > 0 ? { microsoftText: given.join('\n\n') } : {}) };
        }

        const plan = await readPlanItem(graph, pass, planPath(planId));
        if (!plan) return { refused: `Microsoft gives "${account.alias}" no plan with this ID. Premium plans cannot be seen here.` };
        const columns = await readColumns(graph, pass, planId);
        const { messages: all, isCut } = await listMessages(graph, pass, `${planPath(planId)}/tasks`, { what: 'tasks' });
        const found = all
          .filter((task) => withDone || !isPlanTaskDone(task))
          .map((task) => ({ task, due: planDayIn(task.dueDateTime) }))
          .sort(byDay);
        const describeTask = ({ task, due }: (typeof found)[number], index: number) => {
          const at = columns.findIndex(({ id }) => id === task.bucketId);
          const column = columns[at];
          return [
            `Task ${index + 1}: ${titleOf(task)}`,
            `In column ${column ? `${at + 1}: ${columnNameOf(column)}` : 'not known'}`,
            ...(due === null ? [] : [`Due: ${planDayShown(task.dueDateTime)}`]),
            ...(planStatusOf(task) === 'open' ? [] : [`Status: ${planStatusOf(task)}`]),
            ...(priorityOf(task) === 'medium' ? [] : [`Priority: ${priorityOf(task)}`]),
            `Who has it: ${whoHasIt(task, account)}`,
            `Task ID: ${onOneLine(itemIdOf(task))}`,
          ].join('\n');
        };
        const columnTexts = thatFit(columns.map(describeColumn), MOST_TEXT / 2);
        const given = thatFit(found.slice(0, count).map(describeTask), MOST_TEXT - columnTexts.join('\n\n').length);
        const own = [
          `${given.length || 'No'} ${withDone ? '' : 'open '}task${given.length === 1 ? '' : 's'} and ${columnTexts.length} column${columnTexts.length === 1 ? '' : 's'} of this plan in Planner of "${account.alias}", the earliest due first.`,
          ...(columnTexts.length < columns.length ? [`The plan has ${columns.length} columns, and the others are not given here.`] : []),
          ...(given.length < found.length ? [`${found.length} tasks were found, and the others are not given here.`] : []),
          ...(isCut ? ['There are too many to look through, so some may be missing.'] : []),
        ];
        return {
          itemIds: found.slice(0, given.length).map(({ task }) => itemIdOf(task)),
          text: own.join(' '),
          microsoftText: [`Plan: ${titleOf(plan)}\nPlan ID: ${onOneLine(itemIdOf(plan))}`, ...columnTexts, ...given].join('\n\n'),
        };
      } catch (error) {
        throw new ToolFailure('Microsoft did not give the plans. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
