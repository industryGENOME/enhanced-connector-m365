import type { LinkedAccount } from '../accounts/store.js';
import { onOneLine } from '../guardrails/untrusted.js';
import { ToolFailure, type ReadTool } from '../tools.js';
import { dayOf, problemWithPart, repeatsOf } from './calendar.js';
import { clockIn } from './create-event.js';
import { fewAtATime } from './drive.js';
import { fold, MAX_WORDS, wordsIn } from './find-contacts.js';
import { GraphError, reasonOf, type GraphClient } from './graph.js';
import { problemWithListId, problemWithPlanId, problemWithTaskId, takesOnly } from './input.js';
import { listMessages } from './mail.js';
import {
  ASSIGNED_PATH,
  columnNameOf,
  columnPath,
  detailsPath,
  isPlanTaskDone,
  planDayIn,
  planDayShown,
  planNotesOf,
  planPath,
  PLANS_PATH,
  planStatusOf,
  planStepsOf,
  planTaskPath,
  priorityOf,
  readPlanItem,
  whoHasItByName,
} from './plans.js';
import { partsOf } from './read-mail.js';
import {
  byDay,
  dayIn,
  dayShown,
  importanceOf,
  isDone,
  isOnlyTicked,
  itemIdOf,
  listNameOf,
  listPath,
  LISTS_PATH,
  notesOf,
  problemWithTaskAccount,
  problemWithZone,
  readItem,
  readSteps,
  reminderIn,
  sharedOf,
  statusOf,
  stepTextOf,
  TASK_PERMISSIONS,
  taskPath,
  tasksPath,
  titleOf,
  ZONE_INPUT,
  type Clock,
  type Item,
} from './tasks.js';
import { MAX_COUNT, MOST_TEXT, problemWithCount } from './teams.js';

// How much one call goes through. Our own choice of number.
const MOST_LISTS = 40;
const PAGE_SIZE = 100;
const MOST_PAGES_OF_A_LIST = 40;
/** From this many further pages on, all lists together, no list goes on to its next one. */
const MOST_PAGES = 60;
/** The lists that are looked through at the same time, which is as many as the mailbox takes. */
const AT_ONCE = 3;

interface Found {
  task: Item;
  /** Undefined for one in Planner. */
  list?: Item;
  due: string | null | undefined;
}

interface Wish {
  list_id?: string;
  words?: string;
  due_from?: string;
  due_to?: string;
  include_done?: boolean;
  count?: number;
  time_zone?: string;
}
const NAMES = ['list_id', 'words', 'due_from', 'due_to', 'include_done', 'count', 'time_zone'];

const reminderShown = (task: Item, zone: string | undefined, clock: Clock | undefined) => {
  const at = reminderIn(task, clock);
  return at === null ? 'none' : at === undefined ? 'yes, its time is not known' : `${at} (${clock ? zone : 'UTC'})`;
};

const describeList = (list: Item, number: number) =>
  [
    `List ${number}: ${listNameOf(list)}`,
    `Shared: ${sharedOf(list)}`,
    ...(isOnlyTicked(list) ? ['For flagged emails, or of a kind that is not known: its tasks can only be ticked off'] : []),
    `List ID: ${onOneLine(itemIdOf(list))}`,
  ].join('\n');

/** The same for one in Planner. `plans` has the plans by their IDs, as far as Microsoft gives them. */
function describePlanned({ task, due }: Found, number: number, plans: ReadonlyMap<unknown, Item>, clock: Clock | undefined): string {
  const plan = plans.get(task.planId);
  return [
    `Task ${number}: ${titleOf(task)}`,
    `In Planner, in the plan: ${plan ? titleOf(plan) : '(name not given)'}`,
    `Plan ID: ${typeof task.planId === 'string' ? onOneLine(task.planId) : 'not given'}`,
    ...(due === null ? [] : [`Due: ${planDayShown(task.dueDateTime, clock)}`]),
    ...(planStatusOf(task) === 'open' ? [] : [`Status: ${planStatusOf(task)}`]),
    ...(priorityOf(task) === 'medium' ? [] : [`Priority: ${priorityOf(task)}`]),
    `Task ID: ${onOneLine(itemIdOf(task))}`,
  ].join('\n');
}

/** A task in the list of them. What is as usual is left out. */
function describeTask({ task, due }: Found, list: Item, number: number, listNumber: number, zone: string | undefined, clock: Clock | undefined): string {
  return [
    `Task ${number}: ${titleOf(task)}`,
    `In list ${listNumber}: ${listNameOf(list)}`,
    ...(due === null ? [] : [`Due: ${dayShown(task.dueDateTime, clock)}`]),
    ...(reminderIn(task, clock) === null ? [] : [`Reminder: ${reminderShown(task, zone, clock)}`]),
    ...(statusOf(task) === 'open' ? [] : [`Status: ${statusOf(task)}`]),
    ...(importanceOf(task) === 'normal' ? [] : [`Importance: ${importanceOf(task)}`]),
    ...(task.recurrence ? [`Repeats: ${repeatsOf(task)}`] : []),
    ...(notesOf(task) ? ['Notes: yes'] : []),
    `Task ID: ${onOneLine(itemIdOf(task))}`,
  ].join('\n');
}

/** cec_list_tasks. It exists only on a copy where the tools for tasks are switched on: see `createApp`. */
export function listTasksTool(graph: GraphClient): ReadTool {
  /** The tasks of these lists. `isCut` says that Microsoft has more of them than were looked through. */
  async function tasksOf(pass: string, lists: readonly Item[], withDone: boolean): Promise<{ found: { task: Item; list: Item }[]; isCut: boolean }> {
    let pages = 0;
    let takesFilter = !withDone;
    const read = (list: Item, isFiltered: boolean) =>
      listMessages(graph, pass, `${tasksPath(itemIdOf(list))}?$top=${PAGE_SIZE}${isFiltered ? `&$filter=${encodeURIComponent("status ne 'completed'")}` : ''}`, {
        what: 'tasks',
        maxPages: MOST_PAGES_OF_A_LIST,
        isEnough: () => (pages += 1) > MOST_PAGES,
      });
    const all = await fewAtATime(
      lists,
      async (list) => {
        try {
          if (takesFilter) return { list, ...(await read(list, true)) };
        } catch (error) {
          // Which filters To Do takes is not known. Without one the done ones are left out here.
          if (!(error instanceof GraphError && error.status === 400)) throw error;
          takesFilter = false;
        }
        return { list, ...(await read(list, false)) };
      },
      AT_ONCE,
    );
    return {
      found: all.flatMap(({ list, messages }) => messages.filter((task) => withDone || !isDone(task)).map((task) => ({ task, list }))),
      isCut: all.some(({ isCut }) => isCut),
    };
  }

  /** The tasks in Planner that the account has, or that Planner did not give them, which must not hide those of To Do. */
  async function plannedOf(pass: string, withDone: boolean): Promise<{ tasks: Item[]; isCut: boolean; isMissing?: true }> {
    try {
      const { messages, isCut } = await listMessages(graph, pass, ASSIGNED_PATH, { what: 'tasks in Planner' });
      return { tasks: messages.filter((task) => withDone || !isPlanTaskDone(task)), isCut };
    } catch (error) {
      console.error(`The tasks in Planner were not given: ${reasonOf(error)}`);
      return { tasks: [], isCut: false, isMissing: true };
    }
  }

  /** The plans by their IDs, for their names alone, without which the tasks are given all the same. */
  async function plansOf(pass: string): Promise<Map<unknown, Item>> {
    try {
      const { messages } = await listMessages(graph, pass, PLANS_PATH, { what: 'plans' });
      return new Map(messages.map((plan) => [plan.id, plan]));
    } catch (error) {
      console.error(`The names of plans were not given: ${reasonOf(error)}`);
      return new Map();
    }
  }

  return {
    kind: 'read',
    name: 'cec_list_tasks',
    title: 'Tasks: list',
    description: `Lists the tasks of one linked work account in To Do and Planner. Of To Do it gives all lists with their tasks, of Planner the tasks that the account has. It gives the title, due day and place of each task, and in To Do the reminder and importance, the earliest due first, with the IDs for cec_read_task, cec_save_tasks and cec_save_shared_tasks. It says of each list whether it is shared. Only open tasks are given, unless done ones are asked for, at most ${MAX_COUNT}. Of a plan in Planner cec_list_plans gives all tasks. Changes nothing.`,
    input: {
      list_id: { type: 'string', description: 'Only the tasks of this To Do list: its ID exactly as this tool gives it. All lists and Planner if not given.' },
      words: { type: 'string', maxLength: MAX_WORDS, description: 'Words, or parts of words, that must all be in the title or the notes. Of a task in Planner only the title is looked at.' },
      due_from: { type: 'string', description: 'Only tasks due on this day or later, as YYYY-MM-DD.' },
      due_to: { type: 'string', description: 'Only tasks due on this day or earlier, as YYYY-MM-DD.' },
      include_done: { type: 'boolean', description: 'True for the done ones as well.' },
      count: { type: 'integer', minimum: 1, maximum: MAX_COUNT, description: `How many tasks to give. ${MAX_COUNT} if not given.` },
      time_zone: { ...ZONE_INPUT, description: `${ZONE_INPUT.description} Without it reminders are in UTC.` },
    },
    problemWith(args, account) {
      const problem = problemWithTaskAccount(account);
      if (problem !== undefined) return problem;
      if (Object.keys(args).some((name) => !NAMES.includes(name))) return takesOnly(['alias', ...NAMES], true);
      const { list_id: listId, words, due_from: from, due_to: to, include_done: withDone, count, time_zone: zone } = args;
      if (listId !== undefined) {
        const wrong = problemWithListId(listId);
        if (wrong !== undefined) return wrong;
      }
      if (words !== undefined && (typeof words !== 'string' || words.length > MAX_WORDS || wordsIn(words).length === 0)) {
        return `"words" must be text of at most ${MAX_WORDS} characters, with a letter or a number in it.`;
      }
      if ([from, to].some((day) => day !== undefined && dayOf(day) === undefined)) return '"due_from" and "due_to" must be real days written as YYYY-MM-DD.';
      if (from !== undefined && to !== undefined && String(to) < String(from)) return '"due_to" must not be before "due_from".';
      if (withDone !== undefined && typeof withDone !== 'boolean') return '"include_done" must be true or false.';
      return problemWithCount(count) ?? problemWithZone(zone);
    },

    async read(account, args, personId) {
      const { list_id: listId, words, due_from: from, due_to: to, include_done: withDone = false, count = MAX_COUNT, time_zone: zone } = args as Wish;
      const clock = clockIn(zone);
      const pass = await graph.passFor(personId, account, TASK_PERMISSIONS, 'Nothing was read.');
      try {
        let lists: Item[];
        let hasMoreLists = false;
        if (listId === undefined) {
          const all = await listMessages(graph, pass, LISTS_PATH, { what: 'lists of tasks', isEnough: (soFar) => soFar.length > MOST_LISTS });
          lists = all.messages.slice(0, MOST_LISTS);
          hasMoreLists = all.isCut || all.messages.length > MOST_LISTS;
        } else {
          const list = await readItem(graph, pass, listPath(listId));
          if (!list) return { refused: `There is no list with this ID in To Do of "${account.alias}".` };
          lists = [list];
        }
        const [{ found: inTodo, isCut: isTodoCut }, planned] = await Promise.all([
          tasksOf(pass, lists, withDone),
          listId === undefined ? plannedOf(pass, withDone) : { tasks: [], isCut: false, isMissing: undefined },
        ]);
        const isCut = isTodoCut || planned.isCut;
        const all: Found[] = [
          ...inTodo.map((each) => ({ ...each, due: dayIn(each.task.dueDateTime, clock) })),
          ...planned.tasks.map((task) => ({ task, due: planDayIn(task.dueDateTime, clock) })),
        ];
        const wanted = wordsIn(words ?? '');
        const found = all
          .filter(({ task, list, due }) => {
            const text = wanted.length > 0 ? fold(`${titleOf(task)}\n${list ? notesOf(task) : ''}`) : '';
            const isInTime = (from === undefined && to === undefined) || (typeof due === 'string' && due >= (from ?? '') && due <= (to ?? '9999'));
            return isInTime && wanted.every((word) => text.includes(word));
          })
          .sort(byDay);
        const plans = found.slice(0, count).some(({ list }) => !list) ? await plansOf(pass) : new Map<unknown, Item>();
        // Each list once, with a number that its tasks name. Those with a task that is given come first.
        const givenLists: Item[] = [];
        const listTexts: string[] = [];
        const taskTexts: string[] = [];
        let room = MOST_TEXT;
        const given: Found[] = [];
        for (const each of found.slice(0, count)) {
          const { list } = each;
          const isNew = list !== undefined && !givenLists.includes(list);
          const listNumber = isNew || !list ? givenLists.length + 1 : givenLists.indexOf(list) + 1;
          const listText = isNew ? describeList(list, listNumber) : '';
          const text = list ? describeTask(each, list, given.length + 1, listNumber, zone, clock) : describePlanned(each, given.length + 1, plans, clock);
          room -= listText.length + text.length + 4;
          if (given.length > 0 && room < 0) break;
          if (isNew) {
            givenLists.push(list);
            listTexts.push(listText);
          }
          given.push(each);
          taskTexts.push(text);
        }
        for (const list of lists.filter((each) => !givenLists.includes(each))) {
          const text = describeList(list, givenLists.length + 1);
          room -= text.length + 2;
          if (room < 0) break;
          givenLists.push(list);
          listTexts.push(text);
        }
        const kind = withDone ? '' : 'open ';
        const left = lists.length - givenLists.length;
        const numberOf = (tasks: readonly Found[], none: string) => `${tasks.length || none} ${kind}task${tasks.length === 1 ? '' : 's'}`;
        const ofPlanner = listId === undefined && !planned.isMissing ? `, and ${numberOf(given.filter(({ list }) => !list), 'no')} in Planner that this account has` : '';
        const own = [
          `${numberOf(given.filter(({ list }) => list), 'No')} and ${givenLists.length} list${givenLists.length === 1 ? '' : 's'} in To Do of "${account.alias}"${ofPlanner}, the earliest due first.`,
          ...(planned.isMissing ? ['Planner did not give its tasks, so they are missing here.'] : []),
          ...(wanted.length > 0 && ofPlanner ? ['The words were looked for in titles and notes, but the notes of tasks in Planner were not looked through.'] : []),
          ...(found.length > given.length ? [`${found.length} were found, and the others are not given here: narrow it by list, words or days.`] : []),
          ...(left > 0 ? [`${left} more list${left === 1 ? ' is' : 's are'} not given here: ask with a lower "count" to see ${left === 1 ? 'it' : 'them'}.`] : []),
          ...(isCut || hasMoreLists ? ['There are too many to look through, so some may be missing.'] : []),
        ];
        return {
          itemIds: given.map(({ task }) => itemIdOf(task)),
          text: own.join(' '),
          ...(givenLists.length + given.length > 0 ? { microsoftText: [...listTexts, ...taskTexts].join('\n\n') } : {}),
        };
      } catch (error) {
        throw new ToolFailure('Microsoft did not give the tasks. Nothing was changed.', reasonOf(error));
      }
    },
  };
}

/** One task as it is opened: what it is, and its checklist and notes. */
interface Opened {
  id: string;
  head: string[];
  steps: { isChecked: boolean; text: string }[];
  notes: string;
}

/** cec_read_task. It is there where cec_list_tasks is. */
export function readTaskTool(graph: GraphClient): ReadTool {
  async function openPlanned(pass: string, personId: string, account: LinkedAccount, planId: string, taskId: string, clock: Clock | undefined): Promise<Opened | undefined> {
    const task = await readPlanItem(graph, pass, planTaskPath(taskId));
    if (!task || task.planId !== planId) return undefined;
    const [plan, details, column, who] = await Promise.all([
      readPlanItem(graph, pass, planPath(planId)),
      readPlanItem(graph, pass, detailsPath(taskId)),
      typeof task.bucketId === 'string' && task.bucketId ? readPlanItem(graph, pass, columnPath(task.bucketId)) : undefined,
      whoHasItByName(graph, personId, account, task),
    ]);
    if (!details) throw new GraphError('Microsoft Graph gave no notes and checklist for a task');
    const { referenceCount: links } = task;
    return {
      id: itemIdOf(task),
      head: [
        `Task: ${titleOf(task)}`,
        `In Planner, in the plan: ${plan ? titleOf(plan) : '(name not given)'}`,
        `Column: ${column ? columnNameOf(column) : 'not known'}`,
        `Status: ${planStatusOf(task)}`,
        `Due: ${planDayShown(task.dueDateTime, clock)}`,
        `Start: ${planDayShown(task.startDateTime, clock)}`,
        `Priority: ${priorityOf(task)}`,
        `Who has it: ${who}`,
        `Repeats: ${task.recurrence ? 'yes' : 'no'}`,
        `Files and links: ${links === 0 ? 'none' : typeof links === 'number' ? `${links}, and they are not read here` : 'not known'}`,
        `Task ID: ${onOneLine(itemIdOf(task))}`,
        `Plan ID: ${onOneLine(planId)}`,
      ],
      steps: planStepsOf(details),
      notes: planNotesOf(details),
    };
  }

  async function openTodo(pass: string, listId: string, taskId: string, zone: string | undefined, clock: Clock | undefined): Promise<Opened | undefined> {
    const [list, task] = await Promise.all([readItem(graph, pass, listPath(listId)), readItem(graph, pass, taskPath(listId, taskId))]);
    if (!list || !task) return undefined;
    const steps = await readSteps(graph, pass, listId, taskId);
    return {
      id: itemIdOf(task),
      head: [
        `Task: ${titleOf(task)}`,
        `In list: ${listNameOf(list)}`,
        `Shared: ${sharedOf(list)}`,
        `Status: ${statusOf(task)}`,
        `Due: ${dayShown(task.dueDateTime, clock)}`,
        `Start: ${dayShown(task.startDateTime, clock)}`,
        `Reminder: ${reminderShown(task, zone, clock)}`,
        `Importance: ${importanceOf(task)}`,
        `Repeats: ${task.recurrence ? repeatsOf(task) : 'no'}`,
        `Files: ${task.hasAttachments === false ? 'none' : task.hasAttachments === true ? 'yes, and they are not read here' : 'not known'}`,
        `Task ID: ${onOneLine(itemIdOf(task))}`,
        `List ID: ${onOneLine(itemIdOf(list))}`,
      ],
      steps: steps.map((step) => ({ isChecked: step.isChecked === true, text: stepTextOf(step) })),
      notes: notesOf(task),
    };
  }

  return {
    kind: 'read',
    name: 'cec_read_task',
    title: 'Tasks: read a task',
    description:
      'Opens one task in To Do or Planner of a linked work account. It gives the title, list or plan, status, due day, start, how it repeats, its checklist and its notes as plain text, in To Do also reminder and importance, and in Planner column, priority and who has it. A long text comes in parts. It opens no file and no link. Changes nothing.',
    input: {
      list_id: { type: 'string', description: 'For a task in To Do: the ID of its list, exactly as cec_list_tasks gives it.' },
      plan_id: { type: 'string', description: 'For a task in Planner, in place of "list_id": the ID of its plan, exactly as cec_list_tasks or cec_list_plans gives it.' },
      task_id: { type: 'string', description: 'The ID of the task, exactly as cec_list_tasks or cec_list_plans gives it.' },
      part: { type: 'integer', minimum: 1, description: 'Which part of a long text. The first if not given.' },
      time_zone: { ...ZONE_INPUT, description: `${ZONE_INPUT.description} Without it the reminder is in UTC.` },
    },
    required: ['task_id'],
    problemWith({ list_id: listId, plan_id: planId, task_id: taskId, part, time_zone: zone, ...others }, account) {
      const problem = problemWithTaskAccount(account);
      if (problem !== undefined) return problem;
      if (Object.keys(others).length > 0) return takesOnly(['alias', 'list_id', 'plan_id', 'task_id', 'part', 'time_zone'], true);
      if ((listId === undefined) === (planId === undefined)) return 'Give either "list_id", for a task in To Do, or "plan_id", for one in Planner.';
      return (planId === undefined ? problemWithListId(listId) : problemWithPlanId(planId)) ?? problemWithTaskId(taskId) ?? problemWithPart(part) ?? problemWithZone(zone);
    },

    async read(account, args, personId) {
      const { list_id: listId, plan_id: planId, task_id: taskId, part = 1, time_zone: zone } = args as { list_id?: string; plan_id?: string; task_id: string; part?: number; time_zone?: string };
      const where = planId === undefined ? 'To Do' : 'Planner';
      const clock = clockIn(zone);
      const pass = await graph.passFor(personId, account, TASK_PERMISSIONS, 'Nothing was read.');
      try {
        const task = planId === undefined ? await openTodo(pass, String(listId), taskId, zone, clock) : await openPlanned(pass, personId, account, planId, taskId, clock);
        if (!task) return { refused: `There is no task with this ID in this ${planId === undefined ? 'list' : 'plan'} in ${where} of "${account.alias}".` };
        const { steps, notes } = task;
        const head = task.head.join('\n');
        // The checklist first, on a line each, so that nothing in the notes can pass for one of its items.
        const text = [
          'Checklist:',
          ...(steps.length > 0 ? steps.map((step) => `[${step.isChecked ? 'x' : ' '}] ${onOneLine(step.text)}`) : ['(none)']),
          '',
          'Notes:',
          notes || '(none)',
        ].join('\n');
        const parts = partsOf([{ head, text }], '');
        const microsoftText = parts[part - 1];
        if (microsoftText === undefined) return { refused: parts.length === 1 ? 'There is only 1 part.' : `There are only ${parts.length} parts.` };
        const next = part < parts.length ? ` Call again with part ${part + 1} for the next.` : '';
        const which = parts.length === 1 ? '' : ` Part ${part} of ${parts.length}.${next}`;
        return { itemIds: [task.id], text: `1 task in ${where} of "${account.alias}".${which}`, microsoftText };
      } catch (error) {
        throw new ToolFailure('Microsoft did not give the task. Nothing was changed.', reasonOf(error));
      }
    },
  };
}
