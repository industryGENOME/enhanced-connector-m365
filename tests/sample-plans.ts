import { GRAPH, OBJECT_ID, type OutboundCall } from './helpers.js';
import { samplePerson } from './sample-people.js';

type Fields = Record<string, unknown>;

export interface SamplePlan {
  plan: Fields;
  columns: Fields[];
  tasks: Fields[];
  /** Notes and checklist of each task, by its ID. */
  details: Record<string, Fields>;
}

const COLUMNS = [
  { id: 'todo', name: 'To do' },
  { id: 'doing', name: 'Doing' },
];

export const samplePlan = (id: string, tasks: Fields[] = [], fields: Fields = {}, columns: Fields[] = COLUMNS): SamplePlan => ({
  plan: { '@odata.etag': `W/"${id}"`, id, title: `Sample ${id}`, owner: 'sample-group', container: { containerId: 'sample-group', type: 'group' }, ...fields },
  columns: columns.map((column) => ({ planId: id, orderHint: ' !', ...column })),
  tasks: tasks.map((task) => ({ planId: id, ...task })),
  details: {},
});

export const samplePlanTask = (id: string, fields: Fields = {}): Fields => ({
  '@odata.etag': `W/"${id}-1"`,
  id,
  bucketId: 'todo',
  title: `Sample ${id}`,
  percentComplete: 0,
  priority: 5,
  startDateTime: null,
  dueDateTime: null,
  hasDescription: false,
  referenceCount: 0,
  assignments: {},
  ...fields,
});

/** Notes and a checklist, with their own version. */
export const sampleDetails = (id: string, description = '', steps: Record<string, Fields> = {}): Fields => ({
  '@odata.etag': `W/"${id}-details-1"`,
  id,
  description,
  references: {},
  checklist: Object.fromEntries(Object.entries(steps).map(([key, step]) => [key, { isChecked: false, orderHint: ' !', ...step }])),
});

export const assigned = (...ids: string[]) =>
  Object.fromEntries(ids.map((id) => [id, { '@odata.type': '#microsoft.graph.plannerAssignment', assignedBy: { user: { displayName: null, id: 'x' } }, orderHint: ' !' }]));

/** Changes one as somebody else would, so that Microsoft gives it another version. */
export function changePlanned(item: Fields, fields: Fields) {
  const tag = String(item['@odata.etag']);
  const version = Number(/-(\d+)"$/.exec(tag)?.[1] ?? 0) + 1;
  Object.assign(item, fields, { '@odata.etag': tag.replace(/-\d+"$/, `-${version}"`) });
}

/**
 * Planner's own screen, written from what was seen live and apart from the app's code: a checklist from the highest mark
 * to the lowest, compared character by character. One without a mark comes last, and equal ones stay as they are.
 */
export function onPlannerScreen({ checklist }: Fields): string[] {
  const items = Object.values((checklist ?? {}) as Record<string, { title: string; orderHint?: unknown }>);
  const isMarked = (mark: unknown): mark is string => typeof mark === 'string' && mark !== '';
  const marks = [...new Set(items.map(({ orderHint }) => orderHint).filter(isMarked))].sort().reverse();
  const marked = marks.flatMap((mark) => items.filter(({ orderHint }) => orderHint === mark));
  return [...marked, ...items.filter(({ orderHint }) => !isMarked(orderHint))].map(({ title }) => title);
}

/** A mark of Planner's own between two others. An empty one is no bound on that side. */
function markBetween(low: string, high: string): string {
  let mark = '';
  let isBelow = high === '';
  for (let at = 0; ; at += 1) {
    const from = low.charCodeAt(at) || 0x20;
    const to = isBelow ? 0x7f : high.charCodeAt(at) || 0x20;
    if (to - from > 1) return mark + String.fromCharCode((from + to) >> 1);
    mark += String.fromCharCode(from);
    isBelow ||= to > from;
  }
}

/**
 * The marks that Planner makes of those it is sent, as Microsoft's page says: a wish is the mark before, a space, the mark
 * behind and "!", where either may be empty. It may name a wish of the same request. Undefined where one names neither.
 */
function marksFor(wishes: readonly string[], there: readonly string[]): Map<string, string> | undefined {
  const made = new Map<string, string>();
  const known = (name: string) => (name === '' ? '' : (made.get(name) ?? there.find((mark) => mark === name)));
  const markFor = (wish: string) => {
    if (!wish.endsWith('!')) return undefined;
    for (let at = wish.indexOf(' '); at >= 0; at = wish.indexOf(' ', at + 1)) {
      const [low, high] = [known(wish.slice(0, at)), known(wish.slice(at + 1, -1))];
      if (low !== undefined && high !== undefined) return markBetween(low, high);
    }
    return undefined;
  };
  let left = [...new Set(wishes)];
  while (left.length > 0) {
    const next = left.find((wish) => markFor(wish) !== undefined);
    if (next === undefined) return undefined;
    made.set(next, markFor(next) ?? '');
    left = left.filter((wish) => wish !== next);
  }
  return made;
}

const marksIn = (checklist: unknown) =>
  Object.values((checklist ?? {}) as Record<string, Fields | null>).flatMap((step) => (typeof step?.orderHint === 'string' && step.orderHint ? [step.orderHint] : []));

/** Somebody types a new item below all others on Planner's own screen. */
export function typeOnScreen(details: Fields, title: string) {
  const lowest = marksIn(details.checklist).sort()[0] ?? '';
  const checklist = { ...(details.checklist as Fields), [`typed-${title}`]: { title, isChecked: false, orderHint: markBetween('', lowest) } };
  changePlanned(details, { checklist });
}

/** As Planner merges a map: a null takes one away, and what is not named stays. */
function merged(there: unknown, given: unknown): Fields {
  const all = new Map(Object.entries((there ?? {}) as Fields));
  for (const [key, value] of Object.entries((given ?? {}) as Record<string, Fields | null>)) {
    if (value === null) all.delete(key);
    else all.set(key, { ...(all.get(key) as Fields), ...value });
  }
  return Object.fromEntries(all);
}

export interface SamplePlanner {
  plans?: SamplePlan[];
  /** The directory. */
  people?: Fields[];
  perPage?: number;
  /** Whether Microsoft gives a changed task back, which it does only where it is asked to. */
  givesBack?: boolean;
}

export const ANNA = samplePerson('anna', 'Anna Sample');
export const BEN = samplePerson('ben', 'Ben Sample');
export const GUEST = samplePerson('guest', 'Guest Sample', { userPrincipalName: 'guest_other.test#EXT#@sample.test' });
export const SELF = samplePerson(OBJECT_ID, 'Self Sample', { mail: 'owner@sample.test', userPrincipalName: 'owner@sample.test' });

/** Planner and the directory. Every change needs the version of what it changes, as Microsoft asks for. */
export function plannerStub({ plans = [], people = [ANNA, BEN, GUEST, SELF], perPage = 1000, givesBack = true }: SamplePlanner) {
  let made = 0;
  const none = (status = 404) => Response.json({ error: { code: '', message: 'sample words from Microsoft' } }, { status });
  return ({ method, url, body, headers }: OutboundCall): Response | undefined => {
    if (!url.startsWith(GRAPH)) return undefined;
    const { pathname, searchParams } = new URL(url);
    const path = decodeURIComponent(pathname.slice('/v1.0'.length));
    const paged = (all: unknown[]) => {
      const from = Number(searchParams.get('sample-page') ?? 0);
      const next = new URL(url);
      next.searchParams.set('sample-page', String(from + perPage));
      return Response.json({ value: all.slice(from, from + perPage), ...(from + perPage < all.length ? { '@odata.nextLink': next.href } : {}) });
    };
    if (path === '/users') {
      const address = /^mail eq '(.*)'$/.exec(searchParams.get('$filter') ?? '')?.[1]?.replaceAll("''", "'").toLowerCase();
      return paged(people.filter(({ mail }) => String(mail).toLowerCase() === address));
    }
    const wanted = /^\/users\/([^/]+)$/.exec(path)?.[1];
    if (wanted !== undefined) {
      const found = people.find(({ id, userPrincipalName }) => [id, userPrincipalName].includes(wanted));
      return found ? Response.json(found) : none();
    }
    const all = plans.flatMap(({ tasks }) => tasks);
    if (method === 'GET' && path === '/me/planner/tasks') return paged(all.filter(({ assignments }) => OBJECT_ID in (assignments as object)));
    if (method === 'GET' && path === '/me/planner/plans') return paged(plans.map(({ plan }) => plan));
    const [, kind, id, more] = /^\/planner\/(plans|buckets|tasks)(?:\/([^/]+)(?:\/(\w+))?)?$/.exec(path) ?? [];
    if (kind === 'plans') {
      const found = plans.find(({ plan }) => plan.id === id);
      if (!found) return none(403);
      if (method !== 'GET') return undefined;
      return more === 'buckets' ? paged(found.columns) : more === 'tasks' ? paged(found.tasks) : Response.json(found.plan);
    }
    if (kind === 'buckets') {
      const found = plans.flatMap(({ columns }) => columns).find((column) => column.id === id);
      return method !== 'GET' ? undefined : found ? Response.json(found) : none();
    }
    if (kind !== 'tasks') return undefined;
    if (id === undefined) {
      if (method !== 'POST') return undefined;
      const given = JSON.parse(body) as Fields;
      const place = plans.find(({ plan }) => plan.id === given.planId);
      if (!place?.columns.some((column) => column.id === given.bucketId)) return none(400);
      const task = samplePlanTask(`new-${(made += 1)}`, given);
      place.tasks.push(task);
      return Response.json(task, { status: 201 });
    }
    const place = plans.find(({ tasks }) => tasks.some((task) => task.id === id));
    const task = place?.tasks.find((each) => each.id === id);
    if (!place || !task) return none();
    const item = more === 'details' ? (place.details[id] ??= sampleDetails(id)) : task;
    if (method === 'GET') return Response.json(item);
    if (method !== 'PATCH') return undefined;
    const version = headers.get('if-match');
    if (version === null) return none(400);
    if (version !== item['@odata.etag']) return none(412);
    const given = JSON.parse(body) as Fields;
    if ('checklist' in given) {
      const marks = marksFor(marksIn(given.checklist), marksIn(item.checklist));
      if (!marks) return none(400);
      for (const step of Object.values(given.checklist as Record<string, Fields | null>)) if (step?.orderHint !== undefined) step.orderHint = marks.get(String(step.orderHint));
    }
    for (const name of ['assignments', 'checklist']) if (name in given) given[name] = merged(item[name], given[name]);
    changePlanned(item, given);
    return givesBack && headers.get('prefer')?.includes('return=representation') ? Response.json(item) : new Response(null, { status: 204 });
  };
}
