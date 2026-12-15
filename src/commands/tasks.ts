/**
 * `outlook tasks <subcommand>` — Microsoft To Do task lists and tasks via
 * Microsoft Graph v1.0 `/me/todo`.
 *
 * Safety-relevant: every state-changing call goes through `guardMutation`
 * (see tasksWrite.ts), so OUTLOOK_POLICY and --dry-run are enforced in one
 * place. Reads run the local pre-network scope check (`assertReadGrant`); a
 * --dry-run NEVER fails on the scope check (it prints the request regardless of
 * the token). There is no `--user`: Graph To Do has no documented delegate
 * model for another user's tasks, so this command only ever targets `/me`.
 *
 * Subcommand dispatch on positional 0. `list` is the default when absent
 * (contacts precedent). Unknown subcommands are a UsageError listing valid ones.
 */

import { emit, type CommandContext, type CommandSpec } from '../command.js';
import { UsageError } from '../errors.js';
import { collectItems } from '../paginate.js';
import {
  assertReadGrant,
  fetchLists,
  readLimit,
  readTop,
  resolveListId,
  taskPath,
  tasksPath,
  type TodoTask,
} from '../tasksShared.js';
import { renderTask, renderTaskList, renderTasks } from '../tasksRender.js';
import {
  tasksCompleteHandler,
  tasksCreateHandler,
  tasksDeleteHandler,
  tasksUpdateHandler,
} from './tasksWrite.js';

const SUBCOMMANDS = ['lists', 'list', 'get', 'create', 'update', 'complete', 'delete'] as const;

/** Graph status filter for `--status open|completed|all` (open = not completed). */
function statusFilter(status: string): string | undefined {
  switch (status) {
    case 'open':
      return "status ne 'completed'";
    case 'completed':
      return "status eq 'completed'";
    case 'all':
      return undefined;
    default:
      throw new UsageError('--status must be one of: open, completed, all.');
  }
}

async function listsHandler(ctx: CommandContext): Promise<void> {
  const lists = await fetchLists(ctx);
  emit(ctx, lists, () => renderTaskList(lists));
}

async function listHandler(ctx: CommandContext): Promise<void> {
  const listId = await resolveListId(ctx);
  const top = readTop(ctx);
  const all = ctx.args.bool('all');
  const limit = readLimit(ctx, top);

  const query: Record<string, unknown> = {
    $select: 'id,title,status,importance,dueDateTime,reminderDateTime,isReminderOn,body,categories',
    $top: top,
  };
  const statusRaw = ctx.args.str('status') ?? 'open';
  const filter = statusFilter(statusRaw.trim().toLowerCase());
  if (filter !== undefined) query.$filter = filter;

  const tasks = await collectItems<TodoTask>(ctx.client, tasksPath(listId), {
    query,
    limit: all ? undefined : limit,
    all,
  });
  emit(ctx, tasks, () => renderTasks(tasks));
}

async function getHandler(ctx: CommandContext): Promise<void> {
  const id = ctx.args.requirePositional(1, '<taskId>');
  const listId = await resolveListId(ctx);
  await assertReadGrant(ctx);
  const task = await ctx.client.get<TodoTask>(taskPath(listId, id));
  emit(ctx, task, () => renderTask(task));
}

async function tasksHandler(ctx: CommandContext): Promise<void> {
  const subcommand = ctx.args.positionals[0] ?? 'list';
  switch (subcommand) {
    case 'lists':
      return listsHandler(ctx);
    case 'list':
      return listHandler(ctx);
    case 'get':
      return getHandler(ctx);
    case 'create':
      return tasksCreateHandler(ctx);
    case 'update':
      return tasksUpdateHandler(ctx);
    case 'complete':
      return tasksCompleteHandler(ctx);
    case 'delete':
      return tasksDeleteHandler(ctx);
    default:
      throw new UsageError(
        `Unknown "outlook tasks" subcommand: "${subcommand}". Valid subcommands: ${SUBCOMMANDS.join(', ')}.`,
      );
  }
}

export const tasksCommand: CommandSpec = {
  name: 'tasks',
  summary: 'Manage Microsoft To Do task lists and tasks',
  usage:
    'outlook tasks lists\n' +
    '  outlook tasks list [--list <id|name>] [--status open|completed|all] [--top n] [--limit n] [--all]\n' +
    '  outlook tasks get <taskId> [--list <id|name>]\n' +
    '  outlook tasks create --title <t> [--due <YYYY-MM-DD>] [--body <s>] [--importance low|normal|high]\n' +
    '    [--reminder <datetime>] [--timezone <tz>] [--list <id|name>]\n' +
    '  outlook tasks update <taskId> [--title <t>] [--due <YYYY-MM-DD> | --no-due] [--body <s>] [--importance ...]\n' +
    '    [--status notStarted|inProgress|completed|waitingOnOthers|deferred] [--reminder <datetime>] [--list <id|name>]\n' +
    '  outlook tasks complete <taskId> [--list <id|name>]\n' +
    '  outlook tasks delete <taskId> [--list <id|name>]\n' +
    '  --list defaults to your default task list; a --reminder without an offset needs --timezone',
  // true so help documents --dry-run and the CLI does not call it a no-op:
  // create, update, complete and delete all change the mailbox.
  mutating: true,
  handler: tasksHandler,
};