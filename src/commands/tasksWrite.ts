/**
 * Mutating `outlook tasks` subcommands: create, update, complete, delete.
 *
 * Safety-relevant: every state-changing Graph call is wrapped in
 * `guardMutation` (src/command.ts) so --dry-run prints the request and sends
 * nothing, and OUTLOOK_POLICY is enforced at one chokepoint. The write scope
 * check (assertWriteGrant) is a local pre-network guard; it is a no-op under
 * --dry-run (assertGrantIncludes returns immediately when ctx.dryRun), so
 * dry-run prints regardless of the token.
 *
 * Graph To Do v1.0 has no "complete" action; `complete` is a PATCH of
 * status:"completed" (plus completedDateTime). POST/PATCH/DELETE all go through
 * guardMutation; POST is never auto-retried by the client.
 */

import { guardMutation, emit, type CommandContext } from '../command.js';
import { UsageError } from '../errors.js';
import {
  assertWriteGrant,
  IMPORTANCES,
  resolveListId,
  taskPath,
  tasksPath,
  TASK_STATUSES,
  type TaskImportance,
  type TaskStatus,
  type TodoTask,
} from '../tasksShared.js';
import { toDateTimeTimeZone } from '../tasksDates.js';
import { renderTask, renderTaskMutated } from '../tasksRender.js';

/** create/update share this body-building; both target a list's tasks. */
export async function tasksCreateHandler(ctx: CommandContext): Promise<void> {
  const listId = await resolveListId(ctx);
  const body: Record<string, unknown> = { title: ctx.args.require('title') };

  const importance = ctx.args.str('importance');
  if (importance !== undefined) body.importance = parseImportance(importance);

  readDue(ctx, body);

  const bodyContent = ctx.args.str('body');
  if (bodyContent !== undefined) {
    body.body = { content: bodyContent, contentType: 'text' };
  }

  const reminder = ctx.args.str('reminder');
  if (reminder !== undefined) {
    body.reminderDateTime = toDateTimeTimeZone(reminder, ctx.args.str('timezone'), 'reminder');
    body.isReminderOn = true;
  }

  const path = tasksPath(listId);
  const spec = ctx.client.buildSpec('POST', path, body);
  // Write grant check is a real-run concern; --dry-run must print regardless.
  await assertWriteGrant(ctx);
  const created = await guardMutation(ctx, spec, () => ctx.client.post<TodoTask>(path, body));
  if (created === undefined) return; // --dry-run already reported

  emit(ctx, created, () => `${renderTaskMutated(created, 'Created')}\n${renderTask(created)}`);
}

export async function tasksUpdateHandler(ctx: CommandContext): Promise<void> {
  const id = ctx.args.requirePositional(1, '<taskId>');
  const listId = await resolveListId(ctx);
  const body: Record<string, unknown> = {};

  const title = ctx.args.str('title');
  if (title !== undefined) body.title = title;

  const importance = ctx.args.str('importance');
  if (importance !== undefined) body.importance = parseImportance(importance);

  const bodyContent = ctx.args.str('body');
  if (bodyContent !== undefined) body.body = { content: bodyContent, contentType: 'text' };

  const status = ctx.args.str('status');
  if (status !== undefined) body.status = parseStatus(status);

  // --due sets a due date; --no-due clears it (Graph: null removes the value).
  readDue(ctx, body);

  const reminder = ctx.args.str('reminder');
  if (reminder !== undefined) {
    body.reminderDateTime = toDateTimeTimeZone(reminder, ctx.args.str('timezone'), 'reminder');
    body.isReminderOn = true;
  }

  if (Object.keys(body).length === 0) {
    throw new UsageError('outlook tasks update needs at least one field to change.');
  }

  const path = taskPath(listId, id);
  const spec = ctx.client.buildSpec('PATCH', path, body);
  await assertWriteGrant(ctx);
  const updated = await guardMutation(ctx, spec, () => ctx.client.patch<TodoTask>(path, body));
  if (updated === undefined) return;

  emit(ctx, updated, () => `${renderTaskMutated(updated, 'Updated')}\n${renderTask(updated)}`);
}

export async function tasksCompleteHandler(ctx: CommandContext): Promise<void> {
  const id = ctx.args.requirePositional(1, '<taskId>');
  const listId = await resolveListId(ctx);
  // To Do v1.0 has no complete action: PATCH status + completedDateTime (UTC now).
  const body = {
    status: 'completed' satisfies TaskStatus,
    completedDateTime: { dateTime: new Date().toISOString(), timeZone: 'UTC' },
  };

  const path = taskPath(listId, id);
  const spec = ctx.client.buildSpec('PATCH', path, body);
  await assertWriteGrant(ctx);
  const done = await guardMutation(ctx, spec, () => ctx.client.patch<TodoTask>(path, body));
  if (done === undefined) return;

  emit(ctx, done, () => renderTaskMutated(done, 'Completed'));
}

export async function tasksDeleteHandler(ctx: CommandContext): Promise<void> {
  const id = ctx.args.requirePositional(1, '<taskId>');
  const listId = await resolveListId(ctx);
  const path = taskPath(listId, id);
  const spec = ctx.client.buildSpec('DELETE', path);
  await assertWriteGrant(ctx);
  const deleted = await guardMutation(ctx, spec, async () => {
    await ctx.client.del(path);
    return true;
  });
  if (deleted === undefined) return;

  emit(ctx, { deleted: true, id }, () => `Deleted task ${id}.`);
}

/**
 * Apply --due to the create/update body. The parser records `--no-due` as
 * due=false and `--due ""` (or `--due=`) as an empty string; both have no date
 * value, and a flag with no value is never a date — `""` points at --no-due
 * (clearing), `false` IS --no-due, and anything else must be a real datetime
 * or it is a usage error before Graph ever sees it.
 */
function readDue(ctx: CommandContext, body: Record<string, unknown>): void {
  if (!ctx.args.has('due')) return;
  const due = ctx.args.str('due');
  if (due === undefined) {
    body.dueDateTime = null; // --no-due: Graph removes the due date
    return;
  }
  if (due.trim().length === 0) {
    throw new UsageError('--due requires a date value. To clear a due date, use --no-due.');
  }
  body.dueDateTime = toDateTimeTimeZone(due, ctx.args.str('timezone'), 'due');
}

function parseImportance(raw: string): TaskImportance {
  const value = raw.trim().toLowerCase();
  const match = IMPORTANCES.find((i) => i === value);
  if (match === undefined) {
    throw new UsageError(`--importance must be one of: ${IMPORTANCES.join(', ')}.`);
  }
  return match;
}

function parseStatus(raw: string): TaskStatus {
  const value = raw.trim().toLowerCase();
  // Statuses are camelCase (inProgress); match without regard to case and
  // send Graph's own spelling.
  const match = TASK_STATUSES.find((s) => s.toLowerCase() === value);
  if (match === undefined) {
    throw new UsageError(`--status must be one of: ${TASK_STATUSES.join(', ')}.`);
  }
  return match;
}