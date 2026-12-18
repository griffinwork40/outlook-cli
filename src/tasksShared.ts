/**
 * Shared Graph types and helpers for `outlook tasks` (Microsoft To Do).
 *
 * To Do lives under `/me/todo` only. There is no delegate/--user model for
 * another user's tasks (the classic `/me/outlook/tasks` API stopped returning
 * data in 2022), so every path here targets the signed-in user.
 *
 * Scope safety: reads accept Tasks.Read or Tasks.ReadWrite; writes require
 * Tasks.ReadWrite. `assertGrantIncludes` is the local, pre-network check
 * (see grantCheck.ts); Graph's own 401/403 remains the authority.
 */

import type { CommandContext } from './command.js';
import { UsageError } from './errors.js';
import { assertGrantIncludes } from './grantCheck.js';
import { collectItems } from './paginate.js';

/** Scopes: reads accept either; writes need ReadWrite. Add-worthy first. */
export const READ_SCOPES: readonly string[] = ['Tasks.Read', 'Tasks.ReadWrite'];
export const WRITE_SCOPES: readonly string[] = ['Tasks.ReadWrite'];

/** Microsoft To Do task status values (taskStatus). */
export const TASK_STATUSES = [
  'notStarted',
  'inProgress',
  'completed',
  'waitingOnOthers',
  'deferred',
] as const;
export type TaskStatus = (typeof TASK_STATUSES)[number];

export const IMPORTANCES = ['low', 'normal', 'high'] as const;
export type TaskImportance = (typeof IMPORTANCES)[number];

/** A Microsoft To Do task list (todoTaskList). */
export interface TodoTaskList {
  id: string;
  displayName: string;
  /** defaultList | flaggedEmails | none */
  wellknownListName?: string;
  isShared?: boolean;
}

/** Graph dateTimeTimeZone. */
export interface DateTimeTimeZone {
  dateTime: string;
  timeZone: string;
}

export interface ItemBody {
  content?: string;
  contentType?: 'text' | 'html';
}

/** A Microsoft To Do task (todoTask) — the fields the CLI reads or sets. */
export interface TodoTask {
  id: string;
  title?: string;
  body?: ItemBody;
  importance?: TaskImportance;
  status?: TaskStatus;
  isReminderOn?: boolean;
  dueDateTime?: DateTimeTimeZone;
  reminderDateTime?: DateTimeTimeZone;
  completedDateTime?: DateTimeTimeZone;
  categories?: string[];
}

/** The local, pre-network scope check for a read. */
export async function assertReadGrant(ctx: CommandContext): Promise<void> {
  await assertGrantIncludes(ctx, READ_SCOPES);
}

/**
 * The local, pre-network scope check for a write. Safe on a --dry-run path:
 * assertGrantIncludes is a no-op when ctx.dryRun, so dry-run prints the request
 * regardless of the cached grant.
 */
export async function assertWriteGrant(ctx: CommandContext): Promise<void> {
  await assertGrantIncludes(ctx, WRITE_SCOPES);
}

const LISTS_PATH = '/me/todo/lists';

/** Fetch every task list, following pagination. */
export async function fetchLists(ctx: CommandContext): Promise<TodoTaskList[]> {
  await assertReadGrant(ctx);
  return collectItems<TodoTaskList>(ctx.client, LISTS_PATH, {
    query: { $select: 'id,displayName,wellknownListName,isShared' },
    all: true,
  });
}

/**
 * Resolve `--list` (a list id OR an exact, case-insensitive display name) to a
 * list id. With the flag absent, returns the default list (wellknownListName
 * === 'defaultList'). No match or an ambiguous (multi) name match is a UsageError
 * that lists the candidates.
 */
export async function resolveListId(ctx: CommandContext): Promise<string> {
  const lists = await fetchLists(ctx);
  if (lists.length === 0) {
    throw new UsageError('No task lists found for this account.');
  }

  const raw = ctx.args.str('list');
  if (raw === undefined) {
    const def = lists.find((l) => l.wellknownListName === 'defaultList');
    if (def === undefined) {
      throw new UsageError(
        `No default task list. Pass --list <id|name>. Candidates: ${listCandidates(lists)}.`,
      );
    }
    return def.id;
  }

  const needle = raw.trim().toLowerCase();
  const byId = lists.filter((l) => l.id === raw.trim());
  if (byId.length === 1) return (byId[0] as TodoTaskList).id;

  const byName = lists.filter((l) => (l.displayName ?? '').toLowerCase() === needle);
  if (byName.length === 1) return (byName[0] as TodoTaskList).id;
  if (byName.length > 1) {
    throw new UsageError(
      `--list "${raw}" matches ${byName.length} lists by name. Use a list id instead. ` +
        `Candidates: ${byName.map((l) => l.id).join(', ')}.`,
    );
  }

  throw new UsageError(
    `No task list matches "${raw}" (by id or exact display name). Candidates: ${listCandidates(lists)}.`,
  );
}

function listCandidates(lists: TodoTaskList[]): string {
  return lists.map((l) => `${l.displayName} (${l.id})`).join(', ');
}

/** Path to a task list's tasks collection. */
export function tasksPath(listId: string): string {
  return `/me/todo/lists/${encodeURIComponent(listId)}/tasks`;
}

/** Path to one task. */
export function taskPath(listId: string, taskId: string): string {
  return `${tasksPath(listId)}/${encodeURIComponent(taskId)}`;
}

const MAX_TOP = 1000;

/** Read --top (default 25), validated. */
export function readTop(ctx: CommandContext): number {
  if (!ctx.args.has('top')) return 25;
  const top = ctx.args.num('top');
  if (top === undefined || !Number.isInteger(top) || top < 1 || top > MAX_TOP) {
    throw new UsageError(`--top must be an integer between 1 and ${MAX_TOP}`);
  }
  return top;
}

/** Read --limit (falls back to `fallback`), validated. */
export function readLimit(ctx: CommandContext, fallback: number): number {
  if (!ctx.args.has('limit')) return fallback;
  const limit = ctx.args.num('limit');
  if (limit === undefined || !Number.isInteger(limit) || limit < 1 || limit > MAX_TOP) {
    throw new UsageError(`--limit must be an integer between 1 and ${MAX_TOP}`);
  }
  return limit;
}