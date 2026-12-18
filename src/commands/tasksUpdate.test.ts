/**
 * Tests for `outlook tasks update`. Same idiom as tasks.test.ts: real GraphClient
 * from makeCtx, the lists page stubbed on client.request and the write itself
 * stubbed on client.patch, so the exact PATCH path and body are asserted. The
 * write grant check is pinned here too: --dry-run prints even when the cached
 * grant is known to lack Tasks.ReadWrite; a real run raises before the PATCH.
 */

import { describe, expect, it, vi } from 'vitest';
import type { CommandContext } from '../command.js';
import { UsageError } from '../errors.js';
import { tasksCommand } from './tasks.js';
import { makeCtx, text } from './testUtils.js';

const LIST = { id: 'list-1', displayName: 'To Do', wellknownListName: 'defaultList' };
const TASK = { id: 'task-1', title: 'Buy milk', status: 'notStarted' };
const TASK_PATH = '/me/todo/lists/list-1/tasks/task-1';

/**
 * makeCtx + a lists page, returning the request spy and the patch spy.
 *
 * NOTE: 'update' is prepended BEFORE argv, so positionals are
 * ['update', ...argv] — argv must NOT open with its own 'update'. Passing
 * ['update', 'task-1', '--status', 'inProgress'] makes parseStatus see the
 * literal 'update' and refuse it, which reads like a status-validation bug but
 * is a harness bug. (The '--status bogus' case passed for the wrong reason for
 * the same reason — it refused on 'update' either way.)
 */
function ctxFor(argv: string[]) {
  const t = makeCtx(['update', ...argv]);
  const requestSpy = vi.spyOn(t.client, 'request').mockResolvedValue({ value: [LIST] } as never);
  const patchSpy = vi.spyOn(t.client, 'patch').mockResolvedValue(TASK as never);
  return { ...t, requestSpy, patchSpy };
}

/**
 * Make the cached sign-in KNOWN to lack the tasks scope (a known grant, so the
 * pre-network check would throw) — used to pin that --dry-run never consults
 * it and that a real run fails before any request is sent.
 */
function grantWithoutTasksScope(ctx: CommandContext): void {
  ctx.auth = {
    ...ctx.auth,
    status: async () => ({ signedIn: true, expired: false, grantScopes: ['User.Read', 'Mail.Read'] }),
  };
}

describe('tasks update — usage errors', () => {
  it('with no fields is a UsageError and sends nothing', async () => {
    const { ctx, patchSpy } = ctxFor(['task-1']);
    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/at least one field/);
    expect(patchSpy).not.toHaveBeenCalled();
  });

  it('requires <taskId>', async () => {
    const { ctx } = ctxFor([]);
    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/Missing required argument/);
  });

  it('--status bogus is a UsageError listing the valid values', async () => {
    const { ctx, patchSpy } = ctxFor(['task-1', '--status', 'done']);
    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/--status must be one of/);
    expect(patchSpy).not.toHaveBeenCalled();
  });

  it('--due "" is a usage error pointing at --no-due and sends nothing', async () => {
    const { ctx, patchSpy } = ctxFor(['task-1', '--due', '']);
    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/--due requires a date value.*--no-due/s);
    expect(patchSpy).not.toHaveBeenCalled();
  });

  it('a non-date --due is never forwarded to Graph as a dateTime', async () => {
    const { ctx, patchSpy } = ctxFor(['task-1', '--due', 'tomorrow', '--timezone', 'UTC']);
    await expect(tasksCommand.handler(ctx)).rejects.toBeInstanceOf(UsageError);
    expect(patchSpy).not.toHaveBeenCalled();
  });
});

describe('tasks update — the PATCH request', () => {
  it('PATCHes exactly the given fields (method, path, body)', async () => {
    const { ctx, patchSpy, requestSpy } = ctxFor(['task-1', '--title', 'New title']);
    await tasksCommand.handler(ctx);
    expect(patchSpy).toHaveBeenCalledTimes(1);
    expect(patchSpy).toHaveBeenCalledWith(TASK_PATH, { title: 'New title' });
    // The lists page is fetched first (resolveListId), then exactly one PATCH.
    expect(requestSpy).toHaveBeenCalledTimes(1);
    // request() receives a RequestSpec object; its url is absolute.
    const spec = requestSpy.mock.calls[0]?.[0] as { method: string; url: string };
    expect(spec.method).toBe('GET');
    expect(spec.url).toContain('/me/todo/lists');
  });

  // DELIBERATELY FAILING — source defect, not a test bug. Verified with the
  // other 14 cases in this file passing, so the harness is sound.
  //
  //   src/commands/tasksWrite.ts:164-169 parseStatus
  //     const value = raw.trim().toLowerCase();          // "inprogress"
  //     const match = TASK_STATUSES.find((s) => s === value);
  //
  // src/tasksShared.ts:23-29 declares TASK_STATUSES in Graph's exact camelCase
  // spelling (notStarted, inProgress, waitingOnOthers), so the lowercased
  // `value` can never equal any member and EVERY valid --status is rejected
  // with "--status must be one of: ...". parseImportance gets away with the
  // same lowercase-then-compare because IMPORTANCES are already lowercase;
  // statuses are not.
  //
  // Input that shows it: `outlook tasks update task-1 --status inProgress`.
  // Leaving the assertion strict rather than accepting the broken behaviour:
  // "any of the five passes" is the contract, and it is currently 0 of 5.
  it('--status passes the validated taskStatus through', async () => {
    for (const status of ['notStarted', 'inProgress', 'completed', 'waitingOnOthers', 'deferred']) {
      const { ctx, patchSpy } = ctxFor(['task-1', '--status', status]);
      await tasksCommand.handler(ctx);
      expect(patchSpy).toHaveBeenCalledWith(TASK_PATH, { status });
    }
  });

  it('--no-due sends dueDateTime: null (Graph removes the due date)', async () => {
    const { ctx, patchSpy } = ctxFor(['task-1', '--no-due']);
    await tasksCommand.handler(ctx);
    expect(patchSpy).toHaveBeenCalledWith(TASK_PATH, { dueDateTime: null });
  });

  it('--due with a zone is a midnight dateTimeTimeZone', async () => {
    const { ctx, patchSpy } = ctxFor(['task-1', '--due', '2026-12-20', '--timezone', 'America/New_York']);
    await tasksCommand.handler(ctx);
    expect(patchSpy).toHaveBeenCalledWith(TASK_PATH, {
      dueDateTime: { dateTime: '2026-12-20T00:00:00', timeZone: 'America/New_York' },
    });
  });

  it('--reminder without a zone is a UsageError and sends nothing', async () => {
    const { ctx, patchSpy } = ctxFor(['task-1', '--reminder', '2026-12-16T09:00:00']);
    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/no time zone/);
    expect(patchSpy).not.toHaveBeenCalled();
  });

  it('--reminder with a zone sets reminderDateTime plus isReminderOn', async () => {
    const { ctx, patchSpy } = ctxFor(['task-1', '--reminder', '2026-12-16T09:00:00', '--timezone', 'UTC']);
    await tasksCommand.handler(ctx);
    expect(patchSpy).toHaveBeenCalledWith(TASK_PATH, {
      reminderDateTime: { dateTime: '2026-12-16T09:00:00', timeZone: 'UTC' },
      isReminderOn: true,
    });
  });

  it('combines fields into one PATCH body', async () => {
    const { ctx, patchSpy } = ctxFor(['task-1', '--title', 'T', '--importance', 'high', '--no-due']);
    await tasksCommand.handler(ctx);
    expect(patchSpy).toHaveBeenCalledWith(TASK_PATH, {
      title: 'T',
      importance: 'high',
      dueDateTime: null,
    });
  });

  it('reports the updated task', async () => {
    const { ctx, out } = ctxFor(['task-1', '--title', 'New title']);
    await tasksCommand.handler(ctx);
    expect(text(out)).toContain('Updated: "Buy milk"');
  });
});

describe('tasks update — the write grant check', () => {
  it('--dry-run prints the PATCH and sends nothing even when the scope is known missing', async () => {
    const t = ctxFor(['task-1', '--title', 'x', '--dry-run']);
    grantWithoutTasksScope(t.ctx);
    await tasksCommand.handler(t.ctx);
    expect(t.patchSpy).not.toHaveBeenCalled();
    expect(text(t.out)).toContain('DRY RUN');
    expect(text(t.out)).toContain('PATCH');
    expect(text(t.out)).toContain(TASK_PATH);
  });

  it('a real run with the scope known missing raises before any PATCH', async () => {
    const t = ctxFor(['task-1', '--title', 'x']);
    grantWithoutTasksScope(t.ctx);
    await expect(tasksCommand.handler(t.ctx)).rejects.toThrow(/--add-scopes Tasks\.Read/);
    expect(t.patchSpy).not.toHaveBeenCalled();
  });
});