/**
 * Tests for `outlook tasks`. Same idiom as contacts.test.ts: real GraphClient
 * from makeCtx, network boundary stubbed via vi.spyOn(client, 'request') for
 * collectItems/list paths, vi.spyOn for get/post/patch/del on single resources.
 * The makeCtx auth stub returns { signedIn: true, expired: false } with NO
 * scope list, so assertGrantIncludes is a no-op (unknown grant) and does not
 * interfere; grant-check behaviour is covered in grantCheck.test.ts.
 */

import { describe, expect, it, vi } from 'vitest';
import type { GraphClient } from '../client.js';
import type { CommandContext } from '../command.js';
import { UsageError } from '../errors.js';
import { GRAPH_BASE, type GraphCollection, type RequestSpec } from '../types.js';
import { tasksCommand } from './tasks.js';
import { makeCtx, text } from './testUtils.js';

function stubPages(client: GraphClient, ...pages: GraphCollection<unknown>[]) {
  const spy = vi.spyOn(client, 'request');
  for (const page of pages) spy.mockResolvedValueOnce(page as never);
  return spy;
}

/** Relative Graph path of a captured RequestSpec (spec.url is absolute). */
function pathOf(spy: { mock: { calls: unknown[][] } }, call = 0): string {
  const spec = spy.mock.calls[call]?.[0] as RequestSpec | undefined;
  if (spec === undefined) return '';
  const url = spec.url.startsWith(GRAPH_BASE) ? spec.url.slice(GRAPH_BASE.length) : spec.url;
  return url.split('?')[0] ?? '';
}

function bodyOf(spy: { mock: { calls: unknown[][] } }, call = 0): unknown {
  return (spy.mock.calls[call]?.[0] as RequestSpec | undefined)?.body;
}

/**
 * For the raw post/patch/del spies, the first arg is the Graph path string
 * (not a RequestSpec — those helpers are only for the `request` spy).
 */
function rawPath(spy: { mock: { calls: unknown[][] } }, call = 0): string {
  return String(spy.mock.calls[call]?.[0] ?? '');
}

const LIST = { id: 'list-1', displayName: 'To Do', wellknownListName: 'defaultList' };
const TASK = { id: 'task-1', title: 'Buy milk', status: 'notStarted' };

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

describe('tasks lists', () => {
  it('lists task lists (GET /me/todo/lists)', async () => {
    const { ctx, client, out } = makeCtx(['lists']);
    stubPages(client, { value: [LIST] });

    await tasksCommand.handler(ctx);

    expect(text(out)).toContain('To Do');
    expect(text(out)).toContain('[defaultList]');
  });

  it('lists --json returns the Graph array', async () => {
    const { ctx, client, out } = makeCtx(['lists', '--json']);
    stubPages(client, { value: [LIST] });
    await tasksCommand.handler(ctx);
    expect(JSON.parse(text(out))).toEqual([LIST]);
  });
});

describe('tasks list', () => {
  it('defaults to the default list and open tasks', async () => {
    const { ctx, client } = makeCtx(['list']);
    // First page fetch resolves the list; second is the tasks collection.
    const spy = stubPages(client, { value: [LIST] }, { value: [TASK] });

    await tasksCommand.handler(ctx);

    expect(pathOf(spy, 1)).toBe('/me/todo/lists/list-1/tasks');
    const url = new URL((spy.mock.calls[1]?.[0] as RequestSpec).url);
    expect(url.searchParams.get('$filter')).toBe("status ne 'completed'");
  });

  it('--status completed filters to completed', async () => {
    const { ctx, client } = makeCtx(['list', '--status', 'completed']);
    const spy = stubPages(client, { value: [LIST] }, { value: [] });
    await tasksCommand.handler(ctx);
    const url = new URL((spy.mock.calls[1]?.[0] as RequestSpec).url);
    expect(url.searchParams.get('$filter')).toBe("status eq 'completed'");
  });

  it('--status all sends no $filter', async () => {
    const { ctx, client } = makeCtx(['list', '--status', 'all']);
    const spy = stubPages(client, { value: [LIST] }, { value: [] });
    await tasksCommand.handler(ctx);
    const url = new URL((spy.mock.calls[1]?.[0] as RequestSpec).url);
    expect(url.searchParams.get('$filter')).toBeNull();
  });

  it('--status bogus is a UsageError', async () => {
    const { ctx, client } = makeCtx(['list', '--status', 'bogus']);
    stubPages(client, { value: [LIST] });
    await expect(tasksCommand.handler(ctx)).rejects.toBeInstanceOf(UsageError);
  });

  it('--top 5 passes $top=5', async () => {
    const { ctx, client } = makeCtx(['list', '--top', '5']);
    const spy = stubPages(client, { value: [LIST] }, { value: [] });
    await tasksCommand.handler(ctx);
    const url = new URL((spy.mock.calls[1]?.[0] as RequestSpec).url);
    expect(url.searchParams.get('$top')).toBe('5');
  });

  it('defaults to a single page of 25 (one request, $top=25)', async () => {
    const { ctx, client } = makeCtx(['list']);
    const spy = stubPages(client, { value: [LIST] }, { value: [] });
    await tasksCommand.handler(ctx);
    // Exactly two requests: the lists page, then ONE tasks page — no nextLink
    // follow, no second page fetched by default.
    expect(spy).toHaveBeenCalledTimes(2);
    const spec = spy.mock.calls[1]?.[0] as RequestSpec;
    expect(spec.method).toBe('GET');
    const url = new URL(spec.url);
    expect(url.searchParams.get('$top')).toBe('25');
    expect(url.searchParams.get('$select')).toContain('title');
  });

  it('resolves the list first: every request before the task fetch is /me/todo/lists', async () => {
    const { ctx, client } = makeCtx(['list', '--list', 'To Do']);
    const spy = stubPages(client, { value: [LIST] }, { value: [] });
    await tasksCommand.handler(ctx);
    expect(spy).toHaveBeenCalledTimes(2);
    expect(pathOf(spy, 0)).toBe('/me/todo/lists');
    expect(pathOf(spy, 1)).toBe('/me/todo/lists/list-1/tasks');
  });
});

describe('tasks --list resolution', () => {
  it('resolves --list by exact display name (case-insensitive)', async () => {
    const { ctx, client } = makeCtx(['list', '--list', 'to do']);
    const spy = stubPages(client, { value: [LIST] }, { value: [] });
    await tasksCommand.handler(ctx);
    expect(pathOf(spy, 1)).toBe('/me/todo/lists/list-1/tasks');
  });

  it('no match is a UsageError listing candidates', async () => {
    const { ctx, client } = makeCtx(['list', '--list', 'nope']);
    stubPages(client, { value: [LIST] });
    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/No task list matches/);
  });

  it('ambiguous name match is a UsageError', async () => {
    const { ctx, client } = makeCtx(['list', '--list', 'Dup']);
    stubPages(client, {
      value: [
        { id: 'a', displayName: 'Dup', wellknownListName: 'none' },
        { id: 'b', displayName: 'dup', wellknownListName: 'none' },
      ],
    });
    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/matches 2 lists/);
  });

  it('no default list without --list is a UsageError', async () => {
    const { ctx, client } = makeCtx(['list']);
    stubPages(client, { value: [{ id: 'a', displayName: 'A', wellknownListName: 'none' }] });
    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/No default task list/);
  });
});

describe('tasks get', () => {
  it('gets a single task (GET .../tasks/{id})', async () => {
    const { ctx, client, out } = makeCtx(['get', 'task-1']);
    const getSpy = vi.spyOn(client, 'get').mockResolvedValue(TASK as never);
    // resolveListId uses request() for the lists page.
    stubPages(client, { value: [LIST] });

    await tasksCommand.handler(ctx);

    expect(getSpy).toHaveBeenCalledWith('/me/todo/lists/list-1/tasks/task-1');
    expect(text(out)).toContain('Buy milk');
  });

  it('get requires <taskId>', async () => {
    const { ctx, client } = makeCtx(['get']);
    stubPages(client, { value: [LIST] });
    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/Missing required argument/);
  });
});

describe('tasks — unknown subcommand', () => {
  it('throws UsageError listing valid subcommands', async () => {
    const { ctx } = makeCtx(['bogus']);
    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/lists.*delete/s);
  });
});

// Write subcommands are exercised here too (they share makeCtx wiring).
describe('tasks create', () => {
  it('creates a task with title (POST .../tasks)', async () => {
    const { ctx, client, out } = makeCtx(['create', '--title', 'Ship it']);
    stubPages(client, { value: [LIST] });
    const postSpy = vi.spyOn(client, 'post').mockResolvedValue({ ...TASK, title: 'Ship it' } as never);

    await tasksCommand.handler(ctx);

    expect(rawPath(postSpy)).toBe('/me/todo/lists/list-1/tasks');
    expect(postSpy.mock.calls[0]?.[1]).toMatchObject({ title: 'Ship it' });
    expect(text(out)).toContain('Ship it');
  });

  it('create --importance bogus is a UsageError', async () => {
    const { ctx, client } = makeCtx(['create', '--title', 'x', '--importance', 'urgent']);
    stubPages(client, { value: [LIST] });
    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/--importance/);
  });

  it('create --due "" is a usage error pointing at --no-due, and sends nothing', async () => {
    const { ctx, client } = makeCtx(['create', '--title', 'x', '--due', '']);
    stubPages(client, { value: [LIST] });
    const postSpy = vi.spyOn(client, 'post');
    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/--due requires a date value.*--no-due/s);
    expect(postSpy).not.toHaveBeenCalled();
  });

  it('create --dry-run prints the request and sends nothing even when the scope is known missing', async () => {
    // Regression for the BLOCKER: the write grant check used to throw here.
    const { ctx, client, out } = makeCtx(['create', '--title', 'x', '--dry-run']);
    grantWithoutTasksScope(ctx);
    stubPages(client, { value: [LIST] });
    const postSpy = vi.spyOn(client, 'post');

    await tasksCommand.handler(ctx);

    expect(postSpy).not.toHaveBeenCalled();
    expect(text(out)).toContain('DRY RUN');
    expect(text(out)).toContain('POST');
    expect(text(out)).toContain('/me/todo/lists/list-1/tasks');
    expect(text(out)).toContain('"title": "x"');
  });
});

describe('tasks complete', () => {
  it('patches status to completed (no complete action in v1.0)', async () => {
    const { ctx, client, out } = makeCtx(['complete', 'task-1']);
    stubPages(client, { value: [LIST] });
    const patchSpy = vi.spyOn(client, 'patch').mockResolvedValue({ ...TASK, status: 'completed' } as never);

    await tasksCommand.handler(ctx);

    expect(patchSpy).toHaveBeenCalledWith('/me/todo/lists/list-1/tasks/task-1', expect.objectContaining({ status: 'completed' }));
    const body = patchSpy.mock.calls[0]?.[1] as { completedDateTime: { timeZone: string } };
    expect(body.completedDateTime.timeZone).toBe('UTC');
    expect(text(out)).toContain('Completed');
  });

  it('complete --dry-run prints the PATCH and sends nothing even when the scope is known missing', async () => {
    const { ctx, client, out } = makeCtx(['complete', 'task-1', '--dry-run']);
    grantWithoutTasksScope(ctx);
    stubPages(client, { value: [LIST] });
    const patchSpy = vi.spyOn(client, 'patch');

    await tasksCommand.handler(ctx);

    expect(patchSpy).not.toHaveBeenCalled();
    expect(text(out)).toContain('DRY RUN');
    expect(text(out)).toContain('PATCH');
    expect(text(out)).toContain('/me/todo/lists/list-1/tasks/task-1');
  });

  it('a real run with the scope known missing raises before any PATCH', async () => {
    const { ctx, client } = makeCtx(['complete', 'task-1']);
    grantWithoutTasksScope(ctx);
    stubPages(client, { value: [LIST] });
    const patchSpy = vi.spyOn(client, 'patch');

    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/--add-scopes Tasks\.Read/);
    expect(patchSpy).not.toHaveBeenCalled();
  });
});

describe('tasks delete', () => {
  it('deletes a task (DELETE .../tasks/{id})', async () => {
    const { ctx, client, out } = makeCtx(['delete', 'task-1']);
    stubPages(client, { value: [LIST] });
    const delSpy = vi.spyOn(client, 'del').mockResolvedValue(undefined);

    await tasksCommand.handler(ctx);

    expect(delSpy).toHaveBeenCalledWith('/me/todo/lists/list-1/tasks/task-1');
    expect(text(out)).toContain('Deleted task task-1');
  });

  it('delete --dry-run sends nothing', async () => {
    const { ctx, client, out } = makeCtx(['delete', 'task-1', '--dry-run']);
    stubPages(client, { value: [LIST] });
    const delSpy = vi.spyOn(client, 'del');

    await tasksCommand.handler(ctx);

    expect(delSpy).not.toHaveBeenCalled();
    expect(text(out)).toContain('DRY RUN');
  });

  it('delete --dry-run prints the request and sends nothing even when the scope is known missing', async () => {
    const { ctx, client, out } = makeCtx(['delete', 'task-1', '--dry-run']);
    grantWithoutTasksScope(ctx);
    stubPages(client, { value: [LIST] });
    const delSpy = vi.spyOn(client, 'del');

    await tasksCommand.handler(ctx);

    expect(delSpy).not.toHaveBeenCalled();
    expect(text(out)).toContain('DRY RUN');
    expect(text(out)).toContain('DELETE');
    expect(text(out)).toContain('/me/todo/lists/list-1/tasks/task-1');
  });

  it('a real run with the scope known missing raises before any DELETE', async () => {
    const { ctx, client } = makeCtx(['delete', 'task-1']);
    grantWithoutTasksScope(ctx);
    stubPages(client, { value: [LIST] });
    const delSpy = vi.spyOn(client, 'del');

    await expect(tasksCommand.handler(ctx)).rejects.toThrow(/--add-scopes Tasks\.Read/);
    expect(delSpy).not.toHaveBeenCalled();
  });
});