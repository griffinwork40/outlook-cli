/**
 * Policy tests for the `tasks` command group: prove the EXISTING OUTLOOK_POLICY
 * guard (allowCommands + subcommand matching) works for this group — a bare
 * "tasks" allows every subcommand, and "tasks create" allows create but refuses
 * delete. There is no tasks-specific policy clause; these exercise the general
 * guard that every mutating tasks request already passes through via
 * guardMutation -> enforcePolicy.
 *
 * Depends on 'tasks' being in SUBCOMMAND_COMMANDS in policyGuard.ts (so that
 * positionals[0] is treated as a subcommand name). If it is not, the
 * "tasks create" case would be misread and these would fail — asserted here so a
 * regression is visible.
 */

import { describe, expect, it, vi } from 'vitest';
import { afterEach, beforeEach } from 'vitest';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { GraphClient } from './client.js';
import { PolicyRefusedError } from './errors.js';
import { tasksCommand } from './commands/tasks.js';
import { makeCtx } from './commands/testUtils.js';

let dir = '';
beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), 'outlook-cli-tasks-policy-'));
});
afterEach(async () => {
  await rm(dir, { recursive: true, force: true });
});

/** Fake Graph: answers the todo/lists page and the task write, records calls. */
function fakeGraph() {
  const calls: { method: string; url: string }[] = [];
  const fetchImpl = vi.fn(async (url: string | URL, init?: RequestInit) => {
    const u = String(url);
    const method = init?.method ?? 'GET';
    calls.push({ method, url: u });
    if (method === 'GET' && u.includes('/todo/lists')) {
      return new Response(
        JSON.stringify({ value: [{ id: 'L1', displayName: 'To Do', wellknownListName: 'defaultList' }] }),
        { status: 200 },
      );
    }
    if (method === 'POST' && u.endsWith('/tasks')) {
      return new Response(JSON.stringify({ id: 'T1', title: 'x', status: 'notStarted' }), { status: 201 });
    }
    if (method === 'DELETE' && u.includes('/tasks/')) {
      return new Response(null, { status: 204 });
    }
    throw new Error(`unexpected request in test: ${method} ${u}`);
  });
  const client = new GraphClient({ getToken: async () => 't', fetchImpl: fetchImpl as unknown as typeof fetch });
  return { client, calls, fetchImpl };
}

async function ctxWithPolicy(argv: string[], policy: unknown) {
  const policyPath = join(dir, 'policy.json');
  await writeFile(policyPath, JSON.stringify(policy));
  const t = makeCtx(argv, { OUTLOOK_POLICY: policyPath }, { command: 'tasks' });
  const graph = fakeGraph();
  t.ctx.client = graph.client;
  return { ...t, ...graph };
}

describe('tasks policy — allowCommands', () => {
  it('bare "tasks" allows create and delete', async () => {
    const create = await ctxWithPolicy(['create', '--title', 'x'], { allowCommands: ['tasks'] });
    await expect(tasksCommand.handler(create.ctx)).resolves.toBeUndefined();
    expect(create.calls.some((c) => c.method === 'POST')).toBe(true);

    const del = await ctxWithPolicy(['delete', 'T1'], { allowCommands: ['tasks'] });
    await expect(tasksCommand.handler(del.ctx)).resolves.toBeUndefined();
    expect(del.calls.some((c) => c.method === 'DELETE')).toBe(true);
  });

  it('"tasks create" allows create but refuses delete', async () => {
    const policy = { allowCommands: ['tasks create'] };

    const create = await ctxWithPolicy(['create', '--title', 'x'], policy);
    await expect(tasksCommand.handler(create.ctx)).resolves.toBeUndefined();

    const del = await ctxWithPolicy(['delete', 'T1'], policy);
    const error = await tasksCommand.handler(del.ctx).then(
      () => undefined,
      (e: unknown) => e,
    );
    expect(error).toBeInstanceOf(PolicyRefusedError);
    expect((error as PolicyRefusedError).exitCode).toBe(4);
    expect((error as PolicyRefusedError).rule).toBe('allowCommands');
    // The refused delete never reached the network.
    expect(del.calls.some((c) => c.method === 'DELETE')).toBe(false);
  });

  it('a policy that does not allow tasks refuses even create', async () => {
    const ctx = await ctxWithPolicy(['create', '--title', 'x'], { allowCommands: ['move'] });
    const error = await tasksCommand.handler(ctx.ctx).then(
      () => undefined,
      (e: unknown) => e,
    );
    expect(error).toBeInstanceOf(PolicyRefusedError);
    expect(ctx.calls.some((c) => c.method === 'POST')).toBe(false);
  });
});