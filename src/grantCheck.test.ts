/**
 * Tests for grantCheck.ts — the local, pre-network scope check. Each no-op case
 * (dry run, not signed in, unknown grant, scope present) must return silently;
 * the throw case must be a MissingScopeError (exit 3) whose message names
 * anyOf[0] and the exact re-login fix for the cache in use: --account <name>
 * for a named account, the GRAPH_TOKEN_CACHE command for a cache override.
 */

import { describe, expect, it } from 'vitest';
import type { Authenticator, AuthStatus } from './auth.js';
import { MissingScopeError } from './errors.js';
import { assertGrantIncludes } from './grantCheck.js';
import type { CommandContext } from './command.js';
import { makeCtx } from './commands/testUtils.js';

/** makeCtx + an auth.status() that returns a fixed AuthStatus. */
function ctxWith(status: AuthStatus, account?: CommandContext['account']) {
  const { ctx } = makeCtx([], {}, { ...(account !== undefined ? { account } : {}) });
  ctx.auth = { ...(ctx.auth as Authenticator), status: async () => status };
  return ctx;
}

const TASKS_READ: readonly string[] = ['Tasks.Read', 'Tasks.ReadWrite'];

describe('assertGrantIncludes — no-op cases', () => {
  it('does nothing when not signed in (token fetch raises its own error)', async () => {
    const ctx = ctxWith({ signedIn: false, expired: false });
    await expect(assertGrantIncludes(ctx, TASKS_READ)).resolves.toBeUndefined();
  });

  it('does nothing when no scope list is cached (unknown grant)', async () => {
    const ctx = ctxWith({ signedIn: true, expired: false });
    await expect(assertGrantIncludes(ctx, TASKS_READ)).resolves.toBeUndefined();
  });

  it('does nothing when grantScopes is an empty array', async () => {
    const ctx = ctxWith({ signedIn: true, expired: false, grantScopes: [] });
    await expect(assertGrantIncludes(ctx, TASKS_READ)).resolves.toBeUndefined();
  });

  it('does nothing when the echoed scope string is blank', async () => {
    const ctx = ctxWith({ signedIn: true, expired: false, scopes: '   ' });
    await expect(assertGrantIncludes(ctx, TASKS_READ)).resolves.toBeUndefined();
  });

  it('passes when grantScopes includes any of the accepted scopes', async () => {
    const ctx = ctxWith({ signedIn: true, expired: false, grantScopes: ['User.Read', 'Tasks.ReadWrite'] });
    await expect(assertGrantIncludes(ctx, TASKS_READ)).resolves.toBeUndefined();
  });

  it('passes when the echoed scope string includes any of the accepted scopes', async () => {
    const ctx = ctxWith({ signedIn: true, expired: false, scopes: 'User.Read Mail.Read Tasks.Read' });
    await expect(assertGrantIncludes(ctx, TASKS_READ)).resolves.toBeUndefined();
  });

  it('matches case-insensitively', async () => {
    const ctx = ctxWith({ signedIn: true, expired: false, grantScopes: ['tasks.readwrite'] });
    await expect(assertGrantIncludes(ctx, TASKS_READ)).resolves.toBeUndefined();
  });

  it('prefers grantScopes over the echoed scope string when both are present', async () => {
    // grantScopes is the exact list a --add-scopes login recorded; trust it.
    const ctx = ctxWith({ signedIn: true, expired: false, grantScopes: ['Tasks.ReadWrite'], scopes: 'Tasks.Read' });
    await expect(assertGrantIncludes(ctx, ['Tasks.ReadWrite'])).resolves.toBeUndefined();
  });

  it('is a no-op under --dry-run even when the scope is known missing (dry-run prints regardless)', async () => {
    // Fails on the old code, which threw here and broke `tasks … --dry-run`.
    const { ctx } = makeCtx([], {}, { command: 'tasks' });
    ctx.dryRun = true;
    ctx.auth = {
      ...(ctx.auth as Authenticator),
      status: async () => ({ signedIn: true, expired: false, grantScopes: ['User.Read'] }),
    };
    await expect(assertGrantIncludes(ctx, TASKS_READ)).resolves.toBeUndefined();
  });
});

describe('assertGrantIncludes — the throw', () => {
  it('throws MissingScopeError (exit 3) when none of the scopes are held', async () => {
    const ctx = ctxWith({ signedIn: true, expired: false, grantScopes: ['User.Read', 'Mail.Read'] });
    const error = await assertGrantIncludes(ctx, TASKS_READ).then(
      () => undefined,
      (e: unknown) => e,
    );
    expect(error).toBeInstanceOf(MissingScopeError);
    const err = error as MissingScopeError;
    expect(err.exitCode).toBe(3);
    expect(err.missing).toEqual(TASKS_READ);
  });

  it('names anyOf[0] and the exact --add-scopes fix in the message', async () => {
    const ctx = ctxWith({ signedIn: true, expired: false, grantScopes: ['User.Read'] });
    await expect(assertGrantIncludes(ctx, ['Tasks.Read', 'Tasks.ReadWrite'])).rejects.toThrow(
      /outlook auth login --add-scopes Tasks\.Read/,
    );
  });

  it('appends --account <name> for a named account (flag or OUTLOOK_ACCOUNT)', async () => {
    const ctx = ctxWith(
      { signedIn: true, expired: false, grantScopes: ['User.Read'] },
      { name: 'work', path: '/tmp/accounts/work.json', source: 'env' },
    );
    await expect(assertGrantIncludes(ctx, ['Tasks.ReadWrite'])).rejects.toThrow(
      /outlook auth login --add-scopes Tasks\.ReadWrite --account work/,
    );
  });

  it('for a GRAPH_TOKEN_CACHE session, the message names the env var, gives the login command exactly once, and omits the cache path and --account', async () => {
    // A bare `auth login --add-scopes …` would widen the DEFAULT cache, not the
    // file this session reads; and `--account` next to GRAPH_TOKEN_CACHE is a
    // usage error (resolveAccount refuses the combination). The path is NOT
    // printed: it may be a privileged location; the user knows it already.
    const ctx = ctxWith(
      { signedIn: true, expired: false, grantScopes: ['User.Read'] },
      { name: undefined, path: '/tmp/agent-token.json', source: 'cache-override' },
    );
    const error = await assertGrantIncludes(ctx, ['Tasks.ReadWrite']).then(
      () => undefined,
      (e: unknown) => e,
    );
    expect(error).toBeInstanceOf(MissingScopeError);
    const message = (error as Error).message;
    // Must mention GRAPH_TOKEN_CACHE (so the user knows what to keep set)
    expect(message).toContain('GRAPH_TOKEN_CACHE');
    // Must NOT contain an assignment to GRAPH_TOKEN_CACHE
    expect(message).not.toContain('GRAPH_TOKEN_CACHE=');
    // Must give the re-login command exactly once
    expect(message).toContain('outlook auth login --add-scopes Tasks.ReadWrite');
    const loginCount = (message.match(/outlook auth login --add-scopes/g) ?? []).length;
    expect(loginCount).toBe(1);
    // Must NOT print the cache file path
    expect(message).not.toContain('/tmp/agent-token.json');
    // Must NOT suggest --account (that combination is a usage error)
    expect(message).not.toContain('--account');
    // The login command line must end right after the scope name (no trailing text on that line)
    expect(message).toMatch(/outlook auth login --add-scopes Tasks\.ReadWrite\n/);
  });

  it('omits --account for the default account', async () => {
    const ctx = ctxWith(
      { signedIn: true, expired: false, grantScopes: ['User.Read'] },
      { name: 'default', path: '/tmp/token.json', source: 'default' },
    );
    await expect(assertGrantIncludes(ctx, ['Tasks.ReadWrite'])).rejects.toThrow(
      /--add-scopes Tasks\.ReadWrite(\n|$|\s*$)/,
    );
  });

  it('throws on an echoed scope string that lacks the scope too', async () => {
    const ctx = ctxWith({ signedIn: true, expired: false, scopes: 'User.Read Mail.Read' });
    await expect(assertGrantIncludes(ctx, TASKS_READ)).rejects.toBeInstanceOf(MissingScopeError);
  });
});