/**
 * `outlook auth list` and the account name on the other auth subcommands.
 * Uses a real temp AFK_HOME so the directory scan and cache parsing are the
 * production code paths, not mocks.
 */

import { mkdtemp, mkdir, rm, stat, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { resolveAccount } from '../accounts.js';
import { createTokenStore } from '../tokenStore.js';
import type { TokenSet } from '../types.js';
import { authCommand } from './auth.js';
import { listAccounts } from './authList.js';
import { makeCtx, text } from './testUtils.js';

const SECRET_ACCESS = 'eyJ.SUPER-SECRET-ACCESS.zzz';
const SECRET_REFRESH = 'M.SUPER-SECRET-REFRESH';
const NOW = Date.parse('2026-12-05T12:00:00Z');

let home: string;
let env: Record<string, string>;

function token(overrides: Partial<TokenSet> = {}): string {
  return JSON.stringify({
    accessToken: SECRET_ACCESS,
    refreshToken: SECRET_REFRESH,
    expiresAt: NOW + 3_600_000,
    ...overrides,
  });
}

async function seed(rel: string, body: string): Promise<void> {
  const path = join(home, 'state', 'outlook', rel);
  await mkdir(join(path, '..'), { recursive: true });
  await writeFile(path, body);
}

beforeEach(async () => {
  home = await mkdtemp(join(tmpdir(), 'outlook-accounts-'));
  env = { AFK_HOME: home };
});

afterEach(async () => {
  await rm(home, { recursive: true, force: true });
});

describe('listAccounts', () => {
  it('fresh install: lists only the default account, not signed in', async () => {
    const entries = await listAccounts(env, resolveAccount(undefined, env), NOW);
    expect(entries).toEqual([
      expect.objectContaining({ name: 'default', active: true, signedIn: false }),
    ]);
  });

  it('lists default plus every named account, sorted, with identities and modes', async () => {
    await seed('token.json', token({ account: 'me@outlook.com' }));
    await seed('accounts/work.json', token({ account: 'me@contoso.com', mode: 'readonly' }));
    await seed('accounts/agent.json', token({ account: 'bot@contoso.com', grantScopes: ['offline_access', 'Mail.ReadWrite'] }));

    const entries = await listAccounts(env, resolveAccount('work', env), NOW);
    expect(entries.map((e) => [e.name, e.account, e.active])).toEqual([
      ['default', 'me@outlook.com', false],
      ['agent', 'bot@contoso.com', false],
      ['work', 'me@contoso.com', true],
    ]);
    expect(entries.find((e) => e.name === 'work')?.mode).toBe('readonly');
  });

  it('skips temp files, invalid names, uppercase stems, and accounts/default.json', async () => {
    await seed('accounts/.abcd.token.tmp', 'x');
    await seed('accounts/Work.json', token());
    await seed('accounts/default.json', token());
    await seed('accounts/notes.txt', 'x');
    await seed('accounts/ok.json', token());

    const names = (await listAccounts(env, undefined, NOW)).map((e) => e.name);
    expect(names).toEqual(['default', 'ok']);
  });

  it('includes the active account even before it has been signed in', async () => {
    const entries = await listAccounts(env, resolveAccount('new', env), NOW);
    expect(entries.find((e) => e.name === 'new')).toMatchObject({ active: true, signedIn: false });
  });

  it('a corrupt cache file reads as not signed in rather than crashing', async () => {
    await seed('accounts/broken.json', '{not json');
    const entries = await listAccounts(env, undefined, NOW);
    expect(entries.find((e) => e.name === 'broken')).toMatchObject({ signedIn: false });
  });

  it('under GRAPH_TOKEN_CACHE lists only that file, not the (unselectable, wider) named accounts', async () => {
    await seed('token.json', token({ account: 'me@outlook.com' }));
    await seed('accounts/work.json', token({ account: 'me@contoso.com' }));
    const custom = join(home, 'custom.json');
    await writeFile(custom, token({ account: 'bot@contoso.com' }));
    const overrideEnv = { ...env, GRAPH_TOKEN_CACHE: custom };
    const entries = await listAccounts(overrideEnv, resolveAccount(undefined, overrideEnv), NOW);
    expect(entries).toEqual([
      expect.objectContaining({ name: null, active: true, account: 'bot@contoso.com' }),
    ]);
  });

  it('first login to a new account creates accounts/ owner-only (POSIX)', async () => {
    if (process.platform === 'win32') return;
    const path = resolveAccount('fresh', env).path;
    await createTokenStore(path).save({ accessToken: 'a', expiresAt: NOW });
    expect((await stat(join(path, '..'))).mode & 0o777).toBe(0o700);
    expect((await stat(path)).mode & 0o777).toBe(0o600);
  });
});

describe('outlook auth list — path not leaked', () => {
  it('--json output contains no cache path for the default account', async () => {
    await seed('token.json', token({ account: 'me@outlook.com' }));
    const account = resolveAccount(undefined, env);
    const { ctx, out } = makeCtx(['list', '--json'], env, { account });
    await authCommand.handler(ctx);
    const raw = text(out);
    expect(raw).toContain('me@outlook.com');
    expect(raw).not.toContain(home);
  });

  it('--json output contains no cache path for a named account', async () => {
    await seed('accounts/work.json', token({ account: 'me@contoso.com' }));
    const account = resolveAccount('work', env);
    const { ctx, out } = makeCtx(['list', '--json'], env, { account });
    await authCommand.handler(ctx);
    const raw = text(out);
    expect(raw).toContain('me@contoso.com');
    expect(raw).not.toContain(home);
  });

  it('--json output contains no cache path under GRAPH_TOKEN_CACHE', async () => {
    const custom = join(home, 'custom-agent.json');
    await writeFile(custom, token({ account: 'bot@contoso.com' }));
    const overrideEnv = { ...env, GRAPH_TOKEN_CACHE: custom };
    const account = resolveAccount(undefined, overrideEnv);
    const { ctx, out } = makeCtx(['list', '--json'], overrideEnv, { account });
    await authCommand.handler(ctx);
    const raw = text(out);
    expect(raw).toContain('bot@contoso.com');
    expect(raw).not.toContain(custom);
    expect(raw).not.toContain(home);
  });

  it('text output under GRAPH_TOKEN_CACHE shows (GRAPH_TOKEN_CACHE) label and not the path', async () => {
    const custom = join(home, 'custom-agent.json');
    await writeFile(custom, token({ account: 'bot@contoso.com' }));
    const overrideEnv = { ...env, GRAPH_TOKEN_CACHE: custom };
    const account = resolveAccount(undefined, overrideEnv);
    const { ctx, out } = makeCtx(['list'], overrideEnv, { account });
    await authCommand.handler(ctx);
    const output = text(out);
    expect(output).toContain('Active: (GRAPH_TOKEN_CACHE) (via GRAPH_TOKEN_CACHE)');
    expect(output).not.toContain(custom);
  });
});

describe('outlook auth list', () => {
  it('text output marks the active account and never prints a token', async () => {
    await seed('token.json', token({ account: 'me@outlook.com' }));
    await seed('accounts/work.json', token({ account: 'me@contoso.com' }));
    const account = resolveAccount('work', env);
    const { ctx, out } = makeCtx(['list'], env, { account });

    await authCommand.handler(ctx);

    const output = text(out);
    expect(output).toMatch(/\* work\s+me@contoso\.com\s+full/);
    expect(output).toMatch(/ {2}default\s+me@outlook\.com/);
    expect(output).toContain('Active: work (via --account)');
    expect(output).not.toContain(SECRET_ACCESS);
    expect(output).not.toContain(SECRET_REFRESH);
  });

  it('--json carries the active selection and no secrets', async () => {
    await seed('accounts/work.json', token({ account: 'me@contoso.com' }));
    const account = resolveAccount(undefined, { ...env, OUTLOOK_ACCOUNT: 'work' });
    const { ctx, out } = makeCtx(['list', '--json'], env, { account });

    await authCommand.handler(ctx);

    const raw = text(out);
    const parsed = JSON.parse(raw) as { active: { name: string; source: string }; accounts: unknown[] };
    expect(parsed.active).toMatchObject({ name: 'work', source: 'env' });
    expect(parsed.accounts).toHaveLength(2);
    expect(raw).not.toContain(SECRET_ACCESS);
    expect(raw).not.toContain(SECRET_REFRESH);
  });
});

describe('account name on other auth subcommands', () => {
  it('status shows which account it is reporting on', async () => {
    const { ctx, out } = makeCtx(['status'], env, { account: resolveAccount('work', env) });
    vi.spyOn(ctx.auth, 'status').mockResolvedValue({ signedIn: false, expired: false });

    await authCommand.handler(ctx);

    expect(text(out)).toContain('Account name: work');
  });

  it('status --json includes accountName', async () => {
    const { ctx, out } = makeCtx(['status', '--json'], env, { account: resolveAccount('work', env) });
    vi.spyOn(ctx.auth, 'status').mockResolvedValue({ signedIn: false, expired: false });

    await authCommand.handler(ctx);

    expect(JSON.parse(text(out))).toMatchObject({ accountName: 'work', signedIn: false });
  });

  it('logout names the account it signed out of', async () => {
    const { ctx, out } = makeCtx(['logout'], env, { account: resolveAccount('work', env) });
    await authCommand.handler(ctx);
    expect(text(out)).toBe("Signed out of account 'work'.");
  });

  it('without an account in context, output is unchanged', async () => {
    const { ctx, out } = makeCtx(['logout']);
    await authCommand.handler(ctx);
    expect(text(out)).toBe('Signed out.');
  });

  it('the implicit default account keeps the exact pre-multi-account text', async () => {
    const account = resolveAccount(undefined, env);
    const logout = makeCtx(['logout'], env, { account });
    await authCommand.handler(logout.ctx);
    expect(text(logout.out)).toBe('Signed out.');

    const status = makeCtx(['status'], env, { account });
    vi.spyOn(status.ctx.auth, 'status').mockResolvedValue({ signedIn: false, expired: false });
    await authCommand.handler(status.ctx);
    expect(text(status.out)).not.toContain('Account name');
  });

  it('the implicit default still reports accountName in --json (additive field)', async () => {
    const { ctx, out } = makeCtx(['logout', '--json'], env, { account: resolveAccount(undefined, env) });
    await authCommand.handler(ctx);
    expect(JSON.parse(text(out))).toEqual({ accountName: 'default', signedIn: false });
  });

  it('cache-override logout prints GRAPH_TOKEN_CACHE file text', async () => {
    const account = resolveAccount(undefined, { ...env, GRAPH_TOKEN_CACHE: '/x/agent.json' });
    const { ctx, out } = makeCtx(['logout'], env, { account });
    await authCommand.handler(ctx);
    expect(text(out)).toBe('Signed out (GRAPH_TOKEN_CACHE file).');
  });

  it('an explicit --account default is named in text', async () => {
    const { ctx, out } = makeCtx(['logout'], env, { account: resolveAccount('default', env) });
    await authCommand.handler(ctx);
    expect(text(out)).toBe("Signed out of account 'default'.");
  });
});
