/**
 * `outlook auth list` — every account this machine has a token cache for,
 * which one is active, and who each is signed in as. Purely local: reads the
 * cache files, never calls Graph, never refreshes.
 *
 * SECURITY: same allow-list rule as auth.ts. Entries are built field by field
 * from the TokenSet; the raw object (accessToken, refreshToken) is never
 * emitted, so a future TokenSet field cannot start leaking through here.
 */

import { readdir } from 'node:fs/promises';
import {
  ACCOUNT_ENV,
  accountCachePath,
  accountsDir,
  DEFAULT_ACCOUNT,
  normalizeAccountName,
  TOKEN_CACHE_ENV,
  type AccountSource,
  type ResolvedAccount,
} from '../accounts.js';
import { emit, type CommandContext } from '../command.js';
import { createTokenStore } from '../tokenStore.js';
import type { GrantMode } from '../types.js';

export interface AccountEntry {
  /** null for a GRAPH_TOKEN_CACHE file, which has no account name. */
  name: string | null;
  active: boolean;
  signedIn: boolean;
  account?: string;
  expiresAt?: number;
  expired?: boolean;
  mode?: GrantMode;
  grantScopes?: string[];
  path: string;
}

const SOURCE_LABEL: Record<AccountSource, string> = {
  flag: '--account',
  env: ACCOUNT_ENV,
  'cache-override': TOKEN_CACHE_ENV,
  default: 'default',
};

type EnvLike = Readonly<Record<string, string | undefined>>;

/** Names with a cache file in the accounts dir. Unreadable dir = none. */
async function namedAccounts(env: EnvLike): Promise<string[]> {
  let files: string[];
  try {
    files = await readdir(accountsDir(env));
  } catch {
    return [];
  }
  const names: string[] = [];
  for (const file of files) {
    if (!file.endsWith('.json')) continue;
    const stem = file.slice(0, -'.json'.length);
    try {
      // Skip anything --account could not address: invalid or non-canonical
      // names, and accounts/default.json (`default` maps to token.json).
      if (normalizeAccountName(stem, 'file') === stem && stem !== DEFAULT_ACCOUNT) {
        names.push(stem);
      }
    } catch {
      continue;
    }
  }
  return names.sort();
}

async function entryFor(
  name: string | null,
  path: string,
  active: boolean,
  now: number,
): Promise<AccountEntry> {
  const cached = await createTokenStore(path).load();
  if (cached === null) return { name, active, signedIn: false, path };
  return {
    name,
    active,
    signedIn: true,
    ...(cached.account !== undefined ? { account: cached.account } : {}),
    expiresAt: cached.expiresAt,
    expired: now >= cached.expiresAt,
    ...(cached.mode !== undefined ? { mode: cached.mode } : {}),
    ...(cached.grantScopes !== undefined ? { grantScopes: cached.grantScopes } : {}),
    path,
  };
}

/**
 * The default account (always listed, so a fresh install shows where to
 * start), every named account on disk, and the active cache even if it has
 * not been signed in yet.
 *
 * Under GRAPH_TOKEN_CACHE only that file is listed: named accounts cannot be
 * selected while it is set (accounts.ts refuses the combination), and a
 * process pinned to a narrow token has no business being shown where the
 * wider ones live.
 */
export async function listAccounts(
  env: EnvLike,
  active: ResolvedAccount | undefined,
  now: number = Date.now(),
): Promise<AccountEntry[]> {
  if (active !== undefined && active.source === 'cache-override') {
    return [await entryFor(null, active.path, true, now)];
  }

  const names = [DEFAULT_ACCOUNT, ...(await namedAccounts(env))];
  if (active?.name !== undefined && !names.includes(active.name)) names.push(active.name);

  return Promise.all(
    names.map((name) =>
      entryFor(name, accountCachePath(name, env), active?.name === name, now),
    ),
  );
}

function accessLabel(entry: AccountEntry): string {
  if (entry.grantScopes !== undefined) return 'scoped';
  return entry.mode === 'readonly' ? 'read-only' : 'full';
}

function renderEntries(entries: AccountEntry[], active: ResolvedAccount | undefined): string {
  const label = (e: AccountEntry): string => e.name ?? `(${TOKEN_CACHE_ENV})`;
  const width = Math.max(...entries.map((e) => label(e).length));
  const lines = entries.map((e) => {
    const marker = e.active ? '*' : ' ';
    const who = e.signedIn ? `${e.account ?? '(unknown identity)'}  ${accessLabel(e)}` : '(not signed in)';
    return `${marker} ${label(e).padEnd(width)}  ${who}`;
  });
  if (active !== undefined) {
    const name = active.name ?? active.path;
    const via = active.source === 'default' ? '' : ` (via ${SOURCE_LABEL[active.source]})`;
    lines.push('', `Active: ${name}${via}`);
  }
  return lines.join('\n');
}

export async function listHandler(ctx: CommandContext): Promise<void> {
  const env = ctx.env ?? {};
  const entries = await listAccounts(env, ctx.account);
  const payload = {
    ...(ctx.account !== undefined
      ? {
          active: {
            name: ctx.account.name ?? null,
            source: ctx.account.source,
            path: ctx.account.path,
          },
        }
      : {}),
    accounts: entries,
  };
  emit(ctx, payload, () => renderEntries(entries, ctx.account));
}
