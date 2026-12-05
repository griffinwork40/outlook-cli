/**
 * Named accounts: which token cache this invocation reads and writes.
 *
 * One cache file holds one signed-in identity, so "multiple accounts" is
 * "multiple cache files plus a way to pick one." Selection, highest first:
 *
 *   1. --account <name>          (per invocation)
 *   2. OUTLOOK_ACCOUNT=<name>    (per shell / agent env)
 *   3. GRAPH_TOKEN_CACHE=<path>  (explicit file, the pre-existing override)
 *   4. the default account       (~/.afk/state/outlook/token.json)
 *
 * The name `default` always means #4's file, so an existing single-account
 * install is the default account with no migration. Every other name lives at
 * ~/.afk/state/outlook/accounts/<name>.json.
 *
 * Naming an account while GRAPH_TOKEN_CACHE is also set is a usage error, not
 * a silent precedence win. The README's restricted-agent recipe pins an agent
 * to a narrow token with GRAPH_TOKEN_CACHE; letting `--account personal`
 * quietly step outside that file would turn a typo or a confused agent into a
 * full-grant session. Neither is a security boundary (README: the env is not
 * an OS boundary), but the CLI should never be the thing that widens a grant.
 */

import { homedir } from 'node:os';
import { join } from 'node:path';
import type { ParsedArgs } from './args.js';
import { UsageError } from './errors.js';

export const ACCOUNT_ENV = 'OUTLOOK_ACCOUNT';
export const TOKEN_CACHE_ENV = 'GRAPH_TOKEN_CACHE';
export const DEFAULT_ACCOUNT = 'default';

/**
 * Lowercase letters, digits, and `. _ @ -`, starting with a letter or digit.
 * The leading-alphanumeric rule rules out `.`, `..` and dotfiles; the charset
 * rules out path separators, so a name can never address a file outside the
 * accounts directory. Emails (`me@contoso.com`) are valid names.
 */
const NAME_PATTERN = /^[a-z0-9][a-z0-9._@-]{0,63}$/;

/**
 * Windows device names. `accounts/nul.json` (or `nul.anything.json`) opens the
 * device, not a file, so a login would write the token nowhere. Matched on the
 * part before the first dot, which is how Windows resolves them.
 */
const WINDOWS_RESERVED = /^(con|prn|aux|nul|com[0-9]|lpt[0-9])$/;

export type AccountSource = 'flag' | 'env' | 'cache-override' | 'default';

export interface ResolvedAccount {
  /** Account name, or undefined when the cache came from GRAPH_TOKEN_CACHE. */
  name: string | undefined;
  /** Absolute token cache path for this invocation. */
  path: string;
  /** Which rule above selected it. */
  source: AccountSource;
}

type EnvLike = Readonly<Record<string, string | undefined>>;

/** ~/.afk/state/outlook (or $AFK_HOME/state/outlook). */
export function outlookStateDir(env: EnvLike = {}): string {
  const afkHome = trimmed(env['AFK_HOME']) ?? join(homedir(), '.afk');
  return join(afkHome, 'state', 'outlook');
}

/** Directory holding every non-default account's cache file. */
export function accountsDir(env: EnvLike = {}): string {
  return join(outlookStateDir(env), 'accounts');
}

/** Normalize (trim, lowercase) and validate an account name. */
export function normalizeAccountName(raw: string, origin: string): string {
  const name = raw.trim().toLowerCase();
  const stem = name.split('.')[0] ?? name;
  if (WINDOWS_RESERVED.test(stem)) {
    throw new UsageError(
      `Invalid account name from ${origin}: "${raw}" is a reserved device name on Windows. Pick another name.`,
    );
  }
  if (!NAME_PATTERN.test(name)) {
    throw new UsageError(
      `Invalid account name from ${origin}: "${raw}". Use 1-64 characters: ` +
        'letters, digits, ".", "_", "@" or "-", starting with a letter or digit ' +
        '(e.g. work, personal, me@contoso.com).',
    );
  }
  return name;
}

/** Cache path for a validated account name. */
export function accountCachePath(name: string, env: EnvLike = {}): string {
  return name === DEFAULT_ACCOUNT
    ? join(outlookStateDir(env), 'token.json')
    : join(accountsDir(env), `${name}.json`);
}

/**
 * Decide which cache this invocation uses.
 *
 * @param flag  value of --account (undefined when absent). `true` means the
 *              flag was given with no value, which is a usage error.
 * @param env   process environment (injected for tests)
 */
export function resolveAccount(
  flag: string | boolean | undefined,
  env: EnvLike = {},
): ResolvedAccount {
  if (flag === true || flag === '' || (typeof flag === 'string' && flag.trim() === '')) {
    throw new UsageError('--account requires a name, e.g. --account work');
  }
  if (flag === false) {
    throw new UsageError('--no-account is not supported; omit --account to use the default account.');
  }

  const fromEnv = trimmed(env[ACCOUNT_ENV]);
  const named =
    typeof flag === 'string'
      ? { name: normalizeAccountName(flag, '--account'), source: 'flag' as const }
      : fromEnv !== undefined
        ? { name: normalizeAccountName(fromEnv, ACCOUNT_ENV), source: 'env' as const }
        : undefined;

  const cacheOverride = trimmed(env[TOKEN_CACHE_ENV]);

  if (named !== undefined) {
    if (cacheOverride !== undefined) {
      const via = named.source === 'flag' ? '--account' : ACCOUNT_ENV;
      throw new UsageError(
        `${via} (${named.name}) cannot be combined with ${TOKEN_CACHE_ENV} (${cacheOverride}): ` +
          `both choose the token cache. Unset ${TOKEN_CACHE_ENV} to use named accounts, ` +
          `or drop ${via} to keep using that file.`,
      );
    }
    return { name: named.name, path: accountCachePath(named.name, env), source: named.source };
  }

  if (cacheOverride !== undefined) {
    return { name: undefined, path: cacheOverride, source: 'cache-override' };
  }

  return {
    name: DEFAULT_ACCOUNT,
    path: accountCachePath(DEFAULT_ACCOUNT, env),
    source: 'default',
  };
}

/**
 * Raw --account value as resolveAccount expects it: a string, `true` for a
 * bare `--account` with nothing after it, `false` for `--no-account`, or
 * undefined when absent.
 *
 * Unlike most flags, two DIFFERENT names are a usage error rather than "last
 * one wins": this picks whose mailbox is touched, and a wrapper that appends
 * its own --account to a caller's should fail, not silently switch mailboxes.
 */
export function accountFlag(args: ParsedArgs): string | boolean | undefined {
  if (!args.has('account')) return undefined;
  const distinct = new Set(args.strAll('account').map((v) => v.trim().toLowerCase()));
  if (distinct.size > 1) {
    throw new UsageError(
      `--account was given more than once with different names (${[...distinct].join(', ')}). Pass it once.`,
    );
  }
  return args.str('account') ?? args.bool('account');
}

function trimmed(value: string | undefined): string | undefined {
  if (typeof value !== 'string') return undefined;
  const t = value.trim();
  return t.length > 0 ? t : undefined;
}
