/**
 * `outlook auth <subcommand>` — local credential lifecycle: login, status,
 * logout, refresh, list. Each acts on the account selected by --account /
 * OUTLOOK_ACCOUNT (accounts.ts); `list` shows them all.
 *
 * Every other command in this CLI depends on this one: without `outlook auth login` there is no cached token for `ctx.auth`
 * (auth.ts) to hand out, so nothing else can call Graph.
 *
 * Subcommand is positional 0 (`status` is the default when absent, since
 * "is anything even signed in?" is the harmless, side-effect-free question
 * to default to). Unknown subcommands are a UsageError listing the valid
 * ones.
 *
 * `mutating: false` on all four subcommands: they change LOCAL credential
 * cache state (a file under tokenStore.ts), never remote mailbox state.
 * `guardMutation`/`--dry-run` exist to protect a real mailbox from a
 * surprising Graph call (send/delete/move) — a local-only side effect has
 * nothing for --dry-run to preview or protect against, so this command
 * deliberately does not wrap itself in guardMutation (see command.ts's own
 * doc comment: that chokepoint is for state-changing *Graph* calls).
 *
 * SECURITY: never print accessToken, refreshToken, or any client secret.
 * Every render path below is built from an explicit allow-list of fields
 * (signedIn, expired, account, expiresAt, scopes) — the raw TokenSet /
 * AuthStatus objects from auth.ts are never handed whole to emit()/out(),
 * specifically so a future field added to either type can't silently start
 * leaking through this command.
 */

import { emit, type CommandContext, type CommandSpec } from '../command.js';
import { UsageError } from '../errors.js';
import { parseScopeList } from '../scopes.js';
import { FILE_MODE_IS_ENFORCED } from '../tokenStore.js';
import type { DeviceCodeResponse, GrantMode, TokenSet } from '../types.js';
import { listHandler } from './authList.js';

const SUBCOMMANDS = ['login', 'status', 'logout', 'refresh', 'list'] as const;

/** Non-secret facts we're willing to show the user, shared by all four subcommands. */
interface AuthFacts {
  /** Selected account name; null for a GRAPH_TOKEN_CACHE file. Absent when unknown. */
  accountName?: string | null;
  signedIn: boolean;
  expired?: boolean;
  account?: string;
  expiresAt?: number;
  scopes?: string;
  mode?: GrantMode;
  grantScopes?: string[];
}

function renderFacts(facts: AuthFacts, showAccountName = true): string {
  const lines: string[] = [];
  if (showAccountName && facts.accountName !== undefined) {
    lines.push(`Account name: ${facts.accountName ?? '(GRAPH_TOKEN_CACHE file)'}`);
  }
  lines.push(`Signed in: ${facts.signedIn ? 'yes' : 'no'}`);
  if (facts.expired !== undefined) lines.push(`Expired: ${facts.expired ? 'yes' : 'no'}`);
  if (facts.account) lines.push(`Account: ${facts.account}`);
  if (facts.expiresAt !== undefined) lines.push(`Expires: ${new Date(facts.expiresAt).toISOString()}`);
  if (facts.scopes) lines.push(`Scopes: ${facts.scopes}`);
  if (facts.grantScopes) lines.push(`Requested scopes (--scopes): ${facts.grantScopes.join(' ')}`);
  if (facts.mode) {
    lines.push(
      `Access: ${facts.mode === 'readonly' ? 'read-only (cannot send or delete)' : 'full read/write'}`,
    );
  }
  return lines.join('\n');
}

/** Non-secret projection of a freshly issued/refreshed TokenSet — drops accessToken/refreshToken/tokenType. */
function factsFromTokenSet(tokens: TokenSet): AuthFacts {
  return {
    signedIn: true,
    ...(tokens.account !== undefined ? { account: tokens.account } : {}),
    expiresAt: tokens.expiresAt,
    ...(tokens.scope !== undefined ? { scopes: tokens.scope } : {}),
    ...(tokens.mode !== undefined ? { mode: tokens.mode } : {}),
    ...(tokens.grantScopes !== undefined ? { grantScopes: tokens.grantScopes } : {}),
  };
}

/**
 * The device-code prompt IS the login UX — printed the moment auth.login()
 * hands it back, before the (potentially slow) polling loop even starts.
 * Prefers the server's own pre-formatted `message` (it already names both
 * the URL and the code); falls back to assembling one from the two fields
 * that actually matter if the server omits it.
 */
function printDevicePrompt(ctx: CommandContext, device: DeviceCodeResponse): void {
  ctx.out(
    device.message ??
      `To sign in, open ${device.verification_uri} and enter the code: ${device.user_code}`,
  );
}

async function loginHandler(ctx: CommandContext): Promise<void> {
  const readOnly = ctx.args.bool('readonly');
  const scopes = scopesFlag(ctx);
  const addScopes = addScopesFlag(ctx);
  if (readOnly && scopes !== undefined) {
    throw new UsageError('--readonly and --scopes cannot be combined; list the read scopes you want in --scopes.');
  }
  if (addScopes !== undefined && scopes !== undefined) {
    throw new UsageError(
      '--add-scopes and --scopes cannot be combined: --scopes replaces the default set, --add-scopes widens it.',
    );
  }
  if (readOnly && addScopes !== undefined) {
    throw new UsageError(
      '--add-scopes widens the default grant and is meaningless next to --readonly; ' +
        'sign in normally and add only the write scopes you need.',
    );
  }
  const tokens = await ctx.auth.login(
    (device) => printDevicePrompt(ctx, device),
    {
      readOnly,
      ...(scopes !== undefined ? { scopes } : {}),
      ...(addScopes !== undefined ? { addScopes } : {}),
    },
  );

  // The stored refresh token is only as private as the file holding it, and
  // on Windows the 0600 we request is not actually enforced. Say so once, at
  // the moment the secret is created, rather than implying a guarantee.
  if (!FILE_MODE_IS_ENFORCED) {
    ctx.err(
      'warning: on Windows the token cache cannot be restricted to your user ' +
        'account by file mode alone. Restrict the containing directory with an ' +
        'ACL, or sign in with --readonly to limit what a stolen token can do.',
    );
  }

  const facts = withAccountName(ctx, factsFromTokenSet(tokens));
  emit(ctx, facts, () => `Signed in.\n${renderFacts(facts, nameInText(ctx))}`);
}

/**
 * Text output names the account only when one was actually chosen (flag, env,
 * or GRAPH_TOKEN_CACHE). The implicit default keeps the exact pre-multi-account
 * text, so existing single-account users and scripts see no change. JSON
 * always carries `accountName`; an added field breaks no parser.
 */
function nameInText(ctx: CommandContext): boolean {
  return ctx.account !== undefined && ctx.account.source !== 'default';
}

/** Prefix the selected account's name, when cli.ts told us which one it is. */
function withAccountName<T extends object>(ctx: CommandContext, facts: T): T & { accountName?: string | null } {
  if (ctx.account === undefined) return facts;
  return { accountName: ctx.account.name ?? null, ...facts };
}

async function statusHandler(ctx: CommandContext): Promise<void> {
  const status = withAccountName(ctx, await ctx.auth.status());
  emit(ctx, status, () => renderFacts(status, nameInText(ctx)));
}

async function logoutHandler(ctx: CommandContext): Promise<void> {
  await ctx.auth.logout();
  const facts = withAccountName(ctx, { signedIn: false });
  const which =
    ctx.account?.source === 'cache-override'
      ? ' (GRAPH_TOKEN_CACHE file)'
      : nameInText(ctx) && facts.accountName
        ? ` of account '${facts.accountName}'`
        : '';
  emit(ctx, facts, () => `Signed out${which}.`);
}

async function refreshHandler(ctx: CommandContext): Promise<void> {
  const tokens = await ctx.auth.refresh();
  const facts = withAccountName(ctx, factsFromTokenSet(tokens));
  emit(ctx, facts, () => `Token refreshed.\n${renderFacts(facts, nameInText(ctx))}`);
}

/** `--scopes a,b,c`, normalized; undefined when the flag is absent. */
function scopesFlag(ctx: CommandContext): string[] | undefined {
  if (!ctx.args.has('scopes')) return undefined;
  const raw = ctx.args.str('scopes');
  if (raw === undefined) {
    throw new UsageError('--scopes requires a comma-separated list, e.g. --scopes Mail.ReadWrite');
  }
  return parseScopeList(raw);
}

/** `--add-scopes a,b,c`, normalized like --scopes; undefined when absent. */
function addScopesFlag(ctx: CommandContext): string[] | undefined {
  if (!ctx.args.has('add-scopes')) return undefined;
  const raw = ctx.args.str('add-scopes');
  if (raw === undefined || raw.trim() === '') {
    throw new UsageError('--add-scopes requires a comma-separated list, e.g. --add-scopes Calendars.ReadWrite');
  }
  return parseScopeList(raw);
}

async function authHandler(ctx: CommandContext): Promise<void> {
  // Note: ParsedArgs.str(name, fallback) keys off a *named* flag (--name),
  // not a positional index — positionals are read directly off the array.
  const subcommand = ctx.args.positionals[0] ?? 'status';
  if (subcommand !== 'login' && (ctx.args.has('scopes') || ctx.args.has('add-scopes'))) {
    throw new UsageError(
      '--scopes/--add-scopes apply only to "outlook auth login"; refresh reuses the scope set recorded at login.',
    );
  }
  switch (subcommand) {
    case 'login':
      return loginHandler(ctx);
    case 'status':
      return statusHandler(ctx);
    case 'logout':
      return logoutHandler(ctx);
    case 'refresh':
      return refreshHandler(ctx);
    case 'list':
      return listHandler(ctx);
    default:
      throw new UsageError(
        `Unknown "outlook auth" subcommand: "${subcommand}". Valid subcommands: ${SUBCOMMANDS.join(', ')}.`,
      );
  }
}

export const authCommand: CommandSpec = {
  name: 'auth',
  summary: 'Manage local sign-in: login, status, logout, refresh, list',
  usage:
    'outlook auth [login|status|logout|refresh|list] [--account <name>] ' +
    '[--readonly | --scopes <list> | --add-scopes <list>] [--json]\n' +
    '\n' +
    '  --account   Act on this named account (default: OUTLOOK_ACCOUNT, else\n' +
    '              "default"). Each account has its own token cache, so\n' +
    '              `outlook auth login --account work` adds a second mailbox.\n' +
    '  list        Show every account with a cache, who it is signed in as,\n' +
    '              and which one is active (*). Local only, no network.\n' +
    '  --readonly  On login: request Mail.Read instead of Mail.ReadWrite and\n' +
    '              drop Mail.Send, so the stored token cannot send, delete, or\n' +
    '              modify mail. Recommended for unattended/agent use.\n' +
    '  --scopes    On login: request exactly these comma-separated scopes\n' +
    '              (offline_access is added if missing). The set is stored\n' +
    '              with the token and reused by refresh. Pair with\n' +
    '              GRAPH_TOKEN_CACHE to keep a narrow token in its own file.\n' +
    '  --add-scopes On login: ADD these comma-separated scopes to the default\n' +
    '              set (e.g. Calendars.ReadWrite to write events) instead of\n' +
    '              replacing it. Mutually exclusive with --scopes/--readonly.',
  mutating: false,
  handler: authHandler,
};
