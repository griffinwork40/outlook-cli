/**
 * Fail locally, before any network call, when the cached sign-in is KNOWN not to
 * carry a scope the command needs.
 *
 * Why this exists: Graph answers a missing scope with an opaque 403
 * (ErrorAccessDenied) only after the request has already left the machine, and
 * that hint points at Mail.ReadWrite / Mail.Send regardless of what the command
 * actually needed. Catching it here keeps the failure immediate and phrases it
 * in terms of the flag the user has to re-run.
 *
 * Safety-relevant: this is a LOCAL OPTIMISM CHECK, not a security boundary. It
 * deliberately does NOTHING when the grant's scope list is unknown (a token
 * written before `--scopes` existed caches no scope list at all), because a
 * false refusal would lock out working sessions. The real authority is Graph's
 * own 401/403.
 */

import type { CommandContext } from './command.js';
import { MissingScopeError } from './errors.js';

/**
 * Refuse when the cached grant is known not to include any scope in `anyOf`.
 *
 * No-op (returns) when:
 *   - ctx.dryRun is set — a dry run prints the request regardless of the
 *     token, so this check must never make it fail; the refusal happens
 *     inside guardMutation, which only runs for real sends;
 *   - not signed in — let the token fetch raise NotAuthenticatedError itself;
 *   - the grant's scope list is unknown — neither `grantScopes` (written by a
 *     `--scopes` / `--add-scopes` login) nor the Azure-echoed `scope` string is
 *     cached, so there is nothing to check against.
 *
 * Matching is case-insensitive and exact per scope. On refusal the message
 * names `anyOf[0]` and the exact re-login fix for whichever token cache this
 * invocation reads (default, named account, or GRAPH_TOKEN_CACHE file).
 */
export async function assertGrantIncludes(
  ctx: CommandContext,
  anyOf: readonly string[],
): Promise<void> {
  if (ctx.dryRun) return; // dry run prints regardless of the token — never fail here

  const status = await ctx.auth.status();
  if (!status.signedIn) return;

  const granted = grantedScopes(status.grantScopes, status.scopes);
  if (granted === undefined) return; // unknown grant — fail open, let Graph decide

  const held = new Set(granted.map((s) => s.toLowerCase()));
  for (const scope of anyOf) {
    if (held.has(scope.toLowerCase())) return;
  }

  throw new MissingScopeError(anyOf, addScopesFix(ctx, anyOf[0] ?? ''));
}

/**
 * The scope list this sign-in is known to carry, or undefined when nothing is
 * cached that could tell us. `grantScopes` is the exact list a `--scopes` login
 * recorded; the space-separated `scope` string is what Azure echoes back on an
 * ordinary (non-`--scopes`) login.
 */
function grantedScopes(
  grantScopes: readonly string[] | undefined,
  echoedScope: string | undefined,
): readonly string[] | undefined {
  if (grantScopes !== undefined && grantScopes.length > 0) return grantScopes;
  if (echoedScope === undefined) return undefined;
  const split = echoedScope
    .split(/\s+/)
    .map((s) => s.trim())
    .filter((s) => s.length > 0);
  return split.length > 0 ? split : undefined;
}

/**
 * The scope plus whatever re-login flag widens the cache THIS invocation reads
 * — a bare `auth login` writes the default token.json, so every non-default
 * source needs its own fix (the same shape `auth login` itself accepts:
 * cli.ts resolves --account / OUTLOOK_ACCOUNT / GRAPH_TOKEN_CACHE for every
 * command, auth included):
 *
 *   - 'default' (or no account info at all): bare `--add-scopes <scope>`;
 *   - 'flag' / 'env' (a named account): `--add-scopes <scope> --account <name>`;
 *   - 'cache-override' (GRAPH_TOKEN_CACHE): the env var must stay set, so the
 *     fix re-runs the login with the same environment rather than naming an
 *     account — resolveAccount refuses --account next to GRAPH_TOKEN_CACHE, so
 *     suggesting `--account` here would print a command that is a usage error.
 */
function addScopesFix(ctx: CommandContext, scope: string): string {
  const account = ctx.account;
  if (account === undefined || account.source === 'default') return scope;
  if (account.source === 'cache-override') {
    return (
      `${scope}, keeping GRAPH_TOKEN_CACHE set:  ` +
      `GRAPH_TOKEN_CACHE="${account.path}" outlook auth login --add-scopes ${scope}`
    );
  }
  if (account.name === undefined) return scope;
  return `${scope} --account ${account.name}`;
}