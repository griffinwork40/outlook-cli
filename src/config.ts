/**
 * Configuration resolution. Env is injected (never read from the global
 * `process` inside library code) so tests can drive it directly.
 */

import { join } from 'node:path';
import { outlookStateDir, type ResolvedAccount } from './accounts.js';
import { MissingCredentialsError } from './errors.js';
import type { OutlookConfig } from './types.js';

export type ConfigNeed = 'clientId' | 'clientSecret';

export interface EnvLike {
  [key: string]: string | undefined;
}

/**
 * Token cache when no account was resolved: GRAPH_TOKEN_CACHE, else
 * ~/.afk/state/outlook/token.json. The CLI itself always resolves an account
 * (accounts.ts), whose `default` maps to this same file.
 */
export function defaultTokenCachePath(env: EnvLike = {}): string {
  const override = trimmed(env['GRAPH_TOKEN_CACHE']);
  if (override) return override;
  return join(outlookStateDir(env), 'token.json');
}

/**
 * Resolve config from env, failing loud with the exact missing var names.
 * `needs` lets read-only paths (e.g. `auth status`) avoid demanding a secret.
 * `account`, when given, decides the token cache (see accounts.ts).
 */
export function resolveConfig(
  env: EnvLike,
  needs: readonly ConfigNeed[] = ['clientId'],
  account?: ResolvedAccount,
): OutlookConfig {
  const missing: string[] = [];

  const clientId = trimmed(env['GRAPH_CLIENT_ID']);
  if (needs.includes('clientId') && !clientId) {
    missing.push('GRAPH_CLIENT_ID');
  }

  const clientSecret = trimmed(env['GRAPH_CLIENT_SECRET']);
  if (needs.includes('clientSecret') && !clientSecret) {
    missing.push('GRAPH_CLIENT_SECRET');
  }

  if (missing.length > 0) {
    throw new MissingCredentialsError(missing);
  }

  return {
    clientId: clientId ?? '',
    tenantId: trimmed(env['GRAPH_TENANT_ID']) ?? 'common',
    ...(clientSecret ? { clientSecret } : {}),
    tokenCachePath: account?.path ?? defaultTokenCachePath(env),
  };
}

/** Identity-platform base for this tenant. */
export function authorityBase(tenantId: string): string {
  return `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0`;
}

function trimmed(value: string | undefined): string | undefined {
  if (typeof value !== 'string') return undefined;
  const t = value.trim();
  return t.length > 0 ? t : undefined;
}
