/**
 * `auth login --add-scopes` — the scope-widening login path, end to end:
 * what is actually requested on the wire, what is stored as grantScopes,
 * what refresh re-requests, and the usage errors that keep --add-scopes a
 * widening of DEFAULT_SCOPES (never a replacement, never next to --readonly).
 *
 * Mirrors src/auth.grantMode.test.ts's harness (real store, fake fetch
 * routing /devicecode vs /token); that file stays untouched.
 */

import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createAuthenticator } from './auth.js';
import { createTokenStore } from './tokenStore.js';
import { parseScopeList } from './scopes.js';
import { DEFAULT_SCOPES, loginScopes } from './types.js';
import type { OutlookConfig } from './types.js';

const cfg: OutlookConfig = {
  clientId: 'client-abc-123',
  tenantId: 'common',
  tokenCachePath: '/dev/null',
};

function jsonResponse(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
}

function fakeIdToken(claims: Record<string, unknown>): string {
  const header = Buffer.from(JSON.stringify({ alg: 'none' })).toString('base64url');
  const payload = Buffer.from(JSON.stringify(claims)).toString('base64url');
  return `${header}.${payload}.`;
}

// Azure echoes the granted set back in `scope`; a plain login's refresh falls
// back to it (cached.scope) when no grantScopes was stored, so the echo must
// be the full default set for the plain-login assertion below to be faithful.
const TOKEN_BODY = {
  token_type: 'Bearer',
  scope: `${DEFAULT_SCOPES.join(' ')}`,
  expires_in: 3599,
  access_token: 'ACCESS_TOKEN_VALUE',
  refresh_token: 'REFRESH_TOKEN_VALUE',
  id_token: fakeIdToken({ preferred_username: 'user@example.com' }),
};

const DEVICE_CODE_BODY = {
  device_code: 'DEVICECODE_OPAQUE',
  user_code: 'ABCD1234',
  verification_uri: 'https://microsoft.com/devicelogin',
  expires_in: 900,
  interval: 5,
};

/** Routes /devicecode vs /token; records every scope param seen on the wire. */
function recordingFetch(seen: string[], tokenBody: unknown = TOKEN_BODY) {
  return vi.fn().mockImplementation(async (url: string | URL, init?: RequestInit) => {
    const u = String(url);
    if (u.includes('/devicecode') || u.includes('/token')) {
      const scope = new URLSearchParams(init?.body as string).get('scope') ?? '';
      if (scope) seen.push(scope);
      return jsonResponse(u.includes('/devicecode') ? DEVICE_CODE_BODY : tokenBody);
    }
    throw new Error(`unexpected url in test: ${u}`);
  });
}

const instantSleep = (): ((ms: number) => Promise<void>) =>
  vi.fn().mockResolvedValue(undefined);

describe('loginScopes — the requested set', () => {
  it('a plain login requests exactly DEFAULT_SCOPES plus offline_access', () => {
    expect(loginScopes('full')).toEqual(DEFAULT_SCOPES);
    expect(loginScopes('full')).toContain('offline_access');
  });

  it('--add-scopes widens the base and never replaces it', () => {
    const widened = loginScopes('full', ['Tasks.ReadWrite', 'Calendars.ReadWrite']);
    for (const scope of DEFAULT_SCOPES) expect(widened).toContain(scope);
    expect(widened).toContain('Tasks.ReadWrite');
    expect(widened).toContain('Calendars.ReadWrite');
    expect(widened).toHaveLength(DEFAULT_SCOPES.length + 2);
  });

  it('de-duplicates case-insensitively, keeping first-seen casing', () => {
    const widened = loginScopes('full', ['calendars.read', 'Mail.Send']);
    expect(widened.filter((s) => s.toLowerCase() === 'calendars.read')).toEqual(['Calendars.Read']);
    expect(widened.filter((s) => s.toLowerCase() === 'mail.send')).toEqual(['Mail.Send']);
  });
});

describe('auth login --add-scopes', () => {
  let dir: string;
  let tokenPath: string;

  beforeEach(async () => {
    dir = await mkdtemp(join(tmpdir(), 'outlook-cli-addscopes-test-'));
    tokenPath = join(dir, 'token.json');
  });

  afterEach(async () => {
    await rm(dir, { recursive: true, force: true });
  });

  it('requests DEFAULT_SCOPES widened with the added scopes and stores them as grantScopes', async () => {
    const store = createTokenStore(tokenPath);
    const seen: string[] = [];
    const auth = createAuthenticator(cfg, store, { fetchImpl: recordingFetch(seen), sleep: instantSleep() });

    const tokens = await auth.login(() => {}, { addScopes: parseScopeList('Calendars.ReadWrite, Tasks.ReadWrite') });

    const requested = (seen[0] ?? '').split(' ').sort();
    const expected = [...new Set([...DEFAULT_SCOPES, 'Calendars.ReadWrite', 'Tasks.ReadWrite'])].sort();
    expect(requested).toEqual(expected);
    expect([...(tokens.grantScopes ?? [])].sort()).toEqual(expected);
    expect(tokens.mode).toBe('full');
  });

  it('refresh re-requests exactly the stored set (widening survives the refresh)', async () => {
    const store = createTokenStore(tokenPath);
    const seen: string[] = [];
    const auth = createAuthenticator(cfg, store, { fetchImpl: recordingFetch(seen), sleep: instantSleep() });

    await auth.login(() => {}, { addScopes: parseScopeList('Tasks.ReadWrite') });
    seen.length = 0;
    await auth.refresh();

    const refreshed = (seen[0] ?? '').split(' ').sort();
    expect(refreshed).toEqual([...new Set([...DEFAULT_SCOPES, 'Tasks.ReadWrite'])].sort());
  });

  it('a plain login stores NO grantScopes (refresh re-requests the base set)', async () => {
    const store = createTokenStore(tokenPath);
    const seen: string[] = [];
    const auth = createAuthenticator(cfg, store, { fetchImpl: recordingFetch(seen), sleep: instantSleep() });

    const tokens = await auth.login(() => {});
    expect(tokens.grantScopes).toBeUndefined();
    seen.length = 0;
    await auth.refresh();
    const refreshed = (seen[0] ?? '').split(' ').sort();
    expect(refreshed).toEqual([...DEFAULT_SCOPES].sort());
  });

  it('a programmatic --add-scopes next to readOnly or scopes is rejected', async () => {
    const store = createTokenStore(tokenPath);
    const auth = createAuthenticator(cfg, store, { fetchImpl: recordingFetch([]), sleep: instantSleep() });

    await expect(
      auth.login(() => {}, { readOnly: true, addScopes: ['Tasks.ReadWrite'] }),
    ).rejects.toThrow(/readOnly/);
    await expect(
      auth.login(() => {}, { scopes: ['User.Read'], addScopes: ['Tasks.ReadWrite'] }),
    ).rejects.toThrow(/scopes/);
  });
});
