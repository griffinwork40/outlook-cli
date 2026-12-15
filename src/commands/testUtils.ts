/**
 * Shared test scaffolding for command tests.
 *
 * Deliberately builds a REAL GraphClient (so `buildSpec` behaves exactly as in
 * production) but injects a fetch that THROWS. Any command that reaches the
 * network when it should not — notably under --dry-run — fails loudly instead
 * of quietly passing.
 */

import { vi } from 'vitest';
import { parseArgs } from '../args.js';
import { GraphClient } from '../client.js';
import type { ResolvedAccount } from '../accounts.js';
import type { Authenticator } from '../auth.js';
import type { CommandContext } from '../command.js';

export function makeClient(): {
  client: GraphClient;
  fetchImpl: ReturnType<typeof vi.fn>;
} {
  const fetchImpl = vi.fn(async () => {
    throw new Error('NETWORK CALLED — a guarded path leaked to the network');
  });
  const client = new GraphClient({
    getToken: async () => 'test-token',
    fetchImpl: fetchImpl as unknown as typeof fetch,
  });
  return { client, fetchImpl };
}

/**
 * Replace the test client's fetch with one that answers from a fixture. The
 * default fetch throws, so a test that never sets this cannot accidentally hit
 * the network — and swapping it after makeCtx() is the only thing a command
 * test needs to do to give the command a response.
 */
export function stubFetch(base: TestCtx, handler: (url: string, init?: RequestInit) => Response | Promise<Response>): void {
  const client = new GraphClient({
    getToken: async () => 'test-token',
    fetchImpl: (async (url: string | URL | Request, init?: RequestInit) => handler(String(url), init)) as unknown as typeof fetch,
  });
  (base.ctx as { client: GraphClient }).client = client;
}

/** A JSON fixture for stubFetch: one page, or a page plus its @odata.nextLink. */
export function jsonFetch(pages: unknown[]): (url: string) => Response {
  return (url: string) => {
    const body = url.includes('@odata.nextLink') ? pages[Math.min(1, pages.length - 1)] : pages[0];
    return new Response(JSON.stringify(body), { status: 200, headers: { 'Content-Type': 'application/json' } });
  };
}

const stubAuth: Authenticator = {
  getAccessToken: async () => 'test-token',
  login: async () => {
    throw new Error('not used');
  },
  logout: async () => undefined,
  refresh: async () => {
    throw new Error('not used');
  },
  status: async () => ({ signedIn: true, expired: false }),
};

export interface TestCtx {
  ctx: CommandContext;
  out: string[];
  err: string[];
  client: GraphClient;
  fetchImpl: ReturnType<typeof vi.fn>;
}

export function makeCtx(
  argv: string[],
  env: Record<string, string | undefined> = {},
  options: { command?: string; account?: ResolvedAccount } = {},
): TestCtx {
  const out: string[] = [];
  const err: string[] = [];
  const { client, fetchImpl } = makeClient();
  const args = parseArgs(argv);

  const ctx: CommandContext = {
    args,
    json: args.bool('json'),
    dryRun: args.bool('dry-run'),
    ...(options.command !== undefined ? { command: options.command } : {}),
    client,
    auth: stubAuth,
    ...(options.account !== undefined ? { account: options.account } : {}),
    env,
    out: (line) => out.push(line),
    err: (line) => err.push(line),
  };

  return { ctx, out, err, client, fetchImpl };
}

/** Joined stdout, for substring assertions. */
export function text(out: string[]): string {
  return out.join('\n');
}
