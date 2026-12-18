/**
 * Shared fixtures for the calendar policy clause tests
 * (policyCalendar.test.ts and policyCalendarWrites.test.ts).
 *
 * The two files split one matrix by TOPIC to stay under the hard 350-LOC gate;
 * they must drive the clause through exactly the same scaffolding, or a case
 * that passes in one file could pass for a different reason in the other.
 *
 * SAFETY-RELEVANT DESIGN POINT: the fake fetch answers ONLY the URLs a
 * well-behaved calendar write can produce — the mutation itself, plus (when the
 * clause does its live check) the event lookup at the SAME mailbox path the
 * write targets. Anything else throws, so a wrong lookup path or a lookup into
 * the wrong mailbox fails the test instead of hiding behind a permissive fake.
 */

import { vi } from 'vitest';
import { calendarCommand } from './commands/calendar.js';
import { GraphClient } from './client.js';
import { makeCtx } from './commands/testUtils.js';
import { setup } from './policyTestUtils.js';
import type { Authenticator } from './auth.js';
import type { CommandContext } from './command.js';

export { calendarCommand };

/**
 * An auth stub whose cached sign-in is KNOWN to carry (or not carry) `scopes`.
 *
 * Required by any case that exercises the local grant pre-flight
 * (grantCheck.assertGrantIncludes): testUtils' default stub reports
 * `{ signedIn: true, expired: false }` with no scope list, which assertGrant
 * Includes treats as "unknown grant" and deliberately fails OPEN on — so a
 * write test built on the default stub silently never reaches the scope check.
 * That is the right default for policy tests (they are about the guard, not the
 * token) and the wrong one for scope tests.
 */
export function scopedAuth(status: {
  signedIn: boolean;
  mode?: 'readonly' | 'readwrite';
  grantScopes?: readonly string[];
  scopes?: string;
}): Authenticator {
  return {
    getAccessToken: async () => 't',
    login: async () => {
      throw new Error('not used');
    },
    logout: async () => undefined,
    refresh: async () => {
      throw new Error('not used');
    },
    status: async () => ({ ...status }),
  } as unknown as Authenticator;
}

/**
 * The scope lists the calendar command's own pre-flight asks for, re-declared
 * here rather than imported from calendarScopes.ts so that a change to the
 * production list breaks THIS FILE rather than being followed silently. Same
 * reasoning as auth.grantMode.test.ts restating FULL_SCOPE_SET as literals.
 */
export const READ_SCOPES = ['Calendars.Read', 'Calendars.ReadWrite'] as const;
export const WRITE_SCOPES = ['Calendars.ReadWrite'] as const;
export const SHARED_WRITE_SCOPES = ['Calendars.ReadWrite.Shared'] as const;

/** A sign-in known to hold exactly `scopes` — the pre-flight can fire. */
export function authWith(scopes: readonly string[]): Authenticator {
  return scopedAuth({ signedIn: true, grantScopes: scopes });
}

/** A sign-in known to hold NOTHING calendar-related: the pre-flight must refuse. */
export function authWithoutCalendar(): Authenticator {
  return authWith(['Mail.Read', 'Mail.Send', 'User.Read']);
}

/** One event lookup outcome the fake should serve. */
export type EventFacts = { attendees?: unknown[]; isOrganizer?: unknown };

/** What the fake records for each request it saw. */
export interface Call {
  method: string;
  url: string;
  /** The path relative to the Graph base. */
  path: string;
}

export interface FakeCalendarOptions {
  /** What every calendar GET answers with: the event lookup, or a read. */
  event?: unknown;
  /**
   * The cached sign-in. Defaults to one known to hold the calendar WRITE
   * scope, so the command's local grant pre-flight passes and the request
   * reaches the guard. A case about the pre-flight passes its own.
   */
  auth?: Authenticator;
  /**
   * Make the event lookup fail with a 404 (not retried by the client). The
   * clause must let the error propagate so the write is never sent.
   */
  lookupFails?: boolean;
}

/**
 * PATH SHAPE NOTE. types.ts GRAPH_BASE is 'https://graph.microsoft.com/v1.0',
 * so GraphClient.buildSpec prefixes the version segment itself: a command
 * builds '/me/calendar/events/EVT-1' and the URL that reaches fetch is
 * '.../v1.0/me/calendar/events/EVT-1'. The paths RECORDED by this fake (and
 * asserted by the matrix) are therefore the fetch URLs' pathname, WITH /v1.0 —
 * which is also the shape policyGuard.classify() matches on, so the fake and
 * the guard agree by construction.
 */

/** `/v1.0/{me|users/x}/calendar/events/{id}` — one event, no sub-resource. */
const ONE_EVENT = /^\/v1\.0\/(?:me|users\/[^/]+)\/calendar\/events\/[^/?]+$/;

/** A GET of anything — the event lookup and `list`/`get` reads. */
const IS_GET = /^\/v1\.0\/(?:me|users\/[^/]+)\/calendar\//;

/** An event whose attendee list is EMPTY — the shape the live check allows. */
export const NO_ATTENDEES: EventFacts = { attendees: [], isOrganizer: true };

/** An event that has attendees but whose organizer is the caller. */
export const OWNER_ONLY: EventFacts = {
  attendees: [{ emailAddress: { address: 'owner@example.com' }, type: 'required' }],
  isOrganizer: true,
};

/** An event held by someone else entirely. */
export const WITH_OTHER: EventFacts = {
  attendees: [{ emailAddress: { address: 'other@example.com' }, type: 'required' }],
  isOrganizer: false,
};

/**
 * A real GraphClient over a fake fetch. The event lookup is recognised by its
 * exact path, so a lookup issued against a sub-resource or the wrong mailbox is
 * an unexpected request and throws.
 */
export function fakeCalendar(opts: FakeCalendarOptions = {}): { client: GraphClient; calls: Call[]; auth: Authenticator } {
  const calls: Call[] = [];
  const fetchImpl = vi.fn(async (url: string | URL, init?: RequestInit) => {
    const u = String(url);
    const method = init?.method ?? 'GET';
    const parsed = new URL(u);
    calls.push({ method, url: u, path: parsed.pathname });

    if (method === 'GET' && IS_GET.test(parsed.pathname)) {
      if (opts.lookupFails === true) {
        const body = { error: { code: 'ErrorItemNotFound', message: 'lookup failed' } };
        return new Response(JSON.stringify(body), { status: 404 });
      }
      return new Response(JSON.stringify(opts.event ?? NO_ATTENDEES), { status: 200 });
    }
    if (method === 'POST' && /\/(accept|decline|tentativelyAccept)$/.test(parsed.pathname)) {
      // Graph answers a response action with 202 and no body.
      return new Response(null, { status: 202 });
    }
    if (method === 'POST' || method === 'PATCH') {
      return new Response(JSON.stringify({ id: 'EVT-1', subject: 'S' }), { status: 200 });
    }
    if (method === 'DELETE') {
      // WHATWG Response forbids a 204 with a body — use an empty 200.
      return new Response('', { status: 200 });
    }
    throw new Error(`unexpected request in test: ${method} ${u}`);
  });
  const client = new GraphClient({
    getToken: async () => 't',
    fetchImpl: fetchImpl as unknown as typeof fetch,
  });
  return { client, calls, auth: opts.auth ?? authWith(WRITE_SCOPES) };
}

/** What a calendar policy test gets back: the context, its output, and every request seen. */
export interface CalendarTestCtx {
  ctx: CommandContext;
  out: string[];
  err: string[];
  calls: Call[];
}

/** Every request the fake saw as `METHOD /path`, without absolute-URL noise. */
export function paths(calls: Call[]): string[] {
  return calls.map((c) => `${c.method} ${c.path}`);
}

/**
 * A command context wired to the fake: a real policy file in a temp dir,
 * OUTLOOK_POLICY set, ctx.command = 'calendar', and the fake Graph client.
 * setup() from policyTestUtils attaches the policy scaffolding.
 */
export async function ctxFor(
  argv: string[],
  opts: FakeCalendarOptions = {},
  policy: unknown = { allowCommands: ['calendar'] },
): Promise<CalendarTestCtx> {
  const s = await setup(argv, 'calendar', { policy });
  const fake = fakeCalendar(opts);
  s.ctx.client = fake.client;
  s.ctx.auth = fake.auth;
  return { ctx: s.ctx, out: s.out, err: s.err, calls: fake.calls };
}

/**
 * The same context WITHOUT setup()'s scaffolding: no policy file and no
 * OUTLOOK_POLICY. Used for "no policy at all means no clause".
 */
export function bareCtx(argv: string[], opts: FakeCalendarOptions = {}): CalendarTestCtx {
  const t = makeCtx(argv, {}, { command: 'calendar' });
  const fake = fakeCalendar(opts);
  t.ctx.client = fake.client;
  t.ctx.auth = fake.auth;
  return { ctx: t.ctx, out: t.out, err: t.err, calls: fake.calls };
}

/** Drive the calendar command and return the error it threw, if any. */
export async function run(ctx: { ctx: CommandContext }): Promise<unknown> {
  try {
    await calendarCommand.handler(ctx.ctx);
    return undefined;
  } catch (e) {
    return e;
  }
}

/** `calendar create` with an offset-carrying window and no attendees. */
export const createWith = (attendee?: string): string[] => [
  'create',
  '--subject',
  'Team sync',
  '--start',
  '2026-01-15T09:00:00Z',
  '--end',
  '2026-01-15T09:30:00Z',
  ...(attendee === undefined ? [] : ['--attendee', attendee]),
];