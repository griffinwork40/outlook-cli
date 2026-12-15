/**
 * Enforcement of the OUTLOOK_POLICY mutation policy (policy.ts).
 *
 * Called only from guardMutation (command.ts), the chokepoint every
 * state-changing Graph request already passes through, so no command can skip
 * it. With OUTLOOK_POLICY unset every function here is a no-op and behavior is
 * exactly as before.
 *
 * This is a guard INSIDE the CLI, not an operating-system boundary: a process
 * that can run arbitrary code as the same user can read the token cache and
 * call Graph directly. Its job is to keep an agent that drives the CLI inside
 * the lines it was given, and to fail closed when the policy cannot be read.
 */

import { dirname, resolve } from 'node:path';
import type { CommandContext } from './command.js';
import { PolicyRefusedError } from './errors.js';
import { POLICY_ENV, loadDenyList, loadPolicy, sameFolder, type MutationPolicy } from './policy.js';
import { evaluateCalendarClause } from './policyCalendar.js';
import type { RequestSpec } from './types.js';

export interface PolicyVerdict {
  policyPath: string;
  allowed: boolean;
  /** Which clause refused: policy-file, allowCommands, request-path, move.allowedDestinations, move, move.denySenders, calendar.* (from evaluateCalendarClause), or calendar (an unrecognised write from the calendar command, or a calendar-resource path reached from another command). */
  rule?: string;
  reason?: string;
  /** Deny-list status for a move into a protected destination. */
  senderCheck?: 'passed' | 'skipped-dry-run';
  /** Attendee/organizer check for a calendar event update or delete. */
  eventCheck?: 'passed' | 'skipped-dry-run';
}

export interface PolicyInput {
  env: Readonly<Record<string, string | undefined>> | undefined;
  /** Registered command name, e.g. "move" or "draft". */
  command: string | undefined;
  /** positionals[0] — the subcommand for draft/folders/rules. */
  subcommand: string | undefined;
  spec: RequestSpec;
  dryRun: boolean;
  /** GET the message's sender address. Never called under dry-run. */
  lookupSender: (messageId: string) => Promise<string | undefined>;
  /**
   * GET an event's attendees and organizer for the calendar clause. The path
   * arrives as the exact event path the write targets, so the lookup hits the
   * same mailbox (/me or /users/{id}). Never called under dry-run.
   */
  lookupEvent?: (path: string) => Promise<
    { attendees?: unknown[]; isOrganizer?: unknown } | undefined
  >;
  now?: () => number;
}

export function policyPath(
  env: Readonly<Record<string, string | undefined>> | undefined,
): string | undefined {
  const value = env?.[POLICY_ENV]?.trim();
  return value ? value : undefined;
}

function normalizeCommand(name: string): string {
  return name.trim().toLowerCase().replace(/\s+/g, ' ');
}

/** "draft create" is allowed by an entry of either "draft create" or "draft". */
function commandAllowed(policy: MutationPolicy, command: string, sub: string | undefined): boolean {
  const allowed = new Set(policy.allowCommands.map(normalizeCommand));
  const base = normalizeCommand(command);
  if (allowed.has(base)) return true;
  return sub !== undefined && allowed.has(normalizeCommand(`${base} ${sub}`));
}

/** Path part of the request URL, before any query string, without normalization. */
function rawPath(url: string): string {
  return url.replace(/^https?:\/\/[^/]*/i, '').split(/[?#]/)[0] ?? '';
}

/**
 * Message ids go into request paths unescaped, so an id such as
 * `../mailFolders/inbox` would turn "move one message" into "move a whole
 * folder" once the URL is normalized. Under a policy, refuse any path the
 * URL parser would rewrite.
 */
function unsafePathReason(url: string): string | undefined {
  for (const segment of rawPath(url).split('/')) {
    let decoded: string;
    try {
      decoded = decodeURIComponent(segment);
    } catch {
      return 'request path contains a malformed percent-encoding';
    }
    if (decoded === '.' || decoded === '..' || decoded.includes('\\') || decoded.includes('/')) {
      return 'request path contains a dot segment, backslash or encoded slash';
    }
    // Defense-in-depth: a legitimately constructed message id never contains
    // a bare '%' after one decode — a remaining '%' means double-encoding.
    if (decoded.includes('%')) {
      return 'request path contains a double-encoded percent sequence';
    }
  }
  return undefined;
}

interface MoveTarget {
  destination: string;
  messageId: string | undefined;
}

/**
 * Map a purge (DELETE /me/messages/{id}) to a logical destination of
 * "deleteditems" so move.allowedDestinations and move.denySenders apply.
 */
function purgeTarget(spec: RequestSpec): MoveTarget | undefined {
  if (spec.method.toUpperCase() !== 'DELETE') return undefined;
  const path = rawPath(spec.url);
  // Match /me/messages/{id} with no trailing path segment (not a sub-resource).
  const match = /\/me\/messages\/([^/]+)$/.exec(path);
  if (!match) return undefined;
  return { destination: 'deleteditems', messageId: match[1] };
}

/** A POST ending in /move (message or folder move); undefined for anything else. */
function moveTarget(spec: RequestSpec): MoveTarget | undefined {
  if (spec.method.toUpperCase() !== 'POST') return undefined;
  const path = rawPath(spec.url);
  if (!path.endsWith('/move')) return undefined;
  const body = spec.body as { destinationId?: unknown } | undefined;
  const destination = typeof body?.destinationId === 'string' ? body.destinationId : '';
  const match = /\/me\/messages\/([^/]+)\/move$/.exec(path);
  return { destination, messageId: match?.[1] };
}

/** Undefined when no policy is configured; otherwise the verdict for this request. */
export async function evaluatePolicy(input: PolicyInput): Promise<PolicyVerdict | undefined> {
  const path = policyPath(input.env);
  if (path === undefined) return undefined;
  const refuse = (rule: string, reason: string): PolicyVerdict => ({
    policyPath: path,
    allowed: false,
    rule,
    reason,
  });

  const loaded = await loadPolicy(path);
  if (!loaded.ok) return refuse('policy-file', loaded.reason);
  const policy = loaded.value;

  if (input.command === undefined) {
    return refuse('allowCommands', 'cannot determine which command issued this request');
  }
  if (!commandAllowed(policy, input.command, input.subcommand)) {
    const label = input.subcommand ? `${input.command} ${input.subcommand}` : input.command;
    return refuse('allowCommands', `'${label}' is not in allowCommands`);
  }

  const pathProblem = unsafePathReason(input.spec.url);
  if (pathProblem !== undefined) return refuse('request-path', pathProblem);

  // Fail closed: a mutating request whose path targets a calendar resource but
  // did NOT come from the `calendar` command is refused. No current command
  // does this; this guard ensures a future command cannot slip through.
  // Reads (GET/HEAD) are never passed to evaluatePolicy, but we check the
  // method here defensively so the rule stays correct if that ever changes.
  if (input.command !== 'calendar' && !['GET', 'HEAD'].includes(input.spec.method.toUpperCase())) {
    const rp = rawPath(input.spec.url);
    // Match whole path segments: /calendar, /calendars, /calendarView,
    // /calendarGroups, or /events under /me or /users/{id}.
    const calendarSegment = /\/(?:calendar|calendars|calendarView|calendarGroups|events)(?:\/|$)/i;
    // rawPath strips the host but keeps the full path including /v1.0 prefix.
    const calendarRoot = /\/(?:me|users\/[^/]+)\//i;
    if (calendarRoot.test(rp) && calendarSegment.test(rp)) {
      return refuse(
        'calendar',
        `calendar resource targeted by '${input.command}' command, not 'calendar'`,
      );
    }
  }

  // The calendar clause runs for every mutating request from the `calendar`
  // command, after allowCommands and request-path. Unknown shapes refuse.
  if (input.command === 'calendar') {
    const calendar = await evaluateCalendarClause({
      policy,
      spec: input.spec,
      dryRun: input.dryRun,
      lookupEvent: input.lookupEvent ?? (async () => undefined),
    });
    if (calendar.kind === 'refuse') return refuse(calendar.rule, calendar.reason);
    return {
      policyPath: path,
      allowed: true,
      ...(calendar.eventCheck === undefined ? {} : { eventCheck: calendar.eventCheck }),
    };
  }

  const move = moveTarget(input.spec) ?? purgeTarget(input.spec);
  if (move === undefined) return { policyPath: path, allowed: true };
  const { destination, messageId } = move;
  if (destination === '') return refuse('move', 'move request could not determine destination');

  const allowedDestinations = policy.move?.allowedDestinations;
  if (allowedDestinations !== undefined && !allowedDestinations.some((d) => sameFolder(d, destination))) {
    return refuse(
      'move.allowedDestinations',
      `destination '${destination}' is not in move.allowedDestinations`,
    );
  }

  const deny = policy.move?.denySenders;
  if (deny === undefined || !deny.destinations.some((d) => sameFolder(d, destination))) {
    return { policyPath: path, allowed: true };
  }

  const now = input.now ?? Date.now;
  const listFile = resolve(dirname(path), deny.file);
  const list = await loadDenyList(listFile, deny.maxAgeHours, now());
  if (!list.ok) return refuse('move.denySenders', `${list.reason}; moves to '${destination}' are refused`);
  if (messageId === undefined) {
    return refuse('move.denySenders', 'cannot identify the message, so its sender cannot be checked');
  }
  if (input.dryRun) return { policyPath: path, allowed: true, senderCheck: 'skipped-dry-run' };

  // Errors (auth, 404, throttling) propagate: the move does not happen.
  const sender = (await input.lookupSender(messageId))?.trim().toLowerCase();
  if (!sender) return refuse('move.denySenders', 'the message has no sender address to check');
  if (list.value.has(sender)) {
    return refuse('move.denySenders', `sender ${sender} is on the deny list for '${destination}'`);
  }
  return { policyPath: path, allowed: true, senderCheck: 'passed' };
}

/**
 * Commands that dispatch to named subcommands via positionals[0] (e.g. `draft
 * create`). For every other command positionals[0] is a resource id, not a
 * subcommand keyword, and must NOT be forwarded to commandAllowed.
 */
const SUBCOMMAND_COMMANDS = new Set(['draft', 'folders', 'rules', 'calendar', 'tasks']);

async function verdictFor(ctx: CommandContext, spec: RequestSpec): Promise<PolicyVerdict | undefined> {
  const subcommand =
    ctx.command !== undefined && SUBCOMMAND_COMMANDS.has(ctx.command)
      ? ctx.args.positionals[0]
      : undefined;
  return evaluatePolicy({
    env: ctx.env,
    command: ctx.command,
    subcommand,
    spec,
    dryRun: ctx.dryRun,
    lookupSender: async (messageId) => {
      // messageId arrives pre-encoded from the moveTarget/purgeTarget regex
      // capture. Decode then re-encode to normalise any exotic percent-sequences
      // and to be consistent with move.ts:messagePath (encodeURIComponent).
      const safeId = encodeURIComponent(decodeURIComponent(messageId));
      const message = await ctx.client.get<{ from?: { emailAddress?: { address?: string } } }>(
        `/me/messages/${safeId}`,
        { $select: 'from' },
      );
      return message?.from?.emailAddress?.address;
    },
    lookupEvent: async (eventPath) => {
      // eventPath arrives as the write target's path INCLUDING the Graph base
      // prefix (/v1.0/...), but client.get takes a path RELATIVE to that base
      // — strip it so the lookup actually hits the same mailbox. The trailing
      // id is already encodeURIComponent-wrapped by the calendar command;
      // re-encode after a decode to normalize exotic percent-sequences, as
      // lookupSender does. No match means an unexpected shape: the caller's
      // clause treats undefined as refuse, so this stays fail-closed.
      const match = /^(?:https?:\/\/[^/]+)?\/v1\.0(\/(?:me|users\/[^/]+)\/calendar\/events\/[^/]+)$/.exec(
        eventPath,
      );
      if (match === null) return undefined;
      const basePath = match[1] ?? '';
      const cut = basePath.lastIndexOf('/');
      const id = encodeURIComponent(decodeURIComponent(basePath.slice(cut + 1)));
      return ctx.client.get<{ attendees?: unknown[]; isOrganizer?: boolean }>(
        `${basePath.slice(0, cut)}/${id}`,
        { $select: 'attendees,isOrganizer' },
      );
    },
  });
}

/** Throws PolicyRefusedError (exit 4) when a configured policy refuses the request. */
export async function enforcePolicy(ctx: CommandContext, spec: RequestSpec): Promise<void> {
  const verdict = await verdictFor(ctx, spec);
  if (verdict === undefined || verdict.allowed) return;
  const rule = verdict.rule ?? 'policy';
  const reason = verdict.reason ?? 'refused';
  if (ctx.json) {
    ctx.out(
      JSON.stringify(
        { error: { code: 'PolicyRefused', rule, message: reason, policy: verdict.policyPath } },
        null,
        2,
      ),
    );
  }
  throw new PolicyRefusedError(rule, reason, verdict.policyPath);
}

/** For --dry-run: the verdict without any network call (undefined when no policy is set). */
export async function dryRunVerdict(
  ctx: CommandContext,
  spec: RequestSpec,
): Promise<PolicyVerdict | undefined> {
  return verdictFor({ ...ctx, dryRun: true }, spec);
}

export function renderVerdict(verdict: PolicyVerdict): string {
  const head = `Policy (${verdict.policyPath}):`;
  if (!verdict.allowed) return `${head} would REFUSE (${verdict.rule}): ${verdict.reason}`;
  if (verdict.senderCheck === 'skipped-dry-run') {
    return (
      `${head} would ALLOW unless the message's sender is on the deny list ` +
      `(the sender lookup is a network call, so --dry-run skipped it).`
    );
  }
  if (verdict.eventCheck === 'skipped-dry-run') {
    return (
      `${head} would ALLOW unless the event turns out to have attendees or another ` +
      `organizer (the event lookup is a network call, so --dry-run skipped it).`
    );
  }
  return `${head} would ALLOW this request.`;
}
