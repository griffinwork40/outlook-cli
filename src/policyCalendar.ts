/**
 * The `calendar` policy clause — the code-level enforcement of the mailbox
 * owner's rule: nothing SENDS an invitation, update or cancellation, or
 * ACCEPTS/DECLINES a meeting for him, without his explicit OK.
 *
 * It runs for every mutating request issued by the `calendar` command, after
 * the allowCommands and request-path checks. A write to another mailbox's
 * calendar (--user) is refused unless calendar.allowUsers names that mailbox,
 * whatever the other switches say. Both switches default to FALSE
 * whenever a policy file is in force — including when the `calendar` key is
 * absent — because a bare "calendar" in allowCommands allows every calendar
 * subcommand, and respond/attendees are exactly the actions that reach other
 * people. Unknown request shapes are refused, not allowed: fail closed.
 *
 * Kept out of policyGuard.ts so that file stays under the size gate; the
 * event lookup is injected (like lookupSender) so the clause is unit-testable
 * without a network.
 */

import type { MutationPolicy } from './policy.js';
import type { RequestSpec } from './types.js';

export interface CalendarEventFacts {
  attendees?: unknown[];
  isOrganizer?: unknown;
}

export interface CalendarClauseInput {
  policy: MutationPolicy;
  spec: RequestSpec;
  dryRun: boolean;
  /** GET the event's attendees and organizer. Never called under dry-run. */
  lookupEvent: (path: string) => Promise<CalendarEventFacts | undefined>;
}

export type CalendarClauseResult =
  | { kind: 'refuse'; rule: string; reason: string }
  | { kind: 'allow'; eventCheck?: 'passed' | 'skipped-dry-run' };

/**
 * The paths the `calendar` command can emit carry the Graph base prefix
 * (/v1.0), so every pattern anchors on the calendar segment, not on ^.
 * /me/calendar/... or /users/{id}/calendar/....
 */
const CALENDAR_BASE = '/(?:me|users/[^/]+)/calendar';
const EVENTS = `${CALENDAR_BASE}/events`;

/** True when the path addresses exactly one event (an id, nothing after it). */
function isOneEventPath(path: string): boolean {
  return new RegExp(`${EVENTS}/[^/]+$`).test(path);
}

interface CalendarMatch {
  shape: 'create' | 'respond' | 'update' | 'delete';
  /** For update/delete: the event path to GET, to check attendees/organizer. */
  lookupPath?: string;
}

/**
 * Classify a mutating request. Mirrors what src/commands/calendar.ts can emit
 * and nothing else — `cancel` and `forward` are deliberately not implemented,
 * and anything else from the calendar command (an unexpected POST, a PATCH to
 * a sub-resource) falls through to the refuse-unknown rule.
 */
function classify(spec: RequestSpec): CalendarMatch | undefined {
  const method = spec.method.toUpperCase();
  const path = spec.url.replace(/^https?:\/\/[^/]*/i, '').split(/[?#]/)[0] ?? '';

  if (method === 'POST') {
    // Respond: POST .../events/{id}/accept|decline|tentativelyAccept.
    if (new RegExp(`${EVENTS}/[^/]+/(accept|decline|tentativelyAccept)$`).test(path)) {
      return { shape: 'respond' };
    }
    // Create: POST to an events collection (no id segment after /events).
    if (new RegExp(`${EVENTS}$`).test(path)) return { shape: 'create' };
    return undefined;
  }
  if (method === 'PATCH') {
    if (isOneEventPath(path)) return { shape: 'update', lookupPath: path };
    // The one other event mutation Graph offers: add openExtIds to
    // .../events/{id}/extensions — refuse as unrecognized rather than guess.
    return undefined;
  }
  if (method === 'DELETE') {
    // Exactly ONE event. A collection DELETE (DELETE .../calendar/events, no
    // id) is a mass cancellation with no single event to inspect: it falls
    // through to the unknown-shape refuse below, so it is refused in every
    // configuration — including with allowAttendees and under --dry-run.
    if (isOneEventPath(path)) return { shape: 'delete', lookupPath: path };
    return undefined;
  }
  return undefined;
}

function allowedOn(policy: MutationPolicy, key: 'allowAttendees' | 'allowRespond'): boolean {
  return policy.calendar?.[key] === true;
}

/**
 * The mailbox a `/users/{x}/calendar/...` request targets, decoded and
 * lower-cased; undefined for `/me/...`. An undecodable segment yields '' so
 * it can never equal an allowUsers entry (the request-path clause has already
 * refused malformed encodings before this runs).
 */
function targetUser(spec: RequestSpec): string | undefined {
  const path = spec.url.replace(/^https?:\/\/[^/]*/i, '').split(/[?#]/)[0] ?? '';
  const match = /\/users\/([^/]+)\/calendar(?:\/|$)/.exec(path);
  if (match === null) return undefined;
  try {
    return decodeURIComponent(match[1] ?? '').trim().toLowerCase();
  } catch {
    return '';
  }
}

function userAllowed(policy: MutationPolicy, user: string): boolean {
  if (user === '') return false;
  return (policy.calendar?.allowUsers ?? []).some((entry) => entry.trim().toLowerCase() === user);
}

const refuse = (rule: string, reason: string): CalendarClauseResult => ({ kind: 'refuse', rule, reason });

/**
 * Evaluate the clause for one mutating calendar request. The event lookup
 * (update/delete without allowAttendees) is awaited here; its errors
 * propagate, so the write does not happen.
 */
export async function evaluateCalendarClause(input: CalendarClauseInput): Promise<CalendarClauseResult> {
  const { policy, spec } = input;
  const match = classify(spec);

  if (match === undefined) {
    return refuse(
      'calendar',
      `unrecognized ${spec.method.toUpperCase()} request from the calendar command is not covered by the calendar policy`,
    );
  }

  // Another person's mailbox (--user) is off limits unless the policy names
  // it. Checked before everything else so no switch below can widen it.
  const user = targetUser(spec);
  if (user !== undefined && !userAllowed(policy, user)) {
    return refuse(
      'calendar.allowUsers',
      `writing to another mailbox's calendar (${user || 'unreadable address'}) requires that mailbox in calendar.allowUsers`,
    );
  }

  if (match.shape === 'respond') {
    if (!allowedOn(policy, 'allowRespond')) {
      return refuse(
        'calendar.allowRespond',
        'responding to a meeting (accept/decline/tentative) requires the calendar.allowRespond switch',
      );
    }
    return { kind: 'allow' };
  }

  if (match.shape === 'create') {
    // Fail closed: anything other than an absent or EMPTY attendees value
    // counts as "has attendees". A malformed attendees field (an object, a
    // string) might still make Graph invite people, so it never rides a
    // create without the explicit switch.
    const body = spec.body as { attendees?: unknown } | undefined;
    const attendees = body?.attendees;
    const hasAttendees =
      attendees !== undefined && !(Array.isArray(attendees) && attendees.length === 0);
    if (hasAttendees && !allowedOn(policy, 'allowAttendees')) {
      return refuse(
        'calendar.allowAttendees',
        'creating an event with attendees sends meeting requests; it requires the calendar.allowAttendees switch',
      );
    }
    return { kind: 'allow' };
  }

  // update / delete
  if (allowedOn(policy, 'allowAttendees')) return { kind: 'allow' };

  if (match.shape === 'update') {
    const body = spec.body as Record<string, unknown> | undefined;
    if (body !== undefined && 'attendees' in body) {
      return refuse(
        'calendar.allowAttendees',
        'a PATCH body containing "attendees" sends meeting updates (even an empty list notifies the attendees); it requires the calendar.allowAttendees switch',
      );
    }
  }

  // Under --dry-run stop here: the event lookup is a network call (same
  // reasoning as the move deny-list senderCheck). A collection DELETE never
  // reaches this line — classify() refuses it as an unknown shape even under
  // dry-run, in every configuration.
  if (input.dryRun) return { kind: 'allow', eventCheck: 'skipped-dry-run' };

  // Errors propagate: the write does not happen. Fail closed on an
  // unrecognizable lookup result too.
  const facts = await input.lookupEvent(match.lookupPath ?? '');
  if (facts === undefined || facts === null) {
    return refuse(
      'calendar.allowAttendees',
      'the event could not be inspected, so whether it has attendees or another organizer is unknown',
    );
  }
  if (!Array.isArray(facts.attendees)) {
    return refuse(
      'calendar.allowAttendees',
      'the event lookup returned no attendees field, so the check cannot pass',
    );
  }
  if (facts.attendees.length > 0) {
    return refuse(
      'calendar.allowAttendees',
      'the event has attendees: changing or deleting it sends updates or cancellations to them, and that requires the calendar.allowAttendees switch',
    );
  }
  if (facts.isOrganizer !== true) {
    return refuse(
      'calendar.allowAttendees',
      'the calendar owner is not the organizer of this event (deleting an attendee copy is undocumented), so the change requires the calendar.allowAttendees switch',
    );
  }
  return { kind: 'allow', eventCheck: 'passed' };
}