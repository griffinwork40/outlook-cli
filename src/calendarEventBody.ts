/**
 * Building the Graph event body for `outlook calendar create` / `update`.
 *
 * Safety-relevant: this is the shape the calendar policy clause inspects, so
 * the flags a caller can pass and the fields that reach the wire are kept in
 * one place. `--attendee` on an UPDATE replaces the whole attendee list (a
 * PATCH merges properties, not collections) — the CLI says so rather than
 * letting a caller think one attendee was added. Time zones follow the
 * never-guess rule in calendarDateTime.ts; `--all-day` takes inclusive first
 * and last day and converts the last into Graph's exclusive end.
 */

import { UsageError } from './errors.js';
import { parseAllDaySpan, parseTimed, timezoneFlag } from './calendarDateTime.js';
import { wallClockMs } from './calendarWallClock.js';
import type { CommandContext } from './command.js';

export interface AttendeeFlag {
  address: string;
  type: 'required' | 'optional';
}

export interface EventBody {
  subject?: string;
  start?: { dateTime: string; timeZone: string };
  end?: { dateTime: string; timeZone: string };
  isAllDay?: boolean;
  body?: { contentType: 'text' | 'html'; content: string };
  location?: { displayName: string };
  attendees?: { emailAddress: { address: string }; type: string }[];
  showAs?: string;
  sensitivity?: string;
  isReminderOn?: boolean;
  reminderMinutesBeforeStart?: number;
}

/** Graph's showAs values; the CLI refuses anything else rather than guess. */
export const SHOW_AS = ['free', 'tentative', 'busy', 'oof', 'workingElsewhere'] as const;

/** Repeatable `--attendee mail@x[optional]`; a trailing "optional" marks the type. */
function attendeeFlags(ctx: CommandContext): AttendeeFlag[] | undefined {
  const raw = ctx.args.strAll('attendee');
  if (raw.length === 0) return undefined;
  return raw.map((entry) => {
    const optional = /(?:^|\s)optional$/i.test(entry);
    const address = (optional ? entry.replace(/\s*optional$/i, '') : entry).trim();
    if (!/^[^@\s]+@[^@\s]+$/.test(address)) {
      throw new UsageError(`--attendee "${entry}" is not an email address.`);
    }
    return { address, type: optional ? 'optional' : 'required' } as const;
  });
}

function showAsFlag(ctx: CommandContext): string | undefined {
  const raw = ctx.args.str('show-as');
  if (raw === undefined) return undefined;
  const value = SHOW_AS.find((name) => name.toLowerCase() === raw.toLowerCase());
  if (value === undefined) {
    throw new UsageError(`--show-as must be one of ${SHOW_AS.join('|')}, got "${raw}".`);
  }
  return value;
}

function reminderFlag(ctx: CommandContext): number | undefined {
  const raw = ctx.args.num('reminder');
  if (raw === undefined) return undefined;
  if (!Number.isInteger(raw) || raw < 0) {
    throw new UsageError(`--reminder takes whole minutes from 0, got "${raw}".`);
  }
  return raw;
}

function timingFlags(ctx: CommandContext, body: EventBody): void {
  const showAs = showAsFlag(ctx);
  if (showAs !== undefined) body.showAs = showAs;
  // Graph's sensitivity is the visibility switch; --private is the honest name
  // for it on the command line.
  if (ctx.args.bool('private')) body.sensitivity = 'private';
  const reminder = reminderFlag(ctx);
  if (reminder !== undefined) {
    body.isReminderOn = true;
    body.reminderMinutesBeforeStart = reminder;
  }
}

/** The all-day span: inclusive first/last day in, Graph's exclusive end out. */
function allDayTiming(ctx: CommandContext, body: EventBody): void {
  const startRaw = ctx.args.str('start');
  if (startRaw === undefined) throw new UsageError('--all-day requires --start <date> (YYYY-MM-DD).');
  // calendarHandler already ran --timezone through timezoneFlag; parseAllDaySpan
  // re-validates, so this stays correct if that ever changes.
  const tz = timezoneFlag(ctx.args.str('timezone'));
  const { start, end } = parseAllDaySpan(startRaw, ctx.args.str('end'), tz);
  body.isAllDay = true;
  body.start = start;
  body.end = end;
}

function timedTiming(ctx: CommandContext, body: EventBody): void {
  const startRaw = ctx.args.str('start');
  const endRaw = ctx.args.str('end');
  if (startRaw === undefined && endRaw === undefined) return;
  if (startRaw === undefined) throw new UsageError('--end without --start: pass both, or neither.');
  if (endRaw === undefined) throw new UsageError('--start without --end: pass both.');
  const tz = timezoneFlag(ctx.args.str('timezone'));
  const start = parseTimed(startRaw, tz, 'start');
  const end = parseTimed(endRaw, tz, 'end');
  // Compare wall-clock positions only when start and end carry the same zone
  // string — a mixed pair (e.g. one offset-converted to UTC, the other still
  // in a named zone) cannot be compared by wall-clock alone and is left for
  // Graph to validate. Zone-less values are always normalised by parseTimed
  // so wallClockMs resolves them; wallClockMs still returns undefined for
  // offset-bearing strings (defensive), which also skips the check.
  if (start.timeZone === end.timeZone) {
    const startMs = wallClockMs(start.dateTime);
    const endMs = wallClockMs(end.dateTime);
    if (startMs !== undefined && endMs !== undefined && endMs <= startMs) {
      throw new UsageError('--end must be after --start.');
    }
  }
  body.start = start;
  body.end = end;
  // Explicit, so moving an all-day entry to a timed slot does not leave it
  // flagged all-day with times Graph would then reject or discard.
  body.isAllDay = false;
}

function textFlags(ctx: CommandContext, body: EventBody): void {
  const text = ctx.args.str('body');
  const html = ctx.args.str('body-html');
  if (text !== undefined && html !== undefined) {
    throw new UsageError('Pass --body or --body-html, not both.');
  }
  if (text !== undefined) body.body = { contentType: 'text', content: text };
  if (html !== undefined) body.body = { contentType: 'html', content: html };
  const location = ctx.args.str('location');
  if (location !== undefined) body.location = { displayName: location };
}

/** Only the fields the caller actually supplied; an absent flag stays absent. */
export function eventBody(ctx: CommandContext): EventBody {
  const body: EventBody = {};
  const subject = ctx.args.str('subject');
  if (subject !== undefined) body.subject = subject;

  if (ctx.args.bool('all-day')) allDayTiming(ctx, body);
  else timedTiming(ctx, body);
  textFlags(ctx, body);
  timingFlags(ctx, body);

  const attendees = attendeeFlags(ctx);
  if (attendees !== undefined && attendees.length > 0) {
    body.attendees = attendees.map((a) => ({
      emailAddress: { address: a.address },
      type: a.type,
    }));
  }
  return body;
}