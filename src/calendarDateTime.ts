/**
 * Calendar datetime parsing for `outlook calendar` — the NEVER-GUESS rule.
 *
 * A datetime that carries an offset (±HH:MM) or `Z` is unambiguous: convert it
 * to UTC and send `timeZone: "UTC"` to Graph. A datetime WITHOUT an offset is
 * ambiguous until the user says which zone they meant, so it REQUIRES
 * `--timezone` (passed through to Graph verbatim, Windows or IANA name) —
 * guessing a zone from the machine's locale is exactly the failure this file
 * exists to prevent, because it silently books meetings at the wrong hour.
 *
 * All-day entries take dates (YYYY-MM-DD) and also require `--timezone`:
 * Graph wants midnight-to-midnight in one named zone and treats the end as
 * exclusive.
 */

import { UsageError } from './errors.js';

export interface CalendarDateTime {
  /** What is sent to Graph as dateTime. */
  dateTime: string;
  /** What is sent to Graph as timeZone. */
  timeZone: string;
}

/**
 * A date with an explicit zone offset or Z: `/2026-01-15T09:00:00Z/`,
 * `/2026-01-15T09:00+02:00/`, with or without fractional seconds. A bare
 * `HH:MM` is a TIME, not a date, and stays ambiguous.
 */
const OFFSET_RE =
  /^\d{4}-\d{2}-\d{2}[Tt ]\d{2}:\d{2}(:\d{2}(\.\d+)?)?([Zz]|[+-]\d{2}:?\d{2})$/;

const DATE_ONLY_RE = /^\d{4}-\d{2}-\d{2}$/;

/**
 * A time zone name is passed through to Graph verbatim, so the only thing worth
 * refusing is a value that cannot be a name or that could corrupt the header it
 * ends up in. Windows display names are the FIRST-CLASS case here, not an edge
 * case: "Eastern Standard Time", "W. Europe Standard Time", "E. South America
 * Standard Time" and "UTC-02" are what Windows calendars actually report, and
 * they contain spaces and dots. IANA names ("America/New_York") are too.
 * Refused: quotes (header injection), backslash, control characters (CR/LF are
 * header injection), other punctuation Graph would not accept, and absurd
 * lengths.
 */
const MAX_TZ_LEN = 100;

/** One token of a zone name: "UTC", "New_York", "Standard", "UTC-02", "GMT+3". */
const TZ_TOKEN_RE = /^[A-Za-z0-9][A-Za-z0-9._+/-]*$/;

function validTimezone(raw: string): string {
  // CR and LF are refused BEFORE the trim: a newline inside a header value is
  // header injection, and trimming it away would let the payload through.
  if (/[\r\n]/.test(raw)) {
    throw new UsageError(
      `--timezone must be a Windows or IANA zone name, got "${raw}".\n` +
        `A line break is not part of any zone name.`,
    );
  }
  const tz = raw.trim();
  // Every token must look like a name: no "a//b" (an empty token), and no
  // "not a zone" (three single-letter words is neither a Windows display name
  // nor an IANA location).
  const shaped =
    tz.length > 0 &&
    tz.length <= MAX_TZ_LEN &&
    /^[A-Za-z][A-Za-z0-9 ._+/-]*$/.test(tz) &&
    tz.split(' ').every((part) => TZ_TOKEN_RE.test(part) && part.length >= 2) &&
    // No doubled separators anywhere ("a//b", "UTC//x"): not a name in either
    // naming scheme, and the kind of thing a mangled value turns into.
    !/\/\/|--/.test(tz) &&
    !tz.includes('  ');
  if (!shaped) {
    throw new UsageError(
      `--timezone must be a Windows or IANA zone name, got "${raw}".\n` +
        `Examples: --timezone "Eastern Standard Time", --timezone "W. Europe Standard Time", ` +
        `--timezone America/New_York, --timezone UTC.`,
    );
  }
  return tz;
}

/**
 * A window bound for `calendar list`'s calendarView query. Graph treats a
 * startDateTime/endDateTime WITHOUT an offset or `Z` as UTC no matter which
 * zone the Prefer header names, so a zone-less bound would be silently
 * re-interpreted — and --timezone on a read only controls how times are
 * PRINTED, never how they are interpreted. So: offset or Z is required here.
 */
export function parseWindowBound(value: string, flagName: string): string {
  const trimmed = value.trim();
  assertParsable(trimmed, flagName);
  if (!OFFSET_RE.test(trimmed)) {
    throw new UsageError(
      `--${flagName} must carry a time zone offset or Z (e.g. 2026-01-15T09:00:00-05:00 or ...Z).\n` +
        `calendarView treats an offset-less bound as UTC whatever --timezone says, so an ` +
        `offset-less window would be silently shifted. --timezone only changes the zone the ` +
        `printed times are shown in; it does not read the window.`,
    );
  }
  return trimmed;
}

/**
 * Convert a value that carried an offset into Graph's dateTimeTimeZone form:
 * the UTC LOCAL datetime with NO trailing Z, plus the zone name. Graph's
 * dateTimeTimeZone is (local wall time, zone), not an instant — sending
 * "2026-01-15T09:00:00Z" with timeZone "UTC" describes a different instant
 * than the one the caller wrote. The Z form belongs to calendarView's query
 * parameters only, which is why the two live in separate functions.
 */
function toUtcLocal(value: string): { dateTime: string; timeZone: string } {
  // Drop the Z and any all-zeros milliseconds; keep real fractional seconds —
  // Graph parses ISO 8601 either way, and "...09:00:00.000" is just noise.
  const iso = new Date(value).toISOString().replace(/Z$/, '');
  return { dateTime: iso.replace(/\.000$/, ''), timeZone: 'UTC' };
}

/** Reject a value Graph cannot parse as a date, without rewriting it. */
function assertParsable(value: string, flagName: string): void {
  if (Number.isNaN(Date.parse(value))) {
    throw new UsageError(`--${flagName} is not a valid date: "${value}".`);
  }
}

/**
 * Parse a timed value. With no offset it is ambiguous and `timezone` is
 * required; the value is forwarded to Graph exactly as given. With an offset
 * or Z it is converted to UTC and the zone is "UTC".
 */
export function parseTimed(value: string, timezone: string | undefined, flagName: string): CalendarDateTime {
  assertParsable(value, flagName);
  if (OFFSET_RE.test(value.trim())) {
    return toUtcLocal(value.trim());
  }
  if (DATE_ONLY_RE.test(value.trim())) {
    throw new UsageError(
      `--${flagName} needs a time as well as a date (e.g. 2026-01-15T09:00); use --all-day for an all-day entry.`,
    );
  }
  if (timezone === undefined) {
    throw new UsageError(
      `--${flagName} "${value}" has no time zone offset, so the zone would be a guess.\n` +
        `Pass --timezone <Windows or IANA name> (e.g. --timezone "Eastern Standard Time"), ` +
        `or write the value with an offset (e.g. 2026-01-15T09:00:00-05:00 or ...Z).`,
    );
  }
  return { dateTime: value, timeZone: validTimezone(timezone) };
}

/**
 * Parse an all-day date: YYYY-MM-DD only, `--timezone` always required.
 * Graph encodes all-day as midnight in the named zone; the end is exclusive.
 */
export function parseAllDayDate(value: string, timezone: string | undefined, flagName: string): CalendarDateTime {
  const trimmed = value.trim();
  if (!DATE_ONLY_RE.test(trimmed) || Number.isNaN(Date.parse(trimmed))) {
    throw new UsageError(
      `--${flagName} with --all-day takes a date (YYYY-MM-DD), got "${value}".`,
    );
  }
  if (timezone === undefined) {
    throw new UsageError(
      `--all-day requires --timezone <Windows or IANA name>: Graph wants midnight-to-midnight in one named zone.`,
    );
  }
  // Graph's dateTime is a date AND a time; all-day means midnight in the zone.
  return { dateTime: `${trimmed}T00:00:00`, timeZone: validTimezone(timezone) };
}

/** `--timezone` value when present, normalized; undefined when the flag is absent. */
export function timezoneFlag(raw: string | undefined): string | undefined {
  if (raw === undefined) return undefined;
  return validTimezone(raw);
}

/**
 * The list window, in Graph's calendarView form. startDateTime and
 * endDateTime are both required by Graph; the default window is now through
 * now + 7 days. Both bounds must carry an offset or Z (see parseWindowBound) —
 * --timezone is deliberately NOT consulted, because calendarView ignores it.
 */
export const DEFAULT_WINDOW_DAYS = 7;

export function parseWindow(
  startRaw: string | undefined,
  endRaw: string | undefined,
): { startDateTime: string; endDateTime: string } {
  const start = startRaw ?? new Date().toISOString();
  const end = endRaw ?? new Date(Date.now() + DEFAULT_WINDOW_DAYS * 86_400_000).toISOString();
  const startDateTime = parseWindowBound(start, 'start');
  const endDateTime = parseWindowBound(end, 'end');
  if (new Date(endDateTime).getTime() <= new Date(startDateTime).getTime()) {
    throw new UsageError('--end must be after --start.');
  }
  return { startDateTime, endDateTime };
}

/**
 * Parse a zone-less local datetime string into a wall-clock millisecond number
 * for SAME-ZONE ordering only. Accepts `YYYY-MM-DD[T ]HH:MM[:SS[.fraction]]`.
 * Returns undefined for any shape that does not match — the caller must skip
 * the comparison and let Graph validate instead.
 *
 * Uses Date.UTC so the result is the same on every machine regardless of the
 * local time zone: we are comparing wall-clock positions, not instants.
 */
export function wallClockMs(dt: string): number | undefined {
  // Covers: 2026-03-08T02:30:00, 2026-03-08T02:30, 2026-03-08 02:30:00.5
  const m = /^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})(?::(\d{2})(\.\d+)?)?$/.exec(dt);
  if (m === null) return undefined;
  const [, yr, mo, dy, hr, mn, sc, fr] = m;
  const frac = fr !== undefined ? parseFloat(`0${fr}`) * 1000 : 0;
  return Date.UTC(
    parseInt(yr as string, 10),
    parseInt(mo as string, 10) - 1,
    parseInt(dy as string, 10),
    parseInt(hr as string, 10),
    parseInt(mn as string, 10),
    sc !== undefined ? parseInt(sc, 10) : 0,
    Math.round(frac),
  );
}

/** Next calendar day after `date` (YYYY-MM-DD), computed on the civil date. */
export function nextDay(date: string): string {
  const stamp = new Date(`${date}T00:00:00Z`).getTime();
  if (Number.isNaN(stamp)) throw new UsageError(`not a valid date: "${date}".`);
  return new Date(stamp + 86_400_000).toISOString().slice(0, 10);
}

/**
 * An all-day span: `--start`/`--end` are the FIRST and LAST day, both
 * inclusive, which is what a person means by "three days". Graph wants
 * midnight-to-midnight in one zone with an EXCLUSIVE end, so the end is
 * converted to the next day's midnight. A missing --end is a single day.
 */
export function parseAllDaySpan(
  startRaw: string,
  endRaw: string | undefined,
  timezone: string | undefined,
): { start: CalendarDateTime; end: CalendarDateTime } {
  const start = parseAllDayDate(startRaw, timezone, 'start');
  if (endRaw === undefined) {
    return { start, end: parseAllDayDate(nextDay(startRaw), timezone, 'end') };
  }
  const end = parseAllDayDate(endRaw, timezone, 'end');
  // Both are YYYY-MM-DD, so lexical order IS chronological order.
  if (endRaw < startRaw) {
    throw new UsageError(`--end ${endRaw} is before --start ${startRaw}: an all-day --end is the LAST day.`);
  }
  return { start, end: parseAllDayDate(nextDay(endRaw), timezone, 'end') };
}