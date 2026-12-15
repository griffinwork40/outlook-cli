/**
 * To Do date/time encoding for `outlook tasks`.
 *
 * Safety-relevant: the "never guess a time zone" rule from the calendar half of
 * this feature applies here too. A datetime string that carries an offset or a
 * trailing `Z` is unambiguous and is normalised to UTC. A bare date or datetime
 * WITHOUT an offset is a *local* value and REQUIRES an explicit --timezone, else
 * UsageError — otherwise a machine on one zone would silently book reminders in
 * another.
 *
 * Date-only --due (YYYY-MM-DD): encoded as a dateTimeTimeZone at midnight in the
 * resolved zone, which is how Microsoft To Do itself stores an all-day due date
 * (see the To Do API overview / dateTimeTimeZone resource). --timezone is
 * required for a date-only value too, since midnight depends on the zone.
 *
 * Shape, not parsing, decides validity: every value must match an explicit
 * regex before any Date is involved, and Graph-bound datetimes must carry
 * seconds (Graph rejects dateTimeTimeZone values without them). `Date` parsing
 * is lenient enough to accept garbage like `2026-13-45T99:00` — that must be a
 * usage error, never a forwarded value.
 */

import { UsageError } from './errors.js';

/** A Graph dateTimeTimeZone value. */
export interface DateTimeTimeZone {
  dateTime: string;
  timeZone: string;
}

const DATE_ONLY = /^\d{4}-\d{2}-\d{2}$/;
/** Bare date + time + explicit offset (+HH:mm / -HH:mm / Z) — unambiguous. */
const OFFSET_DATETIME = /^\d{4}-\d{2}-\d{2}[Tt]\d{2}:\d{2}(:\d{2}(\.\d{1,7})?)?(?:[+-]\d{2}:\d{2}|[Zz])$/;
/**
 * A bare (no-offset) datetime: date + time, seconds mandatory. Graph rejects a
 * dateTimeTimeZone value without seconds, so the shape is checked here rather
 * than forwarded and let to fail upstream.
 */
const BARE_DATETIME = /^\d{4}-\d{2}-\d{2}[Tt]\d{2}:\d{2}:\d{2}(\.\d{1,7})?$/;

/**
 * Resolve a caller-supplied datetime (or date-only) into a Graph
 * dateTimeTimeZone. `--timezone` supplies the zone when the value is local; an
 * offset-bearing value is converted to UTC and needs no --timezone.
 *
 * @param raw       the flag value (date-only YYYY-MM-DD, or ISO datetime)
 * @param timezone  value of --timezone, or undefined
 * @param flagName  the flag being parsed, for the usage-error message
 */
export function toDateTimeTimeZone(
  raw: string,
  timezone: string | undefined,
  flagName: string,
): DateTimeTimeZone {
  const value = raw.trim();
  if (value.length === 0) {
    throw new UsageError(`--${flagName} requires a value (YYYY-MM-DD or ISO datetime).`);
  }

  // Offset-bearing (or Z): unambiguous. Shape-check first, then normalise; the
  // Date is only reached for values that already look like a full datetime, and
  // the epoch check rejects impossible ones Date itself would silently accept
  // (e.g. month 13 rolling into the next year). --timezone is ignored.
  if (OFFSET_DATETIME.test(value)) {
    const parsed = new Date(value);
    if (Number.isNaN(parsed.getTime())) {
      throw new UsageError(`--${flagName} "${raw}" is not a valid datetime.`);
    }
    return { dateTime: parsed.toISOString(), timeZone: 'UTC' };
  }

  // Local value: a zone must be supplied, no guessing. Checked before the shape
  // so a bare value keeps the more actionable "pass --timezone" error.
  const zone = timezone === undefined ? '' : timezone.trim();
  if (zone.length === 0) {
    throw new UsageError(
      `--${flagName} "${raw}" has no time zone. Pass --timezone <tz> (a Windows or IANA name) ` +
        `or include an offset (e.g. 2026-12-15T09:00:00Z) so the value is unambiguous.`,
    );
  }

  // Date-only: midnight in the resolved zone. The regex pins the shape; the
  // calendar check rejects dates that do not exist (2026-02-30 etc).
  if (DATE_ONLY.test(value)) {
    if (!validCalendarDate(value)) {
      throw new UsageError(`--${flagName} "${raw}" is not a valid calendar date.`);
    }
    return { dateTime: `${value}T00:00:00`, timeZone: zone };
  }

  // Bare datetime without offset: accepted as a local wall-clock in the zone.
  // The regex is the validator — date, T, hour, minute and SECONDS, so what is
  // forwarded always satisfies Graph's dateTimeTimeZone shape (no seconds is
  // rejected upstream, and Date-parsing garbage never gets here). Sent through
  // unchanged with the given zone.
  if (!BARE_DATETIME.test(value)) {
    throw new UsageError(
      `--${flagName} "${raw}" is not a valid datetime. Expected YYYY-MM-DD or ` +
        `YYYY-MM-DDThh:mm:ss, optionally with an offset (e.g. -05:00) or Z.`,
    );
  }
  const [datePart, timePart] = value.split(/[Tt]/);
  const [hour, minute, second] = (timePart ?? '').split(':');
  if (!validCalendarDate(datePart ?? '') || !validTime(hour, minute, second)) {
    throw new UsageError(`--${flagName} "${raw}" is not a valid datetime.`);
  }
  return { dateTime: value, timeZone: zone };
}

/** True when hh:mm:ss(.fff) names a real wall-clock time (leap seconds aside). */
function validTime(hour: string | undefined, minute: string | undefined, secondWithFraction: string | undefined): boolean {
  // Strip the optional fraction before parsing: "00.500" is not a Number.
  const second = secondWithFraction === undefined ? undefined : secondWithFraction.split('.')[0];
  const h = Number(hour);
  const m = Number(minute);
  const s = Number(second);
  return (
    hour !== undefined && minute !== undefined && second !== undefined &&
    Number.isInteger(h) && h >= 0 && h <= 23 &&
    Number.isInteger(m) && m >= 0 && m <= 59 &&
    Number.isInteger(s) && s >= 0 && s <= 59
  );
}

/** True when YYYY-MM-DD is a real calendar date (rejects 2026-02-30 etc). */
function validCalendarDate(value: string): boolean {
  const [y, m, d] = value.split('-').map((n) => Number(n));
  if (y === undefined || m === undefined || d === undefined) return false;
  const dt = new Date(Date.UTC(y ?? 0, (m ?? 1) - 1, d ?? 1));
  return (
    dt.getUTCFullYear() === y &&
    dt.getUTCMonth() === (m ?? 1) - 1 &&
    dt.getUTCDate() === d &&
    m >= 1 &&
    m <= 12 &&
    d >= 1 &&
    d <= 31
  );
}