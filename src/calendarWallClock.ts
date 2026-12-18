/**
 * Parsing of local, zone-less datetimes for `outlook calendar`: validating and
 * normalising what the user typed, and turning a normalised value into a
 * comparable wall-clock number without ever involving the machine's time zone.
 *
 * Separated from calendarDateTime.ts so that file stays within the 350-line
 * source limit while these two exports remain available to calendarEventBody.ts.
 */

import { UsageError } from './errors.js';

/**
 * Accepted zone-less timed form: YYYY-MM-DD, then T (either case) or one
 * space, then HH:MM, optionally :SS, optionally a fraction of 1–7 digits.
 * Surrounding whitespace is trimmed by the caller before this is applied.
 */
export const ZONE_LESS_RE =
  /^(\d{4})-(\d{2})-(\d{2})[Tt ](\d{2}):(\d{2})(?::(\d{2})(\.\d{1,7})?)?$/;

/**
 * Validate and normalise a zone-less timed value. Returns the normalised
 * `YYYY-MM-DDTHH:MM:SS[.fraction]` string, or throws UsageError.
 *
 * "Valid field ranges" means what a civil calendar requires: month 1–12, a day
 * that exists in that month and year (leap years included), hour 0–23,
 * minute 0–59, second 0–59. Date.UTC is used to verify the day exists: if the
 * civil date rolls over (e.g. Feb 30 becomes Mar 2) the reconstructed date
 * will differ from the parsed one and the value is refused.
 */
export function parseZoneLess(trimmed: string, flagName: string): string {
  const m = ZONE_LESS_RE.exec(trimmed);
  if (m === null) {
    throw new UsageError(
      `--${flagName} "${trimmed}" is not a recognised datetime.\n` +
        `Accepted form: YYYY-MM-DDTHH:MM, YYYY-MM-DDTHH:MM:SS, or with a fraction up to 7 digits.\n` +
        `Example: --${flagName} 2026-01-15T09:00 or 2026-01-15T09:00:00.`,
    );
  }
  const yr = m[1] as string;
  const mo = m[2] as string;
  const dy = m[3] as string;
  const hr = m[4] as string;
  const mn = m[5] as string;
  const sc = m[6] as string | undefined;
  const fr = m[7] as string | undefined;
  const year = parseInt(yr, 10);
  const month = parseInt(mo, 10);
  const day = parseInt(dy, 10);
  const hour = parseInt(hr, 10);
  const minute = parseInt(mn, 10);
  const second = sc !== undefined ? parseInt(sc, 10) : 0;
  // Field range checks.
  if (month < 1 || month > 12) {
    throw new UsageError(
      `--${flagName} "${trimmed}": month ${month} is not in the range 1–12.`,
    );
  }
  if (hour > 23) {
    throw new UsageError(
      `--${flagName} "${trimmed}": hour ${hour} is not in the range 0–23.`,
    );
  }
  if (minute > 59) {
    throw new UsageError(
      `--${flagName} "${trimmed}": minute ${minute} is not in the range 0–59.`,
    );
  }
  if (second > 59) {
    throw new UsageError(
      `--${flagName} "${trimmed}": second ${second} is not in the range 0–59.`,
    );
  }
  // Day-exists check: Date.UTC rolls over invalid days (e.g. Feb 30 → Mar 2),
  // so reconstruct and compare.
  const stamp = Date.UTC(year, month - 1, day);
  const reconstructed = new Date(stamp);
  if (
    reconstructed.getUTCFullYear() !== year ||
    reconstructed.getUTCMonth() + 1 !== month ||
    reconstructed.getUTCDate() !== day
  ) {
    throw new UsageError(
      `--${flagName} "${trimmed}": day ${day} does not exist in ${yr}-${mo}.`,
    );
  }
  // Normalise: uppercase T, seconds always present, fraction kept as typed.
  const secPart = sc !== undefined ? `:${sc}` : ':00';
  const fracPart = fr !== undefined ? fr : '';
  return `${yr}-${mo}-${dy}T${hr}:${mn}${secPart}${fracPart}`;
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
  const yr = m[1] as string;
  const mo = m[2] as string;
  const dy = m[3] as string;
  const hr = m[4] as string;
  const mn = m[5] as string;
  const sc = m[6] as string | undefined;
  const fr = m[7] as string | undefined;
  const frac = fr !== undefined ? parseFloat(`0${fr}`) * 1000 : 0;
  return Date.UTC(
    parseInt(yr, 10),
    parseInt(mo, 10) - 1,
    parseInt(dy, 10),
    parseInt(hr, 10),
    parseInt(mn, 10),
    sc !== undefined ? parseInt(sc, 10) : 0,
    Math.round(frac),
  );
}
