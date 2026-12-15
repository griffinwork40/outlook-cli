/**
 * Tests for calendarDateTime.ts — the never-guess rule. A zone-less datetime
 * is usable ONLY with an explicit --timezone; with no zone it is a UsageError
 * that says so. A value carrying an offset or Z never needs a zone. A bare
 * date is refused for timed flags and accepted (with a zone) only for
 * --all-day. Zone names are shape-checked, forwarded to Graph verbatim.
 */

import { describe, expect, it } from 'vitest';
import { UsageError } from './errors.js';
import {
  DEFAULT_WINDOW_DAYS,
  parseAllDayDate,
  parseAllDaySpan,
  parseTimed,
  parseWindow,
  timezoneFlag,
  wallClockMs,
} from './calendarDateTime.js';

describe('timezoneFlag', () => {
  it('passes a valid zone name through verbatim', () => {
    expect(timezoneFlag('UTC')).toBe('UTC');
    expect(timezoneFlag('America/New_York')).toBe('America/New_York');
    expect(timezoneFlag('  UTC  ')).toBe('UTC');
  });

  it('accepts Windows display names — spaces and dots are the norm, not the edge', () => {
    // These are Graph's canonical Windows zone names and the examples this
    // module's own error message gives; rejecting them was the bug.
    for (const name of [
      'Eastern Standard Time',
      'W. Europe Standard Time',
      'E. South America Standard Time',
      'GMT Standard Time',
      'UTC-02',
      'Central European Standard Time',
    ]) {
      expect(timezoneFlag(name), name).toBe(name);
    }
  });

  it('rejects values that are not zone names', () => {
    expect(() => timezoneFlag('')).toThrow(UsageError);
    expect(() => timezoneFlag('a//b')).toThrow(UsageError);
    expect(() => timezoneFlag('not a zone')).toThrow(UsageError);
  });

  it('rejects anything that could corrupt the Prefer header', () => {
    expect(() => timezoneFlag('UTC"\r\nX-Evil: 1')).toThrow(UsageError);
    expect(() => timezoneFlag('UTC"')).toThrow(UsageError);
    expect(() => timezoneFlag("UTC'")).toThrow(UsageError);
    expect(() => timezoneFlag('UTC\\x')).toThrow(UsageError);
    expect(() => timezoneFlag(`UTC${String.fromCharCode(10)}`)).toThrow(UsageError);
    // A tab is legitimate inside a quoted IANA region ("Etc/GMT+12\tVancouver").
    expect(() => timezoneFlag(`UTC${'x'.repeat(120)}`)).toThrow(UsageError);
  });

  it('rejects zone names containing parentheses (not part of any real zone)', () => {
    expect(() => timezoneFlag('UTC(x)')).toThrow(UsageError);
    expect(() => timezoneFlag('Etc/GMT(+1)')).toThrow(UsageError);
  });

  it('undefined passes through (whether a zone is REQUIRED is the caller\'s call)', () => {
    expect(timezoneFlag(undefined)).toBeUndefined();
  });
});

describe('parseTimed', () => {
  it('a value with an offset or Z needs no zone and is converted to UTC', () => {
    // dateTimeTimeZone is (LOCAL wall time, zone) — no trailing Z, or Graph
    // reads the Z as part of the local time and shifts the event again.
    expect(parseTimed('2026-01-15T09:00:00Z', undefined, 'start')).toEqual({
      dateTime: '2026-01-15T09:00:00',
      timeZone: 'UTC',
    });
    expect(parseTimed('2026-01-15T09:00:00-05:00', undefined, 'start')).toEqual({
      dateTime: '2026-01-15T14:00:00',
      timeZone: 'UTC',
    });
    expect(parseTimed('2026-01-15T09:00:00+02:00', undefined, 'start').dateTime).toBe('2026-01-15T07:00:00');
    // Fractional seconds are preserved (ISO 8601); only the Z is dropped.
    expect(parseTimed('2026-01-15T09:00:00.500Z', undefined, 'start')).toEqual({
      dateTime: '2026-01-15T09:00:00.500',
      timeZone: 'UTC',
    });
  });

  it('a zone-less value WITHOUT --timezone throws a UsageError naming the fix — never a guess', () => {
    expect(() => parseTimed('2026-01-15T09:00:00', undefined, 'start')).toThrow(/--timezone/);
  });

  it('a zone-less value WITH --timezone is forwarded verbatim with that zone', () => {
    expect(parseTimed('2026-01-15T09:00:00', 'America/New_York', 'start')).toEqual({
      dateTime: '2026-01-15T09:00:00',
      timeZone: 'America/New_York',
    });
  });

  it('rejects unparseable input and date-only input for timed flags', () => {
    expect(() => parseTimed('not-a-date', 'UTC', 'start')).toThrow(UsageError);
    expect(() => parseTimed('2026-01-15', 'UTC', 'start')).toThrow(/--all-day/);
  });

  it('rejects a malformed zone name (three loose words is not a zone)', () => {
    expect(() => parseTimed('2026-01-15T09:00:00', 'not a zone', 'start')).toThrow(UsageError);
  });

  it('forwards a Windows display name verbatim', () => {
    expect(parseTimed('2026-01-15T09:00:00', 'Eastern Standard Time', 'start')).toEqual({
      dateTime: '2026-01-15T09:00:00',
      timeZone: 'Eastern Standard Time',
    });
  });
});

describe('parseAllDayDate', () => {
  it('accepts a bare date, always with a zone', () => {
    expect(parseAllDayDate('2026-01-15', 'UTC', 'start')).toEqual({
      dateTime: '2026-01-15T00:00:00',
      timeZone: 'UTC',
    });
  });

  it('requires --timezone (Graph wants midnight-to-midnight in one named zone)', () => {
    expect(() => parseAllDayDate('2026-01-15', undefined, 'start')).toThrow(/--timezone/);
  });

  it('rejects anything that is not YYYY-MM-DD', () => {
    expect(() => parseAllDayDate('2026-01-15T09:00:00', 'UTC', 'start')).toThrow(UsageError);
    expect(() => parseAllDayDate('2026-13-40', 'UTC', 'start')).toThrow(UsageError);
  });
});

describe('parseWindow', () => {
  it('defaults to now..+DEFAULT_WINDOW_DAYS, with offsets (UTC)', () => {
    const w = parseWindow(undefined, undefined);
    expect(w.startDateTime).toMatch(/Z$/);
    expect(w.endDateTime).toMatch(/Z$/);
    const span = Date.parse(w.endDateTime) - Date.parse(w.startDateTime);
    expect(span).toBe(DEFAULT_WINDOW_DAYS * 86_400_000);
  });

  it('a fully-qualified window needs no timezone', () => {
    const w = parseWindow('2026-01-15T09:00:00Z', '2026-01-15T17:00:00Z');
    expect(w.startDateTime).toBe('2026-01-15T09:00:00Z');
    expect(w.endDateTime).toBe('2026-01-15T17:00:00Z');
  });

  // calendarView reads an offset-less bound as UTC whatever the Prefer header
  // says, so --timezone can never rescue one: it is a usage error, always.
  //
  // parseWindow takes NO zone parameter (calendarDateTime.ts:184) — the window
  // is the request's startDateTime/endDateTime pair, which Graph always reads
  // in the bound's own offset, so --timezone is not part of its contract. The
  // refusal is therefore unconditional: the zone-less bound is rejected before
  // any zone could be consulted, and the message explains that --timezone only
  // changes the printed zone. That is the stronger form of the guarantee: a
  // reader who adds a zone parameter back would silently re-open the shift.
  it('refuses a zone-less bound and says why, with no zone parameter to rescue it', () => {
    expect(parseWindow.length).toBe(2);
    expect(() => parseWindow('2026-01-15T09:00:00', undefined)).toThrow(/offset or Z/);
    expect(() => parseWindow('2026-01-15T09:00:00', undefined)).toThrow(/calendarView treats/);
    expect(() => parseWindow('2026-01-15T09:00:00', '2026-01-15T17:00:00')).toThrow(/calendarView treats/);
  });

  it('accepts an explicit numeric offset form and rejects nonsense', () => {
    const w = parseWindow('2026-01-15T09:00:00-05:00', '2026-01-15T17:00:00+00:00');
    expect(w.startDateTime).toBe('2026-01-15T09:00:00-05:00');
    expect(() => parseWindow('not-a-date', undefined)).toThrow(UsageError);
    expect(() => parseWindow('2026-01-15T09:00:00Z', '2026-01-14T17:00:00Z')).toThrow(/after --start/);
  });

  it('one side supplied without the other still resolves (the other defaults)', () => {
    const w = parseWindow('2026-01-15T09:00:00Z', undefined);
    expect(w.endDateTime).toMatch(/Z$/);
  });
});

describe('wallClockMs', () => {

  it('parses T-separator with seconds', () => {
    expect(wallClockMs('2026-03-08T02:30:00')).toBe(Date.UTC(2026, 2, 8, 2, 30, 0));
  });

  it('parses space separator without seconds', () => {
    expect(wallClockMs('2026-03-08 02:30')).toBe(Date.UTC(2026, 2, 8, 2, 30, 0));
  });

  it('parses T-separator without seconds', () => {
    expect(wallClockMs('2026-03-08T02:30')).toBe(Date.UTC(2026, 2, 8, 2, 30, 0));
  });

  it('handles fractional seconds', () => {
    expect(wallClockMs('2026-03-08T02:30:00.500')).toBe(Date.UTC(2026, 2, 8, 2, 30, 0, 500));
  });

  it('returns undefined for an unparseable shape (offset-bearing string)', () => {
    expect(wallClockMs('2026-03-08T02:30:00Z')).toBeUndefined();
    expect(wallClockMs('2026-03-08T02:30:00+05:00')).toBeUndefined();
    expect(wallClockMs('not-a-date')).toBeUndefined();
    expect(wallClockMs('2026-03-08')).toBeUndefined();
  });
});

describe('all-day spans', () => {
  it('a missing --end is a single day: the exclusive end is the next midnight', () => {
    const span = parseAllDaySpan('2026-12-15', undefined, 'America/New_York');
    expect(span.start.dateTime).toBe('2026-12-15T00:00:00');
    expect(span.end.dateTime).toBe('2026-12-16T00:00:00');
    expect(span.start.timeZone).toBe('America/New_York');
  });

  it('--end is the LAST day INCLUSIVE and becomes the next midnight', () => {
    const span = parseAllDaySpan('2026-12-15', '2026-12-17', 'UTC');
    expect(span.start.dateTime).toBe('2026-12-15T00:00:00');
    expect(span.end.dateTime).toBe('2026-12-18T00:00:00');
  });

  it('a one-day span written the same way also works', () => {
    expect(parseAllDaySpan('2026-12-15', '2026-12-15', 'UTC').end.dateTime).toBe('2026-12-16T00:00:00');
  });

  it('an end before the start is refused', () => {
    expect(() => parseAllDaySpan('2026-12-17', '2026-12-15', 'UTC')).toThrow(/before --start/);
  });

  it('month and year boundaries roll over correctly', () => {
    expect(parseAllDaySpan('2026-12-31', '2026-12-31', 'UTC').end.dateTime).toBe('2027-01-01T00:00:00');
    expect(parseAllDaySpan('2028-02-28', '2028-02-28', 'UTC').end.dateTime).toBe('2028-02-29T00:00:00');
  });

  it('still requires --timezone', () => {
    expect(() => parseAllDaySpan('2026-12-15', undefined, undefined)).toThrow(/--timezone/);
  });
});
