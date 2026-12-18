/**
 * Tests for tasksDates.ts — the "never guess a time zone" rule for --due and
 * --reminder. Offset-bearing values are unambiguous (normalised to UTC); bare
 * local values REQUIRE --timezone; date-only --due is midnight in the zone.
 */

import { describe, expect, it } from 'vitest';
import { UsageError } from './errors.js';
import { toDateTimeTimeZone } from './tasksDates.js';

describe('toDateTimeTimeZone — offset-bearing values', () => {
  it('normalises a Z datetime to UTC', () => {
    expect(toDateTimeTimeZone('2026-12-15T09:00:00Z', undefined, 'due')).toEqual({
      dateTime: '2026-12-15T09:00:00.000Z',
      timeZone: 'UTC',
    });
  });

  it('converts a +offset datetime to UTC and ignores --timezone', () => {
    const r = toDateTimeTimeZone('2026-12-15T09:00:00+02:00', 'America/New_York', 'due');
    expect(r.timeZone).toBe('UTC');
    expect(r.dateTime).toBe('2026-12-15T07:00:00.000Z');
  });

  it('rejects a non-parseable offset datetime', () => {
    expect(() => toDateTimeTimeZone('not-a-date', undefined, 'due')).toThrow(UsageError);
  });
});

describe('toDateTimeTimeZone — local values require --timezone', () => {
  it('a bare date with no --timezone is a UsageError', () => {
    expect(() => toDateTimeTimeZone('2026-12-15', undefined, 'due')).toThrow(/no time zone/);
  });

  it('a bare datetime with no --timezone is a UsageError', () => {
    expect(() => toDateTimeTimeZone('2026-12-15T09:00:00', undefined, 'reminder')).toThrow(
      /no time zone/,
    );
  });

  it('a bare date with --timezone is midnight in that zone', () => {
    expect(toDateTimeTimeZone('2026-12-15', 'America/New_York', 'due')).toEqual({
      dateTime: '2026-12-15T00:00:00',
      timeZone: 'America/New_York',
    });
  });

  it('a bare datetime with --timezone passes through as local wall-clock', () => {
    expect(toDateTimeTimeZone('2026-12-15T09:00:00', 'UTC', 'reminder')).toEqual({
      dateTime: '2026-12-15T09:00:00',
      timeZone: 'UTC',
    });
  });

  it('rejects an invalid calendar date (2026-02-30)', () => {
    expect(() => toDateTimeTimeZone('2026-02-30', 'UTC', 'due')).toThrow(/valid calendar date/);
  });

  it('rejects a datetime whose date part is impossible (2026-02-30T09:00:00)', () => {
    expect(() => toDateTimeTimeZone('2026-02-30T09:00:00', 'UTC', 'reminder')).toThrow(
      /not a valid datetime/,
    );
  });

  it('rejects an impossible time (24:61:00, 12:75:30)', () => {
    expect(() => toDateTimeTimeZone('2026-12-15T24:61:00', 'UTC', 'reminder')).toThrow(
      /not a valid datetime/,
    );
    expect(() => toDateTimeTimeZone('2026-12-15T12:75:30', 'UTC', 'reminder')).toThrow(
      /not a valid datetime/,
    );
  });

  it('an empty value is a UsageError', () => {
    expect(() => toDateTimeTimeZone('   ', 'UTC', 'due')).toThrow(UsageError);
  });
});

describe('toDateTimeTimeZone — explicit shape validation (never relies on Date leniency)', () => {
  it('rejects a bare datetime without seconds — Graph would reject it', () => {
    // Old code forwarded this: new Date('2026-12-15T09:00') parses fine.
    expect(() => toDateTimeTimeZone('2026-12-15T09:00', 'UTC', 'reminder')).toThrow(
      /YYYY-MM-DDThh:mm:ss/,
    );
  });

  it('rejects garbage Date parsing would roll over (2026-13-45T99:00:00)', () => {
    expect(() => toDateTimeTimeZone('2026-13-45T99:00:00', 'UTC', 'due')).toThrow(
      /not a valid datetime/,
    );
  });

  it('rejects a malformed offset datetime shape (2026-13-45T99:00:00Z)', () => {
    expect(() => toDateTimeTimeZone('2026-13-45T99:00:00Z', undefined, 'due')).toThrow(
      /not a valid datetime/,
    );
  });

  it('rejects an out-of-range offset (+25:00)', () => {
    expect(() => toDateTimeTimeZone('2026-12-15T09:00:00+25:00', undefined, 'due')).toThrow(
      /not a valid datetime/,
    );
  });

  it('accepts a fractional-seconds bare datetime and passes it through unchanged', () => {
    expect(toDateTimeTimeZone('2026-12-15T09:00:00.500', 'America/New_York', 'reminder')).toEqual({
      dateTime: '2026-12-15T09:00:00.500',
      timeZone: 'America/New_York',
    });
  });

  it('accepts lowercase t and Z', () => {
    expect(toDateTimeTimeZone('2026-12-15t09:00:00z', undefined, 'due').timeZone).toBe('UTC');
  });

  it('accepts a valid offset datetime and converts to UTC', () => {
    expect(toDateTimeTimeZone('2026-12-15T09:00:00-05:00', 'UTC', 'due')).toEqual({
      dateTime: '2026-12-15T14:00:00.000Z',
      timeZone: 'UTC',
    });
  });
});