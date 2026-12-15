/**
 * Tests for calendarWallClock.ts — zone-less datetime parsing and wall-clock
 * comparison support. wallClockMs uses Date.UTC so results are machine-zone-
 * independent; parseZoneLess validates field ranges and normalises the separator
 * and seconds before the value is forwarded to Graph.
 */

import { describe, expect, it } from 'vitest';
import { wallClockMs } from './calendarWallClock.js';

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
