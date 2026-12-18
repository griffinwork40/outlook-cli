/**
 * Tests for `calendar list` local sort order — specifically the three-key
 * comparison: (1) calendar date of start (first 10 chars of start.dateTime),
 * (2) all-day before timed on the same date, (3) full start.dateTime string.
 * Entries with no start sort last. Stable for ties.
 *
 * All-day entries may carry the calendar's own zone rather than the requested
 * zone — Microsoft's documentation does not say whether Prefer: outlook.timezone
 * converts them. The sort therefore uses only the date portion (first 10 chars)
 * for position (1), making it zone-agnostic.
 */

import { describe, it, expect } from 'vitest';
import { makeCtx, stubFetch, text } from './testUtils.js';
import { calendarHandler } from './calendar.js';

const BASE = 'https://graph.microsoft.com/v1.0';

/** Run calendar list with the given pages and return text output and parsed JSON. */
async function runList(argv: string[], pages: unknown[]): Promise<{ out: string; json: unknown }> {
  const base = makeCtx(
    ['list', '--start', '2026-12-15T00:00:00Z', '--end', '2026-12-17T00:00:00Z', ...argv],
    {},
    { command: 'calendar' },
  );
  let pageIndex = 0;
  const nextLink = `${BASE}/me/calendar/calendarView?$skiptoken=p2`;
  stubFetch(base, (url) => {
    if (url.includes('$skiptoken=p2')) {
      pageIndex = 1;
    }
    const page = pages[pageIndex] as Record<string, unknown>;
    return new Response(JSON.stringify(page), { status: 200 });
  });
  await calendarHandler(base.ctx);
  const out = text(base.out);
  let json: unknown = null;
  try { json = JSON.parse(out); } catch { /* text mode */ }
  return { out, json };
}

// Fixtures: two pages served out of order.
// Date 2026-12-15: AllDay15, Timed15a (09:00), Timed15b (11:00)
// Date 2026-12-16: AllDay16, Timed16 (08:00)
// NoStart: an entry with no start field.
const ALLDAY15 = { id: 'ad15', subject: 'AllDay15', isAllDay: true,  start: { dateTime: '2026-12-15T00:00:00', timeZone: 'UTC' }, end: { dateTime: '2026-12-16T00:00:00' } };
const TIMED15A = { id: 't15a', subject: 'Timed15a', isAllDay: false, start: { dateTime: '2026-12-15T09:00:00', timeZone: 'UTC' }, end: { dateTime: '2026-12-15T10:00:00' } };
const TIMED15B = { id: 't15b', subject: 'Timed15b', isAllDay: false, start: { dateTime: '2026-12-15T11:00:00', timeZone: 'UTC' }, end: { dateTime: '2026-12-15T12:00:00' } };
const ALLDAY16 = { id: 'ad16', subject: 'AllDay16', isAllDay: true,  start: { dateTime: '2026-12-16T00:00:00', timeZone: 'UTC' }, end: { dateTime: '2026-12-17T00:00:00' } };
const TIMED16  = { id: 't16',  subject: 'Timed16',  isAllDay: false, start: { dateTime: '2026-12-16T08:00:00', timeZone: 'UTC' }, end: { dateTime: '2026-12-16T09:00:00' } };
const NOSTART  = { id: 'ns',   subject: 'NoStart' };

// Pages served out of order: page 1 has Timed15b, Timed16, NoStart; page 2 has AllDay15, AllDay16, Timed15a.
const PAGE1 = { value: [TIMED15B, TIMED16, NOSTART], '@odata.nextLink': `${BASE}/me/calendar/calendarView?$skiptoken=p2` };
const PAGE2 = { value: [ALLDAY15, ALLDAY16, TIMED15A] };

describe('calendar list sort order', () => {
  it('text output: all-day before timed on the same date, date ascending, no-start last', async () => {
    const base = makeCtx(
      ['list', '--start', '2026-12-15T00:00:00Z', '--end', '2026-12-17T00:00:00Z'],
      {},
      { command: 'calendar' },
    );
    stubFetch(base, (url) => {
      const page = url.includes('$skiptoken=p2') ? PAGE2 : PAGE1;
      return new Response(JSON.stringify(page), { status: 200 });
    });
    await calendarHandler(base.ctx);
    const out = text(base.out);
    const posAD15  = out.indexOf('AllDay15');
    const posT15a  = out.indexOf('Timed15a');
    const posT15b  = out.indexOf('Timed15b');
    const posAD16  = out.indexOf('AllDay16');
    const posT16   = out.indexOf('Timed16');
    const posNS    = out.indexOf('NoStart');
    // All entries present
    expect(posAD15).toBeGreaterThanOrEqual(0);
    expect(posT15a).toBeGreaterThanOrEqual(0);
    expect(posT15b).toBeGreaterThanOrEqual(0);
    expect(posAD16).toBeGreaterThanOrEqual(0);
    expect(posT16).toBeGreaterThanOrEqual(0);
    expect(posNS).toBeGreaterThanOrEqual(0);
    // Order: AllDay15 < Timed15a < Timed15b < AllDay16 < Timed16 < NoStart
    expect(posAD15).toBeLessThan(posT15a);
    expect(posT15a).toBeLessThan(posT15b);
    expect(posT15b).toBeLessThan(posAD16);
    expect(posAD16).toBeLessThan(posT16);
    expect(posT16).toBeLessThan(posNS);
  });

  it('--json output is sorted the same way', async () => {
    const base = makeCtx(
      ['list', '--start', '2026-12-15T00:00:00Z', '--end', '2026-12-17T00:00:00Z', '--json'],
      {},
      { command: 'calendar' },
    );
    stubFetch(base, (url) => {
      const page = url.includes('$skiptoken=p2') ? PAGE2 : PAGE1;
      return new Response(JSON.stringify(page), { status: 200 });
    });
    await calendarHandler(base.ctx);
    const arr = JSON.parse(text(base.out)) as { id: string }[];
    expect(arr.map((e) => e.id)).toEqual(['ad15', 't15a', 't15b', 'ad16', 't16', 'ns']);
  });

  it('a timed entry at T00:00:00 and an all-day entry on the same date: all-day sorts first', async () => {
    const midnight = { id: 'mid', subject: 'Midnight', isAllDay: false, start: { dateTime: '2026-12-15T00:00:00', timeZone: 'UTC' }, end: { dateTime: '2026-12-15T01:00:00' } };
    const allday   = { id: 'ald', subject: 'AllDaySameDate', isAllDay: true,  start: { dateTime: '2026-12-15T00:00:00', timeZone: 'UTC' }, end: { dateTime: '2026-12-16T00:00:00' } };
    const base = makeCtx(
      ['list', '--start', '2026-12-15T00:00:00Z', '--end', '2026-12-16T00:00:00Z'],
      {},
      { command: 'calendar' },
    );
    stubFetch(base, () =>
      new Response(JSON.stringify({ value: [midnight, allday] }), { status: 200 }),
    );
    await calendarHandler(base.ctx);
    // Not --json mode: check text positions
    const out = text(base.out);
    const posAld = out.indexOf('AllDaySameDate');
    const posMid = out.indexOf('Midnight');
    expect(posAld).toBeGreaterThanOrEqual(0);
    expect(posMid).toBeGreaterThanOrEqual(0);
    expect(posAld).toBeLessThan(posMid);
  });

  it('timed entries with different fraction lengths keep their relative (served) order when start strings differ only in fraction', async () => {
    // '2026-12-15T09:00:00' sorts before '2026-12-15T09:00:00.0000000' by string comparison.
    const e1 = { id: 'e1', subject: 'Plain',       isAllDay: false, start: { dateTime: '2026-12-15T09:00:00',         timeZone: 'UTC' }, end: { dateTime: '2026-12-15T10:00:00' } };
    const e2 = { id: 'e2', subject: 'WithFraction', isAllDay: false, start: { dateTime: '2026-12-15T09:00:00.0000000', timeZone: 'UTC' }, end: { dateTime: '2026-12-15T10:00:00' } };
    const base = makeCtx(
      ['list', '--start', '2026-12-15T00:00:00Z', '--end', '2026-12-16T00:00:00Z', '--json'],
      {},
      { command: 'calendar' },
    );
    // Served in reverse order (e2 first); sort key 3 (full string) puts e1 before e2.
    stubFetch(base, () =>
      new Response(JSON.stringify({ value: [e2, e1] }), { status: 200 }),
    );
    await calendarHandler(base.ctx);
    const arr = JSON.parse(text(base.out)) as { id: string }[];
    expect(arr.map((e) => e.id)).toEqual(['e1', 'e2']);
  });
});
