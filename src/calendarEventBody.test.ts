/**
 * Tests for the calendar EVENT BODY builder (create/update flags → Graph body).
 * Safety-relevant: this is where --private, --show-as, --reminder, --attendee
 * and the all-day span turn into the fields Graph acts on, and where a caller's
 * silent intent (an omitted flag) must stay silent instead of becoming a
 * defaulted mail or a guessed zone.
 */

import { describe, it, expect } from 'vitest';
import { eventBody } from './calendarEventBody.js';
import { UsageError } from './errors.js';
import type { CommandContext } from './command.js';

/** Minimal ctx: the builder only reads the parsed argv and never touches I/O. */
function ctx(argv: string[]): CommandContext {
  return {
    args: {
      str: (f: string) => pick(argv, f).at(0),
      bool: (f: string) => argv.includes(`--${f}`),
      strAll: (f: string) => all(argv, f),
      num: (f: string) => {
        const raw = pick(argv, f).at(0);
        return raw === undefined ? undefined : Number(raw);
      },
      has: (f: string) => argv.includes(`--${f}`),
    },
  } as unknown as CommandContext;
}

function pick(argv: string[], flag: string): string[] {
  const index = argv.indexOf(`--${flag}`);
  return index === -1 ? [] : [argv[index + 1] as string];
}

function all(argv: string[], flag: string): string[] {
  const out: string[] = [];
  for (let i = 0; i < argv.length; i += 1) {
    if (argv[i] === `--${flag}`) out.push(argv[i + 1] as string);
    else if (argv[i]?.startsWith(`--${flag}=`)) out.push((argv[i] as string).slice(flag.length + 3));
  }
  return out;
}

describe('eventBody', () => {
  it('timed values with an offset need no zone and land in UTC', () => {
    const body = eventBody(ctx(['--subject', 'Sync', '--start', '2026-12-15T09:00:00Z', '--end', '2026-12-15T10:00:00Z']));
    expect(body).toEqual({
      subject: 'Sync',
      start: { dateTime: '2026-12-15T09:00:00', timeZone: 'UTC' },
      end: { dateTime: '2026-12-15T10:00:00', timeZone: 'UTC' },
      // Explicit, so a timed write can move an entry that was all-day.
      isAllDay: false,
    });
  });

  it('a zone-less timed value is normalised (seconds added) and forwarded with --timezone; without --timezone it is refused', () => {
    const body = eventBody(ctx(['--start', '2026-12-15T09:00', '--end', '2026-12-15T10:00', '--timezone', 'Eastern Standard Time']));
    expect(body.start).toEqual({ dateTime: '2026-12-15T09:00:00', timeZone: 'Eastern Standard Time' });
    expect(() => eventBody(ctx(['--start', '2026-12-15T09:00', '--end', '2026-12-15T10:00']))).toThrow(/--timezone/);
  });

  it('--all-day turns an inclusive last day into Graph’s exclusive end', () => {
    const body = eventBody(ctx(['--all-day', '--start', '2026-12-15', '--end', '2026-12-17', '--timezone', 'UTC']));
    expect(body.isAllDay).toBe(true);
    expect(body.start).toEqual({ dateTime: '2026-12-15T00:00:00', timeZone: 'UTC' });
    expect(body.end).toEqual({ dateTime: '2026-12-18T00:00:00', timeZone: 'UTC' });
  });

  it('an end before the start is refused', () => {
    expect(() => eventBody(ctx(['--all-day', '--start', '2026-12-17', '--end', '2026-12-15', '--timezone', 'UTC']))).toThrow(/before --start/);
  });

  it('--show-as is validated against Graph’s values, case-insensitively', () => {
    expect(eventBody(ctx(['--show-as', 'oof'])).showAs).toBe('oof');
    expect(eventBody(ctx(['--show-as', 'WorkingElsewhere'])).showAs).toBe('workingElsewhere');
    expect(() => eventBody(ctx(['--show-as', 'maybe']))).toThrow(/--show-as must be one of/);
  });

  it('--private maps to sensitivity private', () => {
    expect(eventBody(ctx(['--private'])).sensitivity).toBe('private');
  });

  it('--reminder turns the alarm on with the given minutes', () => {
    expect(eventBody(ctx(['--reminder', '15']))).toMatchObject({ isReminderOn: true, reminderMinutesBeforeStart: 15 });
    expect(() => eventBody(ctx(['--reminder', '-5']))).toThrow(/whole minutes/);
    expect(() => eventBody(ctx(['--reminder', '1.5']))).toThrow(/whole minutes/);
  });

  it('omitted flags stay absent — nothing is defaulted into the request', () => {
    const body = eventBody(ctx(['--subject', 'Quiet']));
    expect(body.sensitivity).toBeUndefined();
    expect(body.showAs).toBeUndefined();
    expect(body.isReminderOn).toBeUndefined();
    expect(body.attendees).toBeUndefined();
    expect(body.isAllDay).toBeUndefined();
  });

  it('--attendee keeps required/optional and refuses a non-address', () => {
    const body = eventBody(ctx(['--attendee', 'a@x.com', '--attendee', 'b@x.com optional']));
    expect(body.attendees).toEqual([
      { emailAddress: { address: 'a@x.com' }, type: 'required' },
      { emailAddress: { address: 'b@x.com' }, type: 'optional' },
    ]);
    expect(() => eventBody(ctx(['--attendee', 'not-an-address']))).toThrow(/not an email address/);
  });

  it('--body and --body-html are mutually exclusive', () => {
    expect(eventBody(ctx(['--body', 'hi'])).body).toEqual({ contentType: 'text', content: 'hi' });
    expect(eventBody(ctx(['--body-html', '<b>hi</b>'])).body).toEqual({ contentType: 'html', content: '<b>hi</b>' });
    expect(() => eventBody(ctx(['--body', 'hi', '--body-html', '<b>hi</b>']))).toThrow(/not both/);
  });

  it('a half-specified window is refused rather than half-sent', () => {
    expect(() => eventBody(ctx(['--end', '2026-12-15T10:00:00Z']))).toThrow(/--start without --end|without --start/);
    expect(() => eventBody(ctx(['--start', '2026-12-15T10:00:00Z']))).toThrow(/--start without --end/);
    expect(() => eventBody(ctx(['--all-day', '--timezone', 'UTC']))).toThrow(/requires --start/);
  });

  it('an end that is not after the start is refused', () => {
    expect(() => eventBody(ctx(['--start', '2026-12-15T10:00:00Z', '--end', '2026-12-15T09:00:00Z']))).toThrow(/after --start/);
  });

  it('a location becomes Graph’s displayName', () => {
    expect(eventBody(ctx(['--location', 'Room 2'])).location).toEqual({ displayName: 'Room 2' });
  });

  it('errors are UsageError, so the CLI exits 2 rather than pretending to a server', () => {
    expect(() => eventBody(ctx(['--subject', 'x', '--start', 'garbage']))).toThrow(UsageError);
  });

  // The ordering check uses Date.UTC on the wall-clock string, not new Date(),
  // so it is machine-zone-independent.
  it('the ordering check does not depend on the machine\'s time zone (a start inside a daylight-saving gap of the local zone)', () => {
    // 02:30–03:15 UTC falls inside the EST→EDT gap on US machines; using
    // new Date('<zone-less>') would fail there. wallClockMs uses Date.UTC.
    expect(() =>
      eventBody(ctx(['--start', '2026-03-08T02:30:00', '--end', '2026-03-08T03:15:00', '--timezone', 'UTC'])),
    ).not.toThrow();
  });

  it('zone-less timed: end before start is refused regardless of machine zone', () => {
    expect(() =>
      eventBody(ctx(['--start', '2026-03-08T03:10:00', '--end', '2026-03-08T02:30:00', '--timezone', 'UTC'])),
    ).toThrow(/after --start/);
  });

  it('zone-less timed: equal start and end is refused', () => {
    expect(() =>
      eventBody(ctx(['--start', '2026-03-08T02:30:00', '--end', '2026-03-08T02:30:00', '--timezone', 'UTC'])),
    ).toThrow(/after --start/);
  });

  it('offset timed: same-zone pair after UTC conversion is accepted', () => {
    // parseTimed converts offset values to UTC local; both become UTC wall-clock.
    expect(() =>
      eventBody(ctx(['--start', '2026-03-07T21:30:00-05:00', '--end', '2026-03-07T22:15:00-05:00'])),
    ).not.toThrow();
  });

  it('mixed-zone timed: UTC start + named-zone end is accepted even though wall-clocks differ (CLI does not convert between zones; Graph validates)', () => {
    // --start 2026-12-15T23:00:00Z → { dateTime: "2026-12-15T23:00:00", timeZone: "UTC" }
    // --end 2026-12-15T19:00:00 --timezone "Eastern Standard Time"
    //   → { dateTime: "2026-12-15T19:00:00", timeZone: "Eastern Standard Time" }
    // 19:00 EST is 00:00 UTC next day — a valid one-hour event. Zones differ so
    // the local check is skipped; Graph validates.
    expect(() =>
      eventBody(ctx(['--start', '2026-12-15T23:00:00Z', '--end', '2026-12-15T19:00:00', '--timezone', 'Eastern Standard Time'])),
    ).not.toThrow();
    const body = eventBody(ctx(['--start', '2026-12-15T23:00:00Z', '--end', '2026-12-15T19:00:00', '--timezone', 'Eastern Standard Time']));
    expect(body.start).toEqual({ dateTime: '2026-12-15T23:00:00', timeZone: 'UTC' });
    expect(body.end).toEqual({ dateTime: '2026-12-15T19:00:00', timeZone: 'Eastern Standard Time' });
  });

  it('mixed-zone timed: named-zone start + UTC end that is truly before start is not refused locally (CLI does not convert between zones; Graph validates)', () => {
    // --start 2026-12-15T19:00:00 --timezone "Eastern Standard Time" → 19:00 EST
    // --end 2026-12-15T23:00:00Z → 23:00 UTC = 18:00 EST — genuinely end before start.
    // But zones differ so the local check is skipped; Graph will reject it.
    expect(() =>
      eventBody(ctx(['--start', '2026-12-15T19:00:00', '--end', '2026-12-15T23:00:00Z', '--timezone', 'Eastern Standard Time'])),
    ).not.toThrow();
  });

  // The end-after-start check runs for every accepted zone-less separator shape,
  // validated and normalised through eventBody → parseTimed → parseZoneLess.
  it('end-before-start is refused for a lowercase-t separator', () => {
    expect(() =>
      eventBody(ctx(['--start', '2026-03-08t03:10:00', '--end', '2026-03-08t02:30:00', '--timezone', 'UTC'])),
    ).toThrow(/after --start/);
  });

  it('end-before-start is refused for a space separator', () => {
    expect(() =>
      eventBody(ctx(['--start', '2026-03-08 03:10:00', '--end', '2026-03-08 02:30:00', '--timezone', 'UTC'])),
    ).toThrow(/after --start/);
  });

  it('end-before-start is refused when neither value carries seconds', () => {
    expect(() =>
      eventBody(ctx(['--start', '2026-03-08T03:10', '--end', '2026-03-08T02:30', '--timezone', 'UTC'])),
    ).toThrow(/after --start/);
  });

  it('end-before-start is refused for a mixed-shape pair in one zone (space start, lowercase-t end)', () => {
    expect(() =>
      eventBody(ctx(['--start', '2026-03-08 03:10', '--end', '2026-03-08t02:30:00', '--timezone', 'UTC'])),
    ).toThrow(/after --start/);
  });

  it('zone-less mixed-shape pair accepted: space+no-seconds start, lowercase-t end, body carries normalised values', () => {
    const body = eventBody(ctx([
      '--start', '2026-03-08 02:30',
      '--end', '2026-03-08t03:15:00',
      '--timezone', 'Eastern Standard Time',
    ]));
    expect(body.start).toEqual({ dateTime: '2026-03-08T02:30:00', timeZone: 'Eastern Standard Time' });
    expect(body.end).toEqual({ dateTime: '2026-03-08T03:15:00', timeZone: 'Eastern Standard Time' });
  });

  it('a natural-language datetime is refused as not a recognised datetime', () => {
    expect(() =>
      eventBody(ctx(['--start', 'March 8 2026 03:10', '--end', 'March 8 2026 02:30', '--timezone', 'UTC'])),
    ).toThrow(/not a recognised datetime/);
  });
});