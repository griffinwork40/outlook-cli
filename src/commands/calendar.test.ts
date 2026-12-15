/**
 * Command-level tests for `outlook calendar` — through the real dispatch, the
 * real GraphClient (so buildSpec, Prefer defaults and URL building are exactly
 * production's) and a recording fake fetch.
 * Safety-relevant: these pin what leaves the process. A read that went through
 * the mutation guard, a list that stopped at the first Graph page, a response
 * mailed to an organizer the caller never agreed to send — each is a defect no
 * other file can see.
 */

import { describe, it, expect, vi } from 'vitest';
import { jsonFetch, makeCtx, stubFetch, text } from './testUtils.js';
import { UsageError } from '../errors.js';
import { GraphClient } from '../client.js';
import { calendarHandler } from './calendar.js';
import type { CommandContext } from '../command.js';

const BASE = 'https://graph.microsoft.com/v1.0';
const EVENT = {
  id: 'evt-1',
  subject: 'Standup',
  start: { dateTime: '2026-12-15T09:00:00', timeZone: 'UTC' },
  end: { dateTime: '2026-12-15T09:30:00', timeZone: 'UTC' },
  isAllDay: false,
};

interface Call {
  url: string;
  method: string;
  body?: string;
  headers?: Record<string, string>;
}

/** Run one calendar invocation; `pages` are the JSON pages Graph would return. */
async function run(argv: string[], pages: unknown[] = [{ value: [EVENT] }]): Promise<{ text: string; calls: Call[] }> {
  const base = makeCtx(argv, {}, { command: 'calendar' });
  const calls: Call[] = [];
  // No baseUrl override: the client's own default Graph host, exactly as
  // production builds it, so a paging link from another host is refused.
  stubFetch(base, (url, init) => {
    calls.push({
      url,
      method: init?.method ?? 'GET',
      body: typeof init?.body === 'string' ? init.body : undefined,
      headers: (init?.headers ?? {}) as Record<string, string>,
    });
    return jsonFetch(pages)(url);
  });
  // calendarHandler derives /me/calendar from argv itself, exactly as the
  // registry dispatch does — there is no base argument to pass.
  await calendarHandler(base.ctx);
  return { text: text(base.out), calls };
}

describe('calendar reads', () => {
  it('list follows every nextLink, and every page carries the time zone preference', async () => {
    const NEXT = `${BASE}/me/calendar/calendarView?$skiptoken=2`;
    const walk = async (extra: string[]): Promise<{ out: string; calls: Call[] }> => {
      const base = makeCtx(
        ['list', '--start', '2026-12-15T09:00:00Z', '--end', '2026-12-16T09:00:00Z', '--timezone', 'Eastern Standard Time', ...extra],
        {},
        { command: 'calendar' },
      );
      const calls: Call[] = [];
      stubFetch(base, (url, init) => {
        calls.push({ url, method: init?.method ?? 'GET', headers: (init?.headers ?? {}) as Record<string, string> });
        const page = url.includes('$skiptoken=2')
          ? { value: [{ ...EVENT, id: 'b', subject: 'Second page' }] }
          : { value: [{ ...EVENT, id: 'a', subject: 'First page' }], '@odata.nextLink': NEXT };
        return new Response(JSON.stringify(page), { status: 200 });
      });
      await calendarHandler(base.ctx);
      return { out: text(base.out), calls };
    };

    const all = await walk([]);
    expect(all.calls.map((c) => c.url)).toEqual([expect.stringContaining('/me/calendar/calendarView?'), NEXT]);
    expect(all.out).toContain('First page');
    expect(all.out).toContain('Second page');
    // A page without the header would come back in UTC under a non-UTC label.
    for (const call of all.calls) {
      expect(call.headers?.Prefer).toBe('IdType="ImmutableId",outlook.timezone="Eastern Standard Time"');
    }

    const capped = await walk(['--limit', '1']);
    expect(capped.calls).toHaveLength(1);
    expect(capped.out).not.toContain('Second page');
  });

  it('combines the timezone preference with the client default instead of replacing it', async () => {
    const { calls } = await run(['list', '--timezone', 'UTC'], [{ value: [EVENT] }]);
    expect(calls[0]?.headers?.['Prefer']).toBe('IdType="ImmutableId",outlook.timezone="UTC"');
  });

  it('a read without --timezone keeps the client default untouched', async () => {
    const { calls } = await run(['get', 'evt-1'], [{ value: [EVENT] }]);
    expect(calls[0]?.headers?.['Prefer']).toBe('IdType="ImmutableId"');
  });

  it('list asks for the window, an ordering and a select — not full bodies', async () => {
    const { calls } = await run(['list', '--start', '2026-12-15T09:00:00Z', '--end', '2026-12-16T09:00:00Z']);
    const url = new URL(calls[0]?.url ?? '');
    expect(url.searchParams.get('startDateTime')).toBe('2026-12-15T09:00:00Z');
    expect(url.searchParams.get('endDateTime')).toBe('2026-12-16T09:00:00Z');
    expect(url.searchParams.get('$orderby')).toContain('start/dateTime');
    const select = url.searchParams.get('$select') ?? '';
    for (const field of ['id', 'showAs', 'sensitivity', 'type', 'isOrganizer']) expect(select).toContain(field);
  });

  it('a window bound without an offset is refused even with --timezone', async () => {
    await expect(run(['list', '--start', '2026-01-15T09:00:00', '--timezone', 'UTC'])).rejects.toBeInstanceOf(UsageError);
    await expect(run(['list', '--end', '2026-01-15T09:00:00'])).rejects.toThrow(/offset or Z/);
  });

  it('prints the requested zone, not whatever Graph echoes', async () => {
    const { text: out } = await run(['get', 'evt-1', '--timezone', 'Eastern Standard Time']);
    expect(out).toContain('Eastern Standard Time');
  });

  it('an empty window says so rather than printing nothing', async () => {
    const { text: out } = await run(['list'], [{ value: [] }]);
    expect(out).toContain('No events');
  });
});

describe('calendar list details', () => {
  it('--limit must be a whole number of at least 1', async () => {
    for (const bad of ['0', '1.5']) {
      await expect(run(['list', '--limit', bad])).rejects.toThrow(/--limit must be a whole number/);
    }
  });

  it('marks private entries and anything not shown as busy, so a free slot is not mistaken for a taken one', async () => {
    const { text: out } = await run(['list'], [
      { value: [{ ...EVENT, subject: 'Focus', sensitivity: 'private', showAs: 'free' }, { ...EVENT, subject: 'Standup', showAs: 'busy' }] },
    ]);
    expect(out).toMatch(/Focus.*\[.*private.*shows as free.*\]/);
    expect(out).not.toMatch(/Standup.*shows as/);
  });
});

describe('calendar writes', () => {
  const timed = ['--start', '2026-12-15T09:00:00Z', '--end', '2026-12-15T10:00:00Z'];

  it('create sends the new flags verbatim', async () => {
    const { calls } = await run(['create', '--subject', 'Sync', ...timed, '--show-as', 'oof', '--private', '--reminder', '10']);
    expect(JSON.parse(calls[0]?.body ?? '{}')).toMatchObject({
      subject: 'Sync',
      showAs: 'oof',
      sensitivity: 'private',
      isReminderOn: true,
      reminderMinutesBeforeStart: 10,
    });
  });

  it('create omits what the caller did not ask for', async () => {
    const { calls } = await run(['create', '--subject', 'Quiet', ...timed]);
    const body = JSON.parse(calls[0]?.body ?? '{}');
    expect(body.sensitivity).toBeUndefined();
    expect(body.showAs).toBeUndefined();
    expect(body.isReminderOn).toBeUndefined();
  });

  it('create --all-day takes an inclusive last day and sends an exclusive end', async () => {
    const span = await run(['create', '--subject', 'Off', '--all-day', '--start', '2026-12-15', '--end', '2026-12-17', '--timezone', 'UTC']);
    expect(JSON.parse(span.calls[0]?.body ?? '{}')).toMatchObject({
      isAllDay: true,
      start: { dateTime: '2026-12-15T00:00:00', timeZone: 'UTC' },
      end: { dateTime: '2026-12-18T00:00:00', timeZone: 'UTC' },
    });
    const single = await run(['create', '--subject', 'Off', '--all-day', '--start', '2026-12-15', '--timezone', 'UTC']);
    expect(JSON.parse(single.calls[0]?.body ?? '{}').end.dateTime).toBe('2026-12-16T00:00:00');
  });

  it('create refuses an end before the start', async () => {
    await expect(run(['create', '--subject', 'x', '--all-day', '--start', '2026-12-17', '--end', '2026-12-15', '--timezone', 'UTC'])).rejects.toThrow(/before --start/);
  });

  it('an offset value goes as local time + UTC, never a Z inside dateTime', async () => {
    const { calls } = await run(['create', '--subject', 'x', '--start', '2026-12-15T09:00:00-05:00', '--end', '2026-12-15T10:00:00-05:00']);
    expect(JSON.parse(calls[0]?.body ?? '{}').start).toEqual({ dateTime: '2026-12-15T14:00:00', timeZone: 'UTC' });
  });

  it('update replaces the attendee list rather than adding to it', async () => {
    const { calls } = await run(['update', 'evt-1', '--attendee', 'a@x.com optional']);
    expect(JSON.parse(calls[0]?.body ?? '{}').attendees).toEqual([{ emailAddress: { address: 'a@x.com' }, type: 'optional' }]);
  });

  it('update --all-day converts the inclusive last day too', async () => {
    const { calls } = await run(['update', 'evt-1', '--all-day', '--start', '2026-12-15', '--end', '2026-12-15', '--timezone', 'UTC']);
    expect(JSON.parse(calls[0]?.body ?? '{}').end).toEqual({ dateTime: '2026-12-16T00:00:00', timeZone: 'UTC' });
  });

  it('delete --dry-run does NOT report a deletion', async () => {
    const { text: out, calls } = await run(['delete', 'evt-1', '--dry-run']);
    expect(out).toContain('DRY RUN');
    expect(out).not.toContain('Deleted');
    expect(calls.length).toBe(0);
  });

  it('create and update --dry-run likewise report no creation or change', async () => {
    for (const argv of [
      ['create', '--subject', 'x', ...timed, '--dry-run'],
      ['update', 'evt-1', '--subject', 'x', '--dry-run'],
    ]) {
      const { text: out, calls } = await run(argv);
      expect(out).toContain('DRY RUN');
      expect(out).not.toMatch(/Created|Updated/);
      expect(calls.length).toBe(0);
    }
  });

  it('a real delete prints the deletion', async () => {
    const { text: out } = await run(['delete', 'evt-1']);
    expect(out).toContain('Deleted event evt-1');
  });
});

describe('calendar list sort', () => {
  const SKIP2 = `${BASE}/me/calendar/calendarView?$skiptoken=p2`;

  it('sorts events by start ascending, with no-start last, across two out-of-order pages', async () => {
    // Page 1 returns B (10:00) and C (12:00); page 2 returns A (08:00) and NoStart.
    // After local sort the order must be A, B, C, NoStart.
    const base = makeCtx(
      ['list', '--start', '2026-12-15T00:00:00Z', '--end', '2026-12-16T00:00:00Z'],
      {},
      { command: 'calendar' },
    );
    stubFetch(base, (url) => {
      const page = url.includes('$skiptoken=p2')
        ? { value: [
            { id: 'a', subject: 'SortAlpha', start: { dateTime: '2026-12-15T08:00:00', timeZone: 'UTC' }, end: { dateTime: '2026-12-15T09:00:00', timeZone: 'UTC' }, isAllDay: false },
            { id: 'ns', subject: 'SortNone' },
          ] }
        : { value: [
            { id: 'b', subject: 'SortBeta', start: { dateTime: '2026-12-15T10:00:00', timeZone: 'UTC' }, end: { dateTime: '2026-12-15T11:00:00', timeZone: 'UTC' }, isAllDay: false },
            { id: 'c', subject: 'SortGamma', start: { dateTime: '2026-12-15T12:00:00', timeZone: 'UTC' }, end: { dateTime: '2026-12-15T13:00:00', timeZone: 'UTC' }, isAllDay: false },
          ], '@odata.nextLink': SKIP2 };
      return new Response(JSON.stringify(page), { status: 200 });
    });
    await calendarHandler(base.ctx);
    const out = text(base.out);
    const posA = out.indexOf('SortAlpha');
    const posB = out.indexOf('SortBeta');
    const posC = out.indexOf('SortGamma');
    const posNS = out.indexOf('SortNone');
    expect(posA).toBeGreaterThanOrEqual(0);
    expect(posA).toBeLessThan(posB);
    expect(posB).toBeLessThan(posC);
    expect(posNS).toBeGreaterThan(posC);
  });

  it('--json output is also sorted', async () => {
    const { text: out } = await run(
      ['list', '--start', '2026-12-15T00:00:00Z', '--end', '2026-12-16T00:00:00Z', '--json'],
      [{ value: [
        { id: 'z', subject: 'Z', start: { dateTime: '2026-12-15T14:00:00', timeZone: 'UTC' }, end: { dateTime: '2026-12-15T15:00:00', timeZone: 'UTC' }, isAllDay: false },
        { id: 'a', subject: 'A', start: { dateTime: '2026-12-15T08:00:00', timeZone: 'UTC' }, end: { dateTime: '2026-12-15T09:00:00', timeZone: 'UTC' }, isAllDay: false },
      ] }],
    );
    const arr = JSON.parse(out) as { id: string }[];
    expect(arr.map((e) => e.id)).toEqual(['a', 'z']);
  });
});

describe('calendar respond', () => {
  it('accept sends an EXPLICIT sendResponse: true — Graph defaults an omitted one to true', async () => {
    const { calls } = await run(['respond', 'evt-1', '--accept']);
    expect(JSON.parse(calls[0]?.body ?? '{}')).toEqual({ sendResponse: true });
  });

  it('decline and tentative send their own actions with the same explicit flag', async () => {
    const decline = await run(['respond', 'evt-1', '--decline']);
    expect(new URL(decline.calls[0]?.url ?? '').pathname).toContain('/decline');
    expect(JSON.parse(decline.calls[0]?.body ?? '{}')).toEqual({ sendResponse: true });
    const tentative = await run(['respond', 'evt-1', '--tentative']);
    expect(new URL(tentative.calls[0]?.url ?? '').pathname).toContain('/tentativelyAccept');
    expect(JSON.parse(tentative.calls[0]?.body ?? '{}')).toEqual({ sendResponse: true });
  });

  it('--no-send-response sends sendResponse: false and says the organizer is not notified', async () => {
    const { text: out, calls } = await run(['respond', 'evt-1', '--accept', '--no-send-response']);
    expect(JSON.parse(calls[0]?.body ?? '{}')).toEqual({ sendResponse: false });
    expect(out).toContain('NOT');
  });

  it('the output states whether a response was sent in either mode', async () => {
    const sent = await run(['respond', 'evt-1', '--accept']);
    expect(sent.text).toContain('sent the response');
    const quiet = await run(['respond', 'evt-1', '--accept', '--no-send-response']);
    expect(quiet.text).not.toContain('sent the response to');
  });

  it('--comment rides along only when a response is sent', async () => {
    const { calls } = await run(['respond', 'evt-1', '--tentative', '--comment', 'Running late']);
    expect(JSON.parse(calls[0]?.body ?? '{}')).toEqual({ sendResponse: true, comment: 'Running late' });
    await expect(run(['respond', 'evt-1', '--accept', '--comment', 'x', '--no-send-response'])).rejects.toThrow(/--comment/);
  });

  it('exactly one action is required', async () => {
    await expect(run(['respond', 'evt-1'])).rejects.toBeInstanceOf(UsageError);
    await expect(run(['respond', 'evt-1', '--accept', '--decline'])).rejects.toThrow(/exactly one/);
  });
});
