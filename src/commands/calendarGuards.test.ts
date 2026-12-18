/**
 * `outlook calendar` against the three gates around it: the OUTLOOK_POLICY
 * guard (reads must never be subject to it), the local missing-scope check
 * (never on a dry run, always before a real request), and Graph's bodyless
 * success answers (a real delete or respond must still report what happened).
 *
 * Safety-relevant: each case here was a real defect during development. Reads
 * were once routed through the mutation guard, so any policy refused them; a
 * dry run once failed on the scope check; and a bodyless 204/202 was once
 * taken for a dry run, so a real deletion or response printed nothing.
 */

import { describe, expect, it } from 'vitest';
import type { CommandContext } from '../command.js';
import { MissingScopeError } from '../errors.js';
import { authWithoutCalendar, calendarCommand, createWith, ctxFor, paths } from '../policyCalendarTestUtils.js';
import { text } from './testUtils.js';

const ME = '/v1.0/me/calendar';
const go = (s: { ctx: CommandContext }) => calendarCommand.handler(s.ctx);
const NOTHING_ALLOWED = { allowCommands: [] };

const WRITES: string[][] = [
  createWith(),
  ['update', 'EVT-1', '--subject', 'New title'],
  ['delete', 'EVT-1'],
  ['respond', 'EVT-1', '--accept'],
];

describe('calendar reads are never subject to the policy', () => {
  it('list works under a policy that allows no command at all', async () => {
    const argv = ['list', '--start', '2026-01-15T00:00:00Z', '--end', '2026-01-16T00:00:00Z'];
    const s = await ctxFor(argv, { event: { value: [] } }, NOTHING_ALLOWED);
    await go(s);
    expect(paths(s.calls)).toEqual([`GET ${ME}/calendarView`]);
  });

  it('get works under a policy that allows no command at all', async () => {
    const event = { id: 'EVT-1', subject: 'Dentist', start: { dateTime: '2026-01-15T09:00:00' }, end: { dateTime: '2026-01-15T10:00:00' } };
    const s = await ctxFor(['get', 'EVT-1'], { event }, NOTHING_ALLOWED);
    await go(s);
    expect(paths(s.calls)).toEqual([`GET ${ME}/events/EVT-1`]);
    expect(text(s.out)).toContain('Dentist');
  });

  it('--dry-run does not turn a read into a printed request', async () => {
    const s = await ctxFor(['get', 'EVT-1', '--dry-run'], { event: { id: 'EVT-1', subject: 'Dentist' } }, NOTHING_ALLOWED);
    await go(s);
    expect(paths(s.calls)).toEqual([`GET ${ME}/events/EVT-1`]);
  });
});

describe('calendar writes and the missing-scope check', () => {
  const policy = { allowCommands: ['calendar'], calendar: { allowRespond: true } };

  it.each(WRITES)('%s ... --dry-run prints the request even when the sign-in lacks the scope', async (...argv) => {
    const s = await ctxFor([...argv, '--dry-run'], { auth: authWithoutCalendar() }, policy);
    await go(s);
    expect(s.calls).toEqual([]);
    expect(text(s.out)).toContain('DRY RUN');
  });

  it.each(WRITES)('%s ... for real stops before any request and names the fix', async (...argv) => {
    const s = await ctxFor(argv, { auth: authWithoutCalendar() }, policy);
    const error = await go(s).then(
      () => undefined,
      (e: unknown) => e,
    );
    expect(error).toBeInstanceOf(MissingScopeError);
    expect((error as Error).message).toContain('--add-scopes Calendars.ReadWrite');
    expect(s.calls).toEqual([]);
  });

  it('a --user write asks for the shared scope, not the plain one', async () => {
    const s = await ctxFor([...createWith(), '--user', 'owner@example.com'], {}, policy);
    const error = await go(s).then(
      () => undefined,
      (e: unknown) => e,
    );
    expect(error).toBeInstanceOf(MissingScopeError);
    expect((error as Error).message).toContain('--add-scopes Calendars.ReadWrite.Shared');
    expect(s.calls).toEqual([]);
  });
});

describe('calendar writes report a bodyless success', () => {
  it('a real delete (204, no body) says the event was deleted', async () => {
    const s = await ctxFor(['delete', 'EVT-1'], {}, { allowCommands: ['calendar'] });
    await go(s);
    expect(paths(s.calls)).toEqual([`GET ${ME}/events/EVT-1`, `DELETE ${ME}/events/EVT-1`]);
    expect(text(s.out)).toContain('Deleted event EVT-1.');
  });

  it('a real respond (202, no body) says what was sent', async () => {
    const policy = { allowCommands: ['calendar'], calendar: { allowRespond: true } };
    const sent = await ctxFor(['respond', 'EVT-1', '--accept'], {}, policy);
    await go(sent);
    expect(text(sent.out)).toMatch(/Responded "accept".*sent the response to the organizer/);

    const quiet = await ctxFor(['respond', 'EVT-1', '--decline', '--no-send-response', '--json'], {}, policy);
    await go(quiet);
    expect(JSON.parse(text(quiet.out))).toEqual({ responded: 'decline', sendResponse: false, id: 'EVT-1' });
  });
});
