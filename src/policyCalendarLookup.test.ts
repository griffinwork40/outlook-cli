/**
 * The `calendar` policy clause, part 2: update and delete, which cannot be
 * judged from the request alone. Changing or deleting a meeting mails its
 * attendees, so unless calendar.allowAttendees is true the guard first reads
 * the event and refuses when it has attendees or the owner is not the
 * organizer. Also covers what --dry-run reports, since a dry run must not
 * make that read.
 *
 * Safety-relevant: these run through the real guard and its real event lookup
 * (policyGuard.ts), against a fake Graph. The exact request sequence is
 * asserted, so a lookup against the wrong path, or a write sent after a
 * failed check, fails here.
 */

import { describe, expect, it } from 'vitest';
import type { CommandContext } from './command.js';
import { text } from './commands/testUtils.js';
import { PolicyRefusedError } from './errors.js';
import { NO_ATTENDEES, OWNER_ONLY, WITH_OTHER, calendarCommand, createWith, ctxFor, paths } from './policyCalendarTestUtils.js';
import { expectRefused } from './policyTestUtils.js';

const EVENT = '/v1.0/me/calendar/events/EVT-1';
const policy = (calendar?: Record<string, unknown>) => ({
  allowCommands: ['calendar'],
  ...(calendar === undefined ? {} : { calendar }),
});
const go = (s: { ctx: CommandContext }) => calendarCommand.handler(s.ctx);

const WRITES = [
  ['update', ['update', 'EVT-1', '--subject', 'New title'], 'PATCH'],
  ['delete', ['delete', 'EVT-1'], 'DELETE'],
] as const;

describe.each(WRITES)('calendar clause: %s checks the live event', (_name, argv, method) => {
  it('goes ahead when the event has no attendees and the owner organizes it', async () => {
    const s = await ctxFor([...argv], { event: NO_ATTENDEES }, policy());
    await go(s);
    expect(paths(s.calls)).toEqual([`GET ${EVENT}`, `${method} ${EVENT}`]);
    const lookup = new URL(s.calls[0]?.url ?? '');
    expect(lookup.searchParams.get('$select')).toBe('attendees,isOrganizer');
  });

  it.each([
    ['the event has attendees', OWNER_ONLY],
    ['someone else organizes it', WITH_OTHER],
    ['the owner is not the organizer, even with no attendees', { attendees: [], isOrganizer: false }],
    ['the lookup returns no attendees field', { isOrganizer: true }],
    ['the lookup returns no organizer flag', { attendees: [] }],
    ['the lookup returns an empty object', {}],
  ])('is refused when %s, and nothing is written', async (_why, event) => {
    const s = await ctxFor([...argv], { event }, policy());
    await expectRefused(go(s), 'calendar.allowAttendees');
    expect(paths(s.calls)).toEqual([`GET ${EVENT}`]);
  });

  it('is not written when the lookup itself fails', async () => {
    const s = await ctxFor([...argv], { lookupFails: true }, policy());
    const error = await go(s).then(
      () => undefined,
      (e: unknown) => e,
    );
    expect(error).toBeInstanceOf(Error);
    expect(error).not.toBeInstanceOf(PolicyRefusedError);
    expect(paths(s.calls)).toEqual([`GET ${EVENT}`]);
  });

  it('skips the lookup when allowAttendees is true, even for a meeting', async () => {
    const s = await ctxFor([...argv], { event: WITH_OTHER }, policy({ allowAttendees: true }));
    await go(s);
    expect(paths(s.calls)).toEqual([`${method} ${EVENT}`]);
  });

  it('under --dry-run makes no request and says the event check was skipped', async () => {
    const s = await ctxFor([...argv, '--dry-run'], { event: WITH_OTHER }, policy());
    await go(s);
    expect(s.calls).toEqual([]);
    expect(text(s.out)).toMatch(/would ALLOW unless the event turns out to have attendees/);
  });
});

describe('calendar clause: update with an attendee list', () => {
  const argv = ['update', 'EVT-1', '--attendee', 'bob@example.com'];

  it('is refused on the request alone, before any lookup', async () => {
    const s = await ctxFor(argv, { event: NO_ATTENDEES }, policy());
    await expectRefused(go(s), 'calendar.allowAttendees');
    expect(s.calls).toEqual([]);
  });

  it('is sent when allowAttendees is true', async () => {
    const s = await ctxFor(argv, {}, policy({ allowAttendees: true }));
    await go(s);
    expect(paths(s.calls)).toEqual([`PATCH ${EVENT}`]);
  });
});

describe('calendar clause: what --dry-run and --json report', () => {
  it('a dry run of a refused request reports the refusal instead of throwing, and sends nothing', async () => {
    const respond = await ctxFor(['respond', 'EVT-1', '--accept', '--dry-run'], {}, policy());
    await go(respond);
    expect(respond.calls).toEqual([]);
    expect(text(respond.out)).toMatch(/would REFUSE \(calendar\.allowRespond\)/);

    const create = await ctxFor([...createWith('bob@example.com'), '--dry-run'], {}, policy());
    await go(create);
    expect(create.calls).toEqual([]);
    expect(text(create.out)).toMatch(/would REFUSE \(calendar\.allowAttendees\)/);
  });

  it('a dry run of an allowed private entry says it would be allowed', async () => {
    const s = await ctxFor([...createWith(), '--dry-run'], {}, policy());
    await go(s);
    expect(s.calls).toEqual([]);
    expect(text(s.out)).toMatch(/would ALLOW this request/);
  });

  it('--dry-run --json carries the verdict and the skipped event check', async () => {
    const s = await ctxFor(['delete', 'EVT-1', '--dry-run', '--json'], {}, policy());
    await go(s);
    expect(s.calls).toEqual([]);
    const printed = JSON.parse(text(s.out)) as { dryRun: boolean; policy: Record<string, unknown> };
    expect(printed.dryRun).toBe(true);
    expect(printed.policy).toMatchObject({ allowed: true, eventCheck: 'skipped-dry-run' });
  });

  it('a real refusal under --json prints the rule that refused', async () => {
    const s = await ctxFor(['respond', 'EVT-1', '--accept', '--json'], {}, policy());
    await expectRefused(go(s), 'calendar.allowRespond');
    const printed = JSON.parse(text(s.out)) as { error: { code: string; rule: string } };
    expect(printed.error).toMatchObject({ code: 'PolicyRefused', rule: 'calendar.allowRespond' });
  });
});
