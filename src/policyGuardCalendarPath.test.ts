/**
 * Tests for evaluatePolicy's calendar-path guard: a mutating request whose URL
 * targets a calendar resource but did not come from the `calendar` command is
 * refused regardless of method or command. Ordinary (non-calendar) requests
 * from the same commands are still allowed when the policy permits them.
 */
import { describe, expect, it } from 'vitest';
import { evaluatePolicy } from './policyGuard.js';
import { ARCHIVE, setup } from './policyTestUtils.js';

const PERMISSIVE = {
  allowCommands: ['draft', 'tasks', 'move', 'calendar'],
  calendar: { allowAttendees: true, allowRespond: true, allowUsers: ['carol@example.com'] },
};

/** Build a minimal PolicyInput for evaluatePolicy — no ctx needed. */
async function input(
  command: string,
  method: string,
  url: string,
  policy: object = PERMISSIVE,
) {
  const { ctx } = await setup(['MSG1', '--folder', ARCHIVE], command, { policy });
  return {
    env: ctx.env,
    command,
    subcommand: undefined as string | undefined,
    spec: { method, url },
    dryRun: false,
    lookupSender: async () => undefined,
  };
}

describe('calendar-path guard: non-calendar commands cannot mutate calendar resources', () => {
  const CALENDAR_URLS = [
    'https://graph.microsoft.com/v1.0/me/calendar/events',
    'https://graph.microsoft.com/v1.0/me/events/EVT-1',
    'https://graph.microsoft.com/v1.0/users/a%40b.com/calendar/events/EVT-1',
    'https://graph.microsoft.com/v1.0/me/calendars/CAL-1/events',
    'https://graph.microsoft.com/v1.0/me/calendarView/EVT-1',
    'https://graph.microsoft.com/v1.0/me/calendarGroups/G1/calendars',
  ];

  for (const url of CALENDAR_URLS) {
    for (const [command, method] of [
      ['draft', 'POST'],
      ['draft', 'PATCH'],
      ['draft', 'DELETE'],
      ['tasks', 'POST'],
      ['move', 'POST'],
    ] as [string, string][]) {
      it(`refuses ${method} ${url.replace('https://graph.microsoft.com/v1.0', '')} from '${command}'`, async () => {
        const verdict = await evaluatePolicy(await input(command, method, url));
        expect(verdict?.allowed).toBe(false);
        expect(verdict?.rule).toBe('calendar');
      });
    }
  }

  it('refuses a /users/... calendar path even when calendar.allowUsers names the user', async () => {
    // allowUsers cannot open this path: the guard fires before evaluateCalendarClause.
    const url = 'https://graph.microsoft.com/v1.0/users/carol%40example.com/calendar/events';
    const verdict = await evaluatePolicy(await input('draft', 'POST', url));
    expect(verdict?.allowed).toBe(false);
    expect(verdict?.rule).toBe('calendar');
  });

  it('GET to a calendar URL is not refused (the check is method-gated)', async () => {
    const url = 'https://graph.microsoft.com/v1.0/me/calendar/events';
    const verdict = await evaluatePolicy(await input('draft', 'GET', url));
    expect(verdict?.rule).not.toBe('calendar');
  });
});

describe('calendar-path guard: ordinary requests from the same commands are still allowed', () => {
  it('tasks create (POST /me/todo/lists/{id}/tasks) is allowed', async () => {
    const url = 'https://graph.microsoft.com/v1.0/me/todo/lists/L1/tasks';
    const verdict = await evaluatePolicy(await input('tasks', 'POST', url));
    expect(verdict?.allowed).toBe(true);
  });

  it('tasks delete (DELETE /me/todo/lists/{id}/tasks/{id}) is allowed', async () => {
    const url = 'https://graph.microsoft.com/v1.0/me/todo/lists/L1/tasks/T1';
    const verdict = await evaluatePolicy(await input('tasks', 'DELETE', url));
    expect(verdict?.allowed).toBe(true);
  });

  it('PATCH to /me/messages/{id} from an allowed command is allowed', async () => {
    const url = 'https://graph.microsoft.com/v1.0/me/messages/MSG1';
    const verdict = await evaluatePolicy(await input('draft', 'PATCH', url));
    expect(verdict?.allowed).toBe(true);
  });

  it('a path whose segment merely CONTAINS the letters "events" is not refused (whole-segment match)', async () => {
    // /me/todo/lists/L1/tasks/eventsABC — "events" is a prefix, not a full segment
    const url = 'https://graph.microsoft.com/v1.0/me/todo/lists/L1/tasks/eventsABC';
    const verdict = await evaluatePolicy(await input('tasks', 'DELETE', url));
    expect(verdict?.allowed).toBe(true);
  });

  it('a path whose segment merely CONTAINS "calendar" is not refused (whole-segment match)', async () => {
    // /me/messages/calendarXYZ — "calendar" appears inside a segment, not as its own
    const url = 'https://graph.microsoft.com/v1.0/me/messages/calendarXYZ';
    const verdict = await evaluatePolicy(await input('draft', 'PATCH', url));
    expect(verdict?.allowed).toBe(true);
  });
});
