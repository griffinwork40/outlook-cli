/**
 * The `calendar` policy clause, part 1: the rules decided from the request
 * alone — respond, create with attendees, another mailbox, unknown shapes —
 * and the "no policy means no clause" baseline. Part 2
 * (policyCalendarLookup.test.ts) covers the live event lookup and dry-run.
 *
 * Safety-relevant: this is the code-level form of the owner's rule that
 * nothing reaches other people without his OK. Every rule is tested in both
 * directions through the real command, the real guard and a fake Graph, and
 * each refusal also asserts that NOTHING was sent.
 */

import { describe, expect, it } from 'vitest';
import type { CommandContext } from './command.js';
import { evaluateCalendarClause } from './policyCalendar.js';
import {
  SHARED_WRITE_SCOPES,
  authWith,
  bareCtx,
  calendarCommand,
  createWith,
  ctxFor,
  paths,
} from './policyCalendarTestUtils.js';
import { expectRefused } from './policyTestUtils.js';

const ME = '/v1.0/me/calendar/events';
const OWNER = '/v1.0/users/owner%40example.com/calendar/events';
const shared = { auth: authWith(SHARED_WRITE_SCOPES) };

/** A policy that allows every calendar subcommand, plus an optional clause. */
const policy = (calendar?: Record<string, unknown>) => ({
  allowCommands: ['calendar'],
  ...(calendar === undefined ? {} : { calendar }),
});
const go = (s: { ctx: CommandContext }) => calendarCommand.handler(s.ctx);

const RESPONSES = [
  ['--accept', 'accept'],
  ['--decline', 'decline'],
  ['--tentative', 'tentativelyAccept'],
] as const;

describe('calendar clause: respond needs calendar.allowRespond', () => {
  it.each(RESPONSES)('%s is refused when the clause is absent', async (flag) => {
    const s = await ctxFor(['respond', 'EVT-1', flag], {}, policy());
    await expectRefused(go(s), 'calendar.allowRespond');
    expect(s.calls).toEqual([]);
  });

  it('is refused when allowRespond is false, and allowAttendees does not stand in for it', async () => {
    for (const clause of [{ allowRespond: false }, { allowAttendees: true }, {}]) {
      const s = await ctxFor(['respond', 'EVT-1', '--accept'], {}, policy(clause));
      await expectRefused(go(s), 'calendar.allowRespond');
      expect(s.calls).toEqual([]);
    }
  });

  it.each(RESPONSES)('%s is sent when allowRespond is true', async (flag, action) => {
    const s = await ctxFor(['respond', 'EVT-1', flag], {}, policy({ allowRespond: true }));
    await go(s);
    expect(paths(s.calls)).toEqual([`POST ${ME}/EVT-1/${action}`]);
  });
});

describe('calendar clause: create and attendees', () => {
  it('a private entry (no attendees) is allowed with no clause at all', async () => {
    const s = await ctxFor(createWith(), {}, policy());
    await go(s);
    expect(paths(s.calls)).toEqual([`POST ${ME}`]);
  });

  it('attendees are refused unless allowAttendees is exactly true', async () => {
    for (const clause of [undefined, {}, { allowAttendees: false }, { allowRespond: true }]) {
      const s = await ctxFor(createWith('bob@example.com'), {}, policy(clause));
      await expectRefused(go(s), 'calendar.allowAttendees');
      expect(s.calls).toEqual([]);
    }
  });

  it('attendees are sent when allowAttendees is true', async () => {
    const s = await ctxFor(createWith('bob@example.com'), {}, policy({ allowAttendees: true }));
    await go(s);
    expect(paths(s.calls)).toEqual([`POST ${ME}`]);
  });

  it('any attendees value other than absent or an empty array counts as attendees', async () => {
    const verdict = (attendees: unknown) =>
      evaluateCalendarClause({
        policy: policy(),
        spec: { method: 'POST', url: `https://graph.microsoft.com${ME}`, body: { attendees } },
        dryRun: false,
        lookupEvent: async () => {
          throw new Error('create must not look anything up');
        },
      });
    for (const malformed of [{}, 'bob@example.com', null, 0, [{}]]) {
      expect(await verdict(malformed)).toMatchObject({ kind: 'refuse', rule: 'calendar.allowAttendees' });
    }
    expect(await verdict([])).toEqual({ kind: 'allow' });
    expect(await verdict(undefined)).toEqual({ kind: 'allow' });
  });
});

describe('calendar clause: another mailbox needs calendar.allowUsers', () => {
  const asOwner = [...createWith(), '--user', 'owner@example.com'];

  it('a --user write is refused when the mailbox is not listed, whatever else is switched on', async () => {
    const everything = { allowAttendees: true, allowRespond: true };
    for (const clause of [undefined, everything, { ...everything, allowUsers: [] }, { allowUsers: ['alice@example.com'] }]) {
      const s = await ctxFor(asOwner, shared, policy(clause));
      await expectRefused(go(s), 'calendar.allowUsers');
      expect(s.calls).toEqual([]);
    }
  });

  it('respond and delete on another mailbox are refused the same way', async () => {
    const clause = { allowAttendees: true, allowRespond: true };
    for (const argv of [['respond', 'EVT-1', '--accept'], ['delete', 'EVT-1']]) {
      const s = await ctxFor([...argv, '--user', 'owner@example.com'], shared, policy(clause));
      await expectRefused(go(s), 'calendar.allowUsers');
      expect(s.calls).toEqual([]);
    }
  });

  it('a listed mailbox is allowed, compared case-insensitively against the decoded address', async () => {
    const s = await ctxFor(asOwner, shared, policy({ allowUsers: ['Owner@Example.COM'] }));
    await go(s);
    expect(paths(s.calls)).toEqual([`POST ${OWNER}`]);
  });

  it('allowUsers does not switch attendees on for that mailbox', async () => {
    const argv = [...createWith('bob@example.com'), '--user', 'owner@example.com'];
    const s = await ctxFor(argv, shared, policy({ allowUsers: ['owner@example.com'] }));
    await expectRefused(go(s), 'calendar.allowAttendees');
    expect(s.calls).toEqual([]);
  });

  it('the live lookup for a --user write reads that same mailbox, then writes it', async () => {
    const s = await ctxFor(['delete', 'EVT-1', '--user', 'owner@example.com'], shared, policy({ allowUsers: ['owner@example.com'] }));
    await go(s);
    expect(paths(s.calls)).toEqual([`GET ${OWNER}/EVT-1`, `DELETE ${OWNER}/EVT-1`]);
  });

  it('writes to the signed-in mailbox are unaffected by allowUsers', async () => {
    const s = await ctxFor(createWith(), {}, policy({ allowUsers: [] }));
    await go(s);
    expect(paths(s.calls)).toEqual([`POST ${ME}`]);
  });
});

describe('calendar clause: unrecognised writes fail closed', () => {
  const permissive = policy({ allowAttendees: true, allowRespond: true });
  const UNKNOWN: [string, string][] = [
    ['DELETE', ME], // the whole collection
    ['PATCH', `${ME}/EVT-1/extensions`],
    ['POST', `${ME}/EVT-1/cancel`],
    ['POST', `${ME}/EVT-1/forward`],
    ['POST', '/v1.0/me/calendar/calendarView'],
    ['PUT', `${ME}/EVT-1`],
    ['POST', '/v1.0/me/calendars'],
  ];

  it.each(UNKNOWN)('%s %s is refused with every switch on, for real and under --dry-run', async (method, path) => {
    for (const dryRun of [false, true]) {
      const result = await evaluateCalendarClause({
        policy: permissive,
        spec: { method, url: `https://graph.microsoft.com${path}`, body: {} },
        dryRun,
        lookupEvent: async () => {
          throw new Error('an unrecognised request must not trigger a lookup');
        },
      });
      expect(result).toMatchObject({ kind: 'refuse', rule: 'calendar' });
    }
  });
});

describe('calendar clause: no OUTLOOK_POLICY means no clause', () => {
  it('attendees, respond and delete all go out, with no lookup', async () => {
    const create = bareCtx(createWith('bob@example.com'));
    await go(create);
    expect(paths(create.calls)).toEqual([`POST ${ME}`]);

    const respond = bareCtx(['respond', 'EVT-1', '--decline']);
    await go(respond);
    expect(paths(respond.calls)).toEqual([`POST ${ME}/EVT-1/decline`]);

    const remove = bareCtx(['delete', 'EVT-1']);
    await go(remove);
    expect(paths(remove.calls)).toEqual([`DELETE ${ME}/EVT-1`]);
  });
});
