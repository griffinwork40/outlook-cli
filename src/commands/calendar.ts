/**
 * `outlook calendar <subcommand>` — calendar events via Microsoft Graph
 * /me/calendar/events (and /users/{id}/calendar/events with --user).
 *
 * Safety-relevant: every state-changing call goes through guardMutation, so
 * OUTLOOK_POLICY (including the calendar clause) and --dry-run are enforced
 * in one place. Reads never go through the guard: the policy gates mutations,
 * not the calendar you are allowed to look at.
 *
 * `cancel` and `forward` are NOT implemented: both send mail to other people
 * (a cancellation notice, a forwarded invitation), which is exactly the class
 * of action this CLI refuses to take on the owner's behalf unasked. Their
 * absence is what the policy clause tests prove fail closed.
 *
 * Datetimes go through calendarDateTime.ts: no zone guessing, ever.
 */

import { UsageError } from '../errors.js';
import { timezoneFlag } from '../calendarDateTime.js';
import type { CommandContext, CommandSpec } from '../command.js';
import { readEventsHandler } from './calendarRead.js';
import { createHandler, deleteHandler, updateHandler } from './calendarWrite.js';
import { respondHandler } from './calendarRespond.js';

const SUBCOMMANDS = ['list', 'get', 'create', 'update', 'delete', 'respond'] as const;

/** Which calendar mailbox: /me by default, the shared mailbox with --user. */
function calendarBase(ctx: CommandContext): string {
  const user = ctx.args.str('user');
  return user === undefined ? '/me/calendar' : `/users/${encodeURIComponent(user)}/calendar`;
}

export async function calendarHandler(ctx: CommandContext): Promise<void> {
  const sub = ctx.args.positionals[0];
  // Fail on a bad zone name before any request is built, whatever the subcommand.
  timezoneFlag(ctx.args.str('timezone'));
  switch (sub) {
    case 'list':
      return readEventsHandler(ctx, calendarBase(ctx));
    case 'get':
      return readEventsHandler(ctx, calendarBase(ctx), ctx.args.requirePositional(1, '<event id>'));
    case 'create':
      return createHandler(ctx, calendarBase(ctx));
    case 'update':
      return updateHandler(ctx, calendarBase(ctx));
    case 'delete':
      return deleteHandler(ctx, calendarBase(ctx));
    case 'respond':
      return respondHandler(ctx, calendarBase(ctx));
    default:
      throw new UsageError(
        `Unknown calendar subcommand${sub === undefined ? '' : ` "${sub}"`}. ` +
          `Valid subcommands: ${SUBCOMMANDS.join(', ')}.`,
      );
  }
}

export const calendarCommand: CommandSpec = {
  name: 'calendar',
  // mutating:true so the readonly-scope gate in guardMutation protects the
  // create/update/delete/respond paths; the read subcommands never reach it.
  summary: 'List calendar events; create, update and delete events; answer invitations',
  mutating: true,
  usage:
    'outlook calendar list [--start <datetime>] [--end <datetime>] [--limit N] [--timezone <tz>] [--user <mailbox>]\n' +
    '  outlook calendar get <eventId> [--timezone <tz>] [--user <mailbox>]\n' +
    '  outlook calendar create --subject <s> --start <dt> --end <dt> [--timezone <tz>] [--all-day] [--end <lastDay>]\n' +
    '    [--location <place>] [--body <text>] [--body-html <html>] [--show-as free|tentative|busy|oof|workingElsewhere]\n' +
    '    [--private] [--reminder <minutes>] [--attendee <mailbox> [optional]] [--user <mailbox>]\n' +
    '  outlook calendar update <eventId> [any create field] [--user <mailbox>]\n' +
    '  outlook calendar delete <eventId> [--user <mailbox>]\n' +
    '  outlook calendar respond <eventId> --accept|--decline|--tentative [--comment <text>] [--no-send-response] [--user <mailbox>]\n' +
    '  a --start/--end that carries an offset or Z needs no --timezone; one without needs --timezone',
  handler: calendarHandler,
};
