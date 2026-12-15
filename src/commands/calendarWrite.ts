/**
 * Write subcommands for `outlook calendar`: create, update, delete.
 *
 * Safety-relevant: every request here goes through guardMutation, which
 * enforces OUTLOOK_POLICY — including the calendar clause (policyCalendar.ts)
 * that refuses attendee-creating events, attendee-touching updates, deletes of
 * events with attendees or another organizer, and meeting responses, unless
 * the policy explicitly allows them. --dry-run prints the request and the
 * would-be verdict and sends NOTHING. Every handler below returns as soon as
 * guardMutation hands back undefined: printing "Created …"/"Deleted …" after
 * the DRY RUN block reports an action that never went out.
 */

import { emit, guardMutation } from '../command.js';
import { UsageError } from '../errors.js';
import { eventBody } from '../calendarEventBody.js';
import { assertGrantIncludes, calendarWriteScopes } from '../calendarScopes.js';
import type { CommandContext } from '../command.js';

async function checkWrite(ctx: CommandContext): Promise<void> {
  await assertGrantIncludes(ctx, calendarWriteScopes(ctx.args.str('user') !== undefined));
}

/** POST /calendar/events — the policy clause decides when attendees may ride. */
export async function createHandler(ctx: CommandContext, base: string): Promise<void> {
  const body = eventBody(ctx);
  if (body.subject === undefined) throw new UsageError('calendar create requires --subject.');
  if (body.start === undefined || body.end === undefined) {
    throw new UsageError('calendar create requires --start and --end (or --all-day with --start).');
  }
  await checkWrite(ctx);
  const spec = ctx.client.buildSpec('POST', `${base}/events`, body);
  const event = await guardMutation(ctx, spec, () => ctx.client.request<Record<string, unknown>>(spec));
  if (event === undefined) return; // --dry-run already printed the request
  emit(ctx, event, () => `Created "${String(event.subject ?? body.subject)}" (id: ${String(event.id ?? '?')}).`);
}

/** PATCH /calendar/events/{id} — partial body; the clause guards attendee effects. */
export async function updateHandler(ctx: CommandContext, base: string): Promise<void> {
  const id = ctx.args.requirePositional(1, '<event id>');
  const body = eventBody(ctx);
  if (Object.keys(body).length === 0) {
    throw new UsageError('calendar update needs at least one field to change (see calendar create flags).');
  }
  await checkWrite(ctx);
  const spec = ctx.client.buildSpec('PATCH', `${base}/events/${encodeURIComponent(id)}`, body);
  const event = await guardMutation(ctx, spec, () => ctx.client.request<Record<string, unknown>>(spec));
  if (event === undefined) return;
  emit(ctx, event, () => `Updated "${String(event.subject ?? '?')}" (id: ${String(event.id ?? id)}).`);
}

/** DELETE /calendar/events/{id} — the clause checks attendees/organizer live. */
export async function deleteHandler(ctx: CommandContext, base: string): Promise<void> {
  const id = ctx.args.requirePositional(1, '<event id>');
  await checkWrite(ctx);
  const spec = ctx.client.buildSpec('DELETE', `${base}/events/${encodeURIComponent(id)}`);
  await guardMutation(ctx, spec, () => ctx.client.request<unknown>(spec));
  // Graph answers a delete with 204 and no body, so an undefined result cannot
  // tell a dry run from a success: ask the context instead.
  if (ctx.dryRun) return; // --dry-run already printed the request
  emit(ctx, { deleted: true, id }, () => `Deleted event ${id}.`);
}