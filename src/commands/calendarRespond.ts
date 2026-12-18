/**
 * `outlook calendar respond` — accept / decline / tentatively accept a
 * meeting via Graph POST .../events/{id}/{action}.
 *
 * Safety-relevant: responding COMMITTS the owner's answer, and the organizer is
 * mailed unless the response is suppressed. Graph defaults an OMITTED
 * sendResponse to TRUE, so this always sends an explicit boolean — `true` by
 * default, `false` under --no-send-response — and the output says which of the
 * two happened. A silent mail to a colleague is the one outcome the CLI must
 * never leave implicit. The calendar policy clause refuses the whole subcommand
 * unless `calendar.allowRespond` is true.
 */

import { emit, guardMutation } from '../command.js';
import { UsageError } from '../errors.js';
import { assertGrantIncludes, calendarWriteScopes } from '../calendarScopes.js';
import type { CommandContext } from '../command.js';

const ACTIONS = { accept: 'accept', decline: 'decline', tentative: 'tentativelyAccept' } as const;
type ActionKey = keyof typeof ACTIONS;

export async function respondHandler(ctx: CommandContext, base: string): Promise<void> {
  const id = ctx.args.requirePositional(1, '<event id>');
  const chosen = (Object.keys(ACTIONS) as ActionKey[]).filter((key) => ctx.args.bool(key));
  if (chosen.length !== 1) {
    throw new UsageError('calendar respond needs exactly one of --accept, --decline, --tentative.');
  }
  const action = ACTIONS[chosen[0] as ActionKey];

  await assertGrantIncludes(ctx, calendarWriteScopes(ctx.args.str('user') !== undefined));

  // args.ts records --no-send-response under the bare name, so the flag is read
  // by presence: absent means "send it", false means "record the answer only".
  const sendResponse = !ctx.args.has('send-response') || ctx.args.bool('send-response');
  const comment = ctx.args.str('comment');
  if (comment !== undefined && !sendResponse) {
    throw new UsageError('--comment is the response comment; it is only sent when a response is sent, so it needs the default (not --no-send-response).');
  }

  const body: Record<string, unknown> = { sendResponse };
  if (comment !== undefined) body.comment = comment;

  const spec = ctx.client.buildSpec('POST', `${base}/events/${encodeURIComponent(id)}/${action}`, body);
  await guardMutation(ctx, spec, () => ctx.client.request<unknown>(spec));
  // Graph answers with 202 and no body, so an undefined result cannot tell a
  // dry run from a success: ask the context instead.
  if (ctx.dryRun) return; // --dry-run already printed the request
  emit(ctx, { responded: action, sendResponse, id }, () =>
    `Responded "${action}" to event ${id}, and ${sendResponse ? 'sent the response to the organizer' : 'the organizer was NOT notified'}.`,
  );
}