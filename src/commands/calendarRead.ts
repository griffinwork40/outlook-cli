/**
 * Read subcommands for `outlook calendar`: list, get.
 *
 * Reads accept Calendars.Read OR Calendars.ReadWrite (assertGrantIncludes is
 * a local pre-flight; Graph's 403 remains the authority). The list window is
 * Graph calendarView's required startDateTime/endDateTime pair — defaults to
 * now through now + 7 days. Both bounds must carry an offset or Z, because
 * calendarView reads an offset-less bound as UTC no matter what --timezone
 * says; --timezone on a read only controls the zone times are PRINTED in.
 *
 * Read output goes through calendarRender.ts: printed times always name the
 * zone they are in — the zone this request asked Graph for, UTC when no
 * --timezone was given.
 */

import { collectItems } from '../paginate.js';
import { UsageError } from '../errors.js';
import { emit } from '../command.js';
import { assertGrantIncludes, calendarReadScopes } from '../calendarScopes.js';
import { parseWindow } from '../calendarDateTime.js';
import { renderEventDetail, renderEventList, renderZone } from '../calendarRender.js';
import type { CommandContext } from '../command.js';
import type { RequestSpec } from '../types.js';

const READ_SELECT = 'subject,start,end,location,isAllDay,organizer,attendees,responseStatus,isCancelled';

/**
 * What `list` needs to render a line and nothing more: calendarView otherwise
 * downloads full bodies for every occurrence in the window.
 */
const LIST_SELECT =
  'id,subject,start,end,isAllDay,location,organizer,attendees,responseStatus,isCancelled,showAs,sensitivity,type,isOrganizer';

interface CalendarEvent {
  subject?: string;
  start?: { dateTime?: string; timeZone?: string };
  end?: { dateTime?: string };
  location?: { displayName?: string };
  isAllDay?: boolean;
  organizer?: { emailAddress?: { address?: string; name?: string } };
  attendees?: unknown[];
  responseStatus?: { response?: string };
  isCancelled?: boolean;
}

/**
 * The read request, built through client.buildSpec so a rendered request is
 * the exact URL. buildSpec seeds a GET with `Prefer: IdType="ImmutableId"`;
 * the timezone annotation must be COMBINED with it, not replace it — one Prefer
 * header carries both preferences comma-separated, so ids printed by a
 * --timezone read are the same format as every other command's. No --timezone
 * means Graph returns UTC and the default Prefer stands.
 */
function readSpec(
  ctx: CommandContext,
  path: string,
  query: Record<string, unknown>,
  tz: string | undefined,
): RequestSpec {
  const spec = ctx.client.buildSpec('GET', path, undefined, query);
  if (tz !== undefined) {
    const base = spec.headers?.['Prefer'];
    spec.headers = {
      ...spec.headers,
      Prefer: base === undefined ? `outlook.timezone="${tz}"` : `${base},outlook.timezone="${tz}"`,
    };
  }
  return spec;
}

/**
 * list: calendarView over the window, fetching the WHOLE window. get: one event.
 *
 * Both are reads, so they call the client directly and NEVER go through
 * guardMutation: the OUTLOOK_POLICY guard exists to gate mutations, its
 * calendar clause refuses request shapes it does not recognise (a GET is one),
 * and its readonly-scope gate would refuse a read-only sign-in. README:
 * "Reads are never affected."
 */
/** `--limit` caps the walk; absent means the whole window. */
function readLimit(ctx: CommandContext): number | undefined {
  if (!ctx.args.has('limit')) return undefined;
  const limit = ctx.args.num('limit');
  if (limit === undefined || !Number.isInteger(limit) || limit < 1) {
    throw new UsageError('--limit must be a whole number of at least 1.');
  }
  return limit;
}

export async function readEventsHandler(ctx: CommandContext, base: string, id?: string): Promise<void> {
  const user = ctx.args.str('user');
  const tz = ctx.args.str('timezone');
  await assertGrantIncludes(ctx, calendarReadScopes(user !== undefined));

  // The zone printed times are in is the zone the REQUEST asked for — never
  // whatever Graph happens to echo back.
  const zone = renderZone(tz ?? 'UTC');

  if (id !== undefined) {
    const path = `${base}/events/${encodeURIComponent(id)}`;
    const spec = readSpec(ctx, path, { $select: READ_SELECT }, tz);
    const event = await ctx.client.request<CalendarEvent>(spec);
    emit(ctx, event, () => renderEventDetail(event, zone));
    return;
  }

  const path = `${base}/calendarView`;
  const window = parseWindow(ctx.args.str('start'), ctx.args.str('end'));
  const query: Record<string, unknown> = {
    startDateTime: window.startDateTime,
    endDateTime: window.endDateTime,
    $select: LIST_SELECT,
    $orderby: 'start/dateTime asc',
  };
  // The window already bounds the result, so a partial page is a LIE about the
  // calendar: someone checking a week would book over what the next page holds.
  // So the walk follows EVERY nextLink (`all`), and --limit caps it only when
  // the caller asked for a cap.
  //
  // Every page request is sent with the SAME Prefer annotation as the first
  // one, so the times on page two are labelled in the zone the output claims —
  // a rebuilt, unannotated request would come back in UTC.
  const first = readSpec(ctx, path, query, tz);
  const events = await collectItems<CalendarEvent>(ctx.client, path, {
    query,
    headers: first.headers,
    limit: readLimit(ctx),
    all: true,
  });
  // Sort locally after collection. The request asks Graph for start/dateTime
  // ascending, but the output's ordering promise must not depend on Graph
  // honouring it — a local sort guarantees the order the caller sees.
  //
  // Sort key: (1) calendar date of the returned start (first 10 chars of
  // start.dateTime — the YYYY-MM-DD portion); (2) all-day entries before timed
  // entries on the same date; (3) the full start.dateTime string. Entries with
  // no start.dateTime sort last. Ties are stable (Array.sort is stable in V8).
  //
  // Timed entries come back in the zone the Prefer header named, so comparing
  // their full strings is chronologically sound within a single response.
  // Whether Graph converts all-day entries under Prefer: outlook.timezone is
  // not documented, so their position is determined only by the date portion
  // (key 1), placing them before all timed entries on the same date (key 2).
  const sorted = [...events].sort((a, b) => {
    const sa = a.start?.dateTime;
    const sb = b.start?.dateTime;
    if (sa === undefined && sb === undefined) return 0;
    if (sa === undefined) return 1;
    if (sb === undefined) return -1;
    // Key 1: calendar date (first 10 chars).
    const da = sa.slice(0, 10);
    const db = sb.slice(0, 10);
    if (da < db) return -1;
    if (da > db) return 1;
    // Key 2: all-day before timed on the same date.
    const aa = a.isAllDay === true ? 0 : 1;
    const ab = b.isAllDay === true ? 0 : 1;
    if (aa !== ab) return aa - ab;
    // Key 3: full start.dateTime string.
    return sa < sb ? -1 : sa > sb ? 1 : 0;
  });
  emit(ctx, sorted, () => renderEventList(sorted, zone, 'No events in the window.'));
}
