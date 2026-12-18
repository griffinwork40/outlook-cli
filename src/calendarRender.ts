/**
 * Human rendering for `outlook calendar` reads (list / get).
 *
 * Lives outside src/output.ts, which is at the 350-LOC gate. The contract: a
 * compact list (start, end, subject, location, a marker when the event has
 * attendees or the owner is not the organizer) plus a detail view.
 *
 * Time-zone safety: Graph returns UTC unless a `Prefer: outlook.timezone`
 * header was sent, so every rendered time names the zone it is printed in —
 * the caller passes the zone the request actually asked for ("UTC" when no
 * --timezone was given). A rendered time is never zone-less.
 */

export interface RenderEvent {
  subject?: string;
  start?: { dateTime?: string; timeZone?: string };
  end?: { dateTime?: string };
  location?: { displayName?: string };
  isAllDay?: boolean;
  organizer?: { emailAddress?: { address?: string; name?: string } };
  attendees?: unknown[];
  responseStatus?: { response?: string };
  isCancelled?: boolean;
  showAs?: string;
  sensitivity?: string;
}

/**
 * The zone printed times are in: the one the read requested. Graph echoes the
 * requested zone on every timed entry, but the request is the promise —
 * whether Graph converts all-day entries under Prefer: outlook.timezone is not
 * documented, so an all-day entry may carry the calendar's own zone.
 */
export function renderZone(tz: string): string {
  return tz === 'UTC' ? 'UTC' : `${tz} time`;
}

function when(event: RenderEvent): string {
  if (event.isAllDay === true) {
    const start = event.start?.dateTime ?? '?';
    const end = event.end?.dateTime ?? '?';
    return `${start} (all-day, ends ${end}, exclusive)`;
  }
  return event.start?.dateTime ?? '?';
}

/** Compact one-line form: when · subject · location · attendee/organizer markers. */
export function renderEventLine(event: RenderEvent, tz: string): string {
  const bits = [`${when(event)} ${renderZone(tz)}`, event.subject ?? '(no subject)'];
  if (event.location?.displayName !== undefined) bits.push(`@ ${event.location.displayName}`);
  const markers: string[] = [];
  if (Array.isArray(event.attendees) && event.attendees.length > 0) {
    markers.push(`${event.attendees.length} attendee(s)`);
  }
  if (event.organizer?.emailAddress?.address !== undefined) {
    markers.push(`organizer ${event.organizer.emailAddress.address}`);
  }
  if (event.responseStatus?.response !== undefined) markers.push(`response ${event.responseStatus.response}`);
  if (event.sensitivity === 'private') markers.push('private');
  // "busy" is the norm; anything else changes whether the slot is really taken.
  if (event.showAs !== undefined && event.showAs !== 'busy') markers.push(`shows as ${event.showAs}`);
  if (event.isCancelled === true) markers.push('CANCELLED');
  if (markers.length > 0) bits.push(`[${markers.join(', ')}]`);
  return bits.join(' · ');
}

function detailFacts(event: RenderEvent): string[] {
  const lines: string[] = [];
  const start = event.start?.dateTime ?? '?';
  const end = event.end?.dateTime ?? '?';
  lines.push(event.isAllDay === true ? `When:  ${start} — ${end} (all-day, end exclusive)` : `When:  ${start} — ${end}`);
  if (event.location?.displayName !== undefined) lines.push(`Where: ${event.location.displayName}`);
  if (event.organizer?.emailAddress !== undefined) {
    const name = event.organizer.emailAddress.name;
    lines.push(`Organizer: ${name === undefined ? '' : `${name} `}<${event.organizer.emailAddress.address}>`);
  }
  if (Array.isArray(event.attendees)) {
    const addrs = event.attendees
      .map((a) => (a as { emailAddress?: { address?: string } }).emailAddress?.address)
      .filter((a): a is string => a !== undefined);
    lines.push(addrs.length === 0 ? 'Attendees: (none)' : `Attendees: ${addrs.join(', ')}`);
  }
  if (event.responseStatus?.response !== undefined) lines.push(`Response: ${event.responseStatus.response}`);
  if (event.isCancelled === true) lines.push('Status: CANCELLED');
  if (event.start?.timeZone !== undefined) lines.push(`Zone: ${event.start.timeZone}`);
  return lines;
}

/** Detail view for `calendar get`: every field a compact line drops. */
export function renderEventDetail(event: RenderEvent, tz: string): string {
  const head = `${event.subject ?? '(no subject)'} — times shown in ${renderZone(tz)}`;
  return [head, '', ...detailFacts(event)].join('\n');
}

/** Whole-list rendering; the empty case says so plainly. */
export function renderEventList(events: RenderEvent[], tz: string, emptyMessage: string): string {
  if (events.length === 0) return emptyMessage;
  return events.map((e) => renderEventLine(e, tz)).join('\n');
}
