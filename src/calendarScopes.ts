/**
 * Scope lists for `outlook calendar` and the pre-flight grant check.
 *
 * Calendar WRITE scopes are deliberately NOT in DEFAULT_SCOPES — they are
 * opt-in at sign-in (`auth login --add-scopes`). The lists below are ordered
 * with the scope the user should add FIRST, because assertGrantIncludes names
 * anyOf[0] in its fix message. (The tasks agent's MissingScopeError builds its
 * fix text from the whole anyOf list, so the full fix is always in the
 * message regardless of order.)
 *
 * The actual grant check lives in grantCheck.ts (shared with the tasks
 * command); this file only holds the lists and a local shim that no-ops until
 * that module exists, so the calendar command is never half-wired.
 */

import { assertGrantIncludes } from './grantCheck.js';

/** Read scopes, any one of which is enough. `--user` only works via .Shared. */
export function calendarReadScopes(user: boolean): readonly string[] {
  return user
    ? ['Calendars.Read.Shared', 'Calendars.ReadWrite.Shared']
    : ['Calendars.Read', 'Calendars.ReadWrite'];
}

/**
 * Write scopes. `--user` writes can ONLY go through Calendars.ReadWrite.Shared
 * (delegate edit rights on a shared calendar); own-mailbox writes need
 * Calendars.ReadWrite. Calendars.ReadWrite.Shared is NOT accepted without
 * `--user`: it grants no access to /me, so accepting it would let a
 * known-inadequate grant through the local check.
 */
export function calendarWriteScopes(user: boolean): readonly string[] {
  return user ? ['Calendars.ReadWrite.Shared'] : ['Calendars.ReadWrite'];
}

export { assertGrantIncludes };