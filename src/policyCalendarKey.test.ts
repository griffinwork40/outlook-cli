/**
 * validatePolicy — the `calendar` clause's validation surface: the key must be
 * an object, only allowAttendees/allowRespond/allowUsers are accepted (a typo such as
 * `allowResponds` must FAIL, not silently mean "respond refused"), both must
 * be booleans, and an absent `calendar` key is valid (the clause then defaults
 * both flags to false whenever a policy file is in force).
 */

import { describe, expect, it } from 'vitest';
import { validatePolicy } from './policy.js';

const base = { allowCommands: ['calendar'] };

describe('validatePolicy — calendar key', () => {
  it('accepts a valid calendar clause', () => {
    expect(validatePolicy({ ...base, calendar: { allowAttendees: true, allowRespond: false } })).toBeUndefined();
    expect(validatePolicy({ ...base, calendar: {} })).toBeUndefined();
  });

  it('accepts a policy with no calendar key at all', () => {
    expect(validatePolicy(base)).toBeUndefined();
  });

  it('rejects a non-object calendar clause', () => {
    expect(validatePolicy({ ...base, calendar: true })).toBe('"calendar" must be an object');
    expect(validatePolicy({ ...base, calendar: ['allowAttendees'] })).toBe('"calendar" must be an object');
  });

  it('rejects an unknown calendar sub-key instead of ignoring it', () => {
    expect(validatePolicy({ ...base, calendar: { allowResponds: true } })).toBe('unknown key "calendar.allowResponds"');
    expect(validatePolicy({ ...base, calendar: { allowDelete: false } })).toBe('unknown key "calendar.allowDelete"');
  });

  it('rejects non-boolean values', () => {
    expect(validatePolicy({ ...base, calendar: { allowAttendees: 'yes' } })).toBe('"calendar.allowAttendees" must be a boolean');
    expect(validatePolicy({ ...base, calendar: { allowRespond: 1 } })).toBe('"calendar.allowRespond" must be a boolean');
  });

  it('allowUsers must be a list of non-empty strings (an empty list is valid)', () => {
    const msg = '"calendar.allowUsers" must be an array of mailbox addresses or ids (it may be empty)';
    expect(validatePolicy({ ...base, calendar: { allowUsers: [] } })).toBeUndefined();
    expect(validatePolicy({ ...base, calendar: { allowUsers: ['owner@example.com'] } })).toBeUndefined();
    expect(validatePolicy({ ...base, calendar: { allowUsers: 'owner@example.com' } })).toBe(msg);
    expect(validatePolicy({ ...base, calendar: { allowUsers: [42] } })).toBe(msg);
    expect(validatePolicy({ ...base, calendar: { allowUsers: ['owner@example.com', ' '] } })).toBe(msg);
    expect(validatePolicy({ ...base, calendar: { allowUsers: true } })).toBe(msg);
  });

  it('a null calendar clause is rejected, not read as "no clause"', () => {
    expect(validatePolicy({ ...base, calendar: null })).toBe('"calendar" must be an object');
  });

  it('accepts $-prefixed commentary keys', () => {
    expect(validatePolicy({ ...base, calendar: { $comment: 'attendees off' } })).toBeUndefined();
  });

  it('a $-prefixed unknown TOP-level key still passes but a bare typo does not', () => {
    expect(validatePolicy({ ...base, calendars: {} })).toBe('unknown key "calendars"');
    expect(validatePolicy({ ...base, $comment: 'x' })).toBeUndefined();
  });
});
