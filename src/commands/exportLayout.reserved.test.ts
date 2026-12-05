/**
 * Shortening a name must not produce a Windows device name: the sanitizer's
 * truncate-and-trim and NameAllocator's cutStem both re-check (review fix).
 */

import { basename, join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { isReservedName, sanitizeFilename } from '../safeFilename.js';
import { MAX_NAME_BYTES, MAX_PATH, NameAllocator, safeBaseName } from './exportLayout.js';

const PAD = ' '.repeat(200);
const pdf = `AUX${PAD}x.pdf`;
const bare = `AUX${PAD}x`;
const firstTwo = (alloc: NameAllocator, name: string) => {
  const it = alloc.candidates(name);
  return [it.next().value as string, it.next().value as string];
};

/** The 180-unit cap is the sanitizer's; a first candidate of sanitized input keeps it. */
function expectSafe(full: string, dir: string, componentCap: boolean): void {
  const name = basename(full);
  expect(isReservedName(name)).toBe(false);
  if (componentCap) expect(name.length).toBeLessThanOrEqual(180);
  expect(Buffer.byteLength(name, 'utf8')).toBeLessThanOrEqual(MAX_NAME_BYTES);
  expect(full.length).toBeLessThanOrEqual(MAX_PATH);
  expect(full.startsWith(dir)).toBe(true);
}

describe('reserved device names after shortening', () => {
  it('isReservedName tests the part before the first dot, case-insensitively', () => {
    for (const n of ['AUX', 'aux.pdf', 'Com1.tar.gz', 'lpt9', 'con.txt']) expect(isReservedName(n)).toBe(true);
    for (const n of ['_AUX', 'auxiliary.pdf', 'COM10', 'report.pdf', 'x.aux']) expect(isReservedName(n)).toBe(false);
  });

  it('the sanitizer never returns a device name after truncate-and-trim', () => {
    expect(sanitizeFilename(bare, 'f')).toBe('_AUX');
    for (const raw of [pdf, bare, `con${PAD}y`, `Lpt3${PAD}z.txt`]) {
      const out = sanitizeFilename(raw, 'f');
      expect(isReservedName(out)).toBe(false);
      expect(out.length).toBeLessThanOrEqual(180);
    }
  });

  it.each([
    ['/x', pdf],
    ['/x', bare],
    [`/${'d'.repeat(200)}`, pdf],
    [`/${'d'.repeat(200)}`, bare],
  ])('candidates() in %s never yields a device name, with or without suffix', (dir, raw) => {
    const alloc = new NameAllocator(dir);
    for (const [name, capped] of [[raw, false], [safeBaseName(raw, 'f'), true]] as const) {
      const [first, second] = firstTwo(alloc, name);
      expectSafe(first as string, dir, capped);
      expectSafe(second as string, dir, false);
    }
  });

  it('the worked example: a long directory cuts AUX + spaces + x.pdf to _AUX.pdf, not AUX.pdf', () => {
    const dir = `/${'d'.repeat(200)}`;
    const [first, second] = firstTwo(new NameAllocator(dir), safeBaseName(pdf, 'f'));
    expect(basename(first as string)).toBe('_AUX.pdf');
    expect(basename(second as string)).toBe('AUX (2).pdf'); // stem `AUX (2)` is not a device name
    expect(basename(firstTwo(new NameAllocator(dir), bare)[0] as string)).toBe('_AUX');
  });

  it('a long ordinary name is shortened exactly as before', () => {
    const long = `${'r'.repeat(300)}.pdf`;
    const safe = sanitizeFilename(long, 'f');
    expect(safe).toBe(`${'r'.repeat(176)}.pdf`);
    const dir = `/${'d'.repeat(150)}`;
    const [first, second] = firstTwo(new NameAllocator(dir), safe);
    expect(first).toBe(join(dir, `${'r'.repeat(MAX_PATH - dir.length - 1 - 4)}.pdf`));
    expect(second).toBe(join(dir, `${'r'.repeat(MAX_PATH - dir.length - 1 - 8)} (2).pdf`));
  });
});
