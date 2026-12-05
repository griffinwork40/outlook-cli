/**
 * Where `attachments export` puts each file:
 *
 *   <out>/<YYYY>/<YYYY-MM-DD>_L<key>/<sanitized original name>
 *   <out>/undated/L<key>/<name>                    (no receivedDateTime)
 *
 * `<key>` is the first 10 hex chars of sha256(message id): stable across runs
 * (ids are requested as ImmutableId) and short enough to leave path budget
 * for the name. Every full path is kept at or under MAX_PATH characters by
 * shortening the stem and keeping the extension — Windows is the production
 * target, so all joins go through node:path.
 */

import { createHash } from 'node:crypto';
import { access } from 'node:fs/promises';
import { basename, isAbsolute, join, relative, resolve, sep } from 'node:path';
import { sanitizeFilename } from '../safeFilename.js';
import type { Attachment } from '../types.js';

export const MAX_PATH = 240;
const MIN_STEM = 4;

export function messageKey(messageId: string): string {
  return createHash('sha256').update(messageId).digest('hex').slice(0, 10);
}

/** Message directory, relative to the export root. */
export function messageDirRel(messageId: string, received: string | null | undefined): string {
  const key = messageKey(messageId);
  const t = received ? Date.parse(received) : Number.NaN;
  if (Number.isNaN(t)) return join('undated', `L${key}`);
  const day = new Date(t).toISOString().slice(0, 10);
  return join(day.slice(0, 4), `${day}_L${key}`);
}

/** Basename then the cross-platform sanitizer (path traversal + Win32 hazards). */
export function safeBaseName(raw: string | null | undefined, fallback: string): string {
  const name = raw && raw.trim() ? raw : fallback;
  return sanitizeFilename(basename(name.replace(/\\/g, '/')), fallback);
}

export function splitName(name: string): { stem: string; ext: string } {
  const dot = name.lastIndexOf('.');
  // `dot > 0` keeps a dotfile whole; an absurd "extension" is treated as stem.
  if (dot <= 0 || name.length - dot > 16) return { stem: name, ext: '' };
  return { stem: name.slice(0, dot), ext: name.slice(dot) };
}

/** Extension for an item attachment's `$value`, from the response Content-Type. */
export function itemExtension(contentType: string | null | undefined): string {
  const type = (contentType ?? '').split(';')[0]?.trim().toLowerCase() ?? '';
  if (type === 'message/rfc822') return '.eml';
  if (type === 'text/calendar') return '.ics';
  if (type === 'text/vcard' || type === 'text/x-vcard') return '.vcf';
  return '.bin';
}

const IMAGE_EXTENSIONS = new Set([
  '.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tif', '.tiff', '.webp', '.svg', '.ico', '.emf', '.wmf', '.heic',
]);

export function isImage(a: Attachment): boolean {
  const type = (a.contentType ?? '').trim().toLowerCase();
  if (type.startsWith('image/')) return true;
  return IMAGE_EXTENSIONS.has(splitName(a.name ?? '').ext.toLowerCase());
}

async function exists(p: string): Promise<boolean> {
  try {
    await access(p);
    return true;
  } catch {
    return false;
  }
}

/** Drop a trailing lone high surrogate left by slicing. */
function cutStem(stem: string, max: number): string {
  let out = stem.slice(0, max);
  const last = out.charCodeAt(out.length - 1);
  if (last >= 0xd800 && last <= 0xdbff) out = out.slice(0, -1);
  out = out.replace(/[. ]+$/, '');
  return out === '' ? '_' : out;
}

/**
 * Hands out distinct, never-existing names inside one message directory.
 * Case-insensitive, because macOS and Windows treat `A.txt` and `a.txt` as
 * one file. A name that already exists on disk is never reused: the export
 * never overwrites.
 */
export class NameAllocator {
  private readonly claimed = new Set<string>();

  constructor(private readonly dirAbs: string) {}

  async allocate(name: string): Promise<string> {
    const { stem, ext } = splitName(name);
    for (let n = 1; n < 10_000; n++) {
      const suffix = n === 1 ? '' : ` (${n})`;
      const room = MAX_PATH - (this.dirAbs.length + sep.length) - ext.length - suffix.length;
      if (room < MIN_STEM) {
        throw new Error(`destination directory too long to fit a file name within ${MAX_PATH} characters`);
      }
      const candidate = `${stem.length > room ? cutStem(stem, room) : stem}${suffix}${ext}`;
      const full = this.contained(candidate);
      const key = full.toLowerCase();
      if (this.claimed.has(key) || (await exists(full))) continue;
      this.claimed.add(key);
      return full;
    }
    throw new Error(`no free file name for "${name}"`);
  }

  private contained(name: string): string {
    const full = resolve(this.dirAbs, name);
    const rel = relative(this.dirAbs, full);
    if (rel === '' || rel === '..' || rel.startsWith(`..${sep}`) || isAbsolute(rel) || rel.includes(sep)) {
      throw new Error(`refusing to write outside the message directory: "${name}"`);
    }
    return full;
  }
}
