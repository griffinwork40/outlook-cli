/**
 * Where `attachments export` puts each file:
 *
 *   <out>/<YYYY>/<YYYY-MM-DD>_L<key>/<sanitized original name>
 *   <out>/undated/L<key>/<name>                    (no receivedDateTime)
 *
 * `<key>` is the first 10 hex chars of sha256(message id): stable across runs
 * (ids are requested as ImmutableId) and short enough to leave path budget
 * for the name. Every full path is kept at or under MAX_PATH characters, and
 * every file name at or under MAX_NAME_BYTES bytes of UTF-8, by shortening
 * the stem and keeping the extension — Windows is the production target, so
 * all joins go through node:path.
 */

import { createHash } from 'node:crypto';
import { basename, isAbsolute, join, relative, resolve, sep } from 'node:path';
import { isReservedName, sanitizeFilename } from '../safeFilename.js';
import type { Attachment } from '../types.js';

export const MAX_PATH = 240;
/** macOS (APFS/HFS+) and Linux (ext4 and most others) cap one name at 255 bytes of UTF-8. */
export const MAX_NAME_BYTES = 255;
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

/**
 * Extension for an item attachment's `$value`. Graph renders a message as
 * MIME, an event as iCalendar and a contact as vCard, but does not promise a
 * Content-Type, so the body is sniffed first, then the Content-Type, and an
 * item attachment that matches neither is taken to be a message (`.eml`).
 */
export function itemExtension(head: Uint8Array, contentType: string | null | undefined): string {
  const start = Buffer.from(head).toString('utf8').replace(/^\uFEFF/, '').trimStart().toUpperCase();
  if (start.startsWith('BEGIN:VCARD')) return '.vcf';
  if (start.startsWith('BEGIN:VCALENDAR')) return '.ics';
  const type = (contentType ?? '').split(';')[0]?.trim().toLowerCase() ?? '';
  if (type === 'message/rfc822') return '.eml';
  if (type === 'text/calendar') return '.ics';
  if (type === 'text/vcard' || type === 'text/x-vcard') return '.vcf';
  return '.eml';
}

const IMAGE_EXTENSIONS = new Set([
  '.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tif', '.tiff', '.webp', '.svg', '.ico', '.emf', '.wmf', '.heic',
]);

export function isImage(a: Attachment): boolean {
  const type = (a.contentType ?? '').trim().toLowerCase();
  if (type.startsWith('image/')) return true;
  return IMAGE_EXTENSIONS.has(splitName(a.name ?? '').ext.toLowerCase());
}

const utf8 = (s: string) => Buffer.byteLength(s, 'utf8');

/**
 * At most `max` UTF-16 units and `maxBytes` UTF-8 bytes of `stem`, cut on a
 * code point boundary (never half a surrogate pair or a multi-byte sequence).
 */
function cutStem(stem: string, max: number, maxBytes: number): string {
  let out = '';
  let bytes = 0;
  for (const cp of stem) {
    const b = utf8(cp);
    if (out.length + cp.length > max || bytes + b > maxBytes) break;
    out += cp;
    bytes += b;
  }
  out = out.replace(/[. ]+$/, '');
  return out === '' ? '_' : out;
}

/**
 * Proposes distinct names inside one message directory: `name`, `name (2)`,
 * ... Case-insensitive, because macOS and Windows treat `A.txt` and `a.txt`
 * as one file. Whether a candidate is free on disk is decided by the caller
 * at placement time (no-clobber link/copy), never by a check-then-write.
 */
export class NameAllocator {
  private readonly claimed = new Set<string>();

  constructor(private readonly dirAbs: string) {}

  *candidates(name: string): Generator<string> {
    const { stem, ext } = splitName(name);
    for (let n = 1; n < 10_000; n++) {
      const suffix = n === 1 ? '' : ` (${n})`;
      const room = MAX_PATH - (this.dirAbs.length + sep.length) - ext.length - suffix.length;
      if (room < MIN_STEM) {
        throw new Error(`destination directory too long to fit a file name within ${MAX_PATH} characters`);
      }
      // The name itself must also fit the per-name byte limit of POSIX hosts:
      // 180 CJK characters are ~540 bytes and would fail with ENAMETOOLONG.
      const byteRoom = MAX_NAME_BYTES - utf8(suffix) - utf8(ext);
      const fits = stem.length <= room && utf8(stem) <= byteRoom;
      let base = fits ? stem : cutStem(stem, room, byteRoom);
      // Cutting and trimming can expose a device name (`AUX` + spaces + `x.pdf`
      // -> `AUX.pdf`): prefix `_`, cutting one unit and byte less to make room.
      if (isReservedName(`${base}${suffix}${ext}`)) base = `_${cutStem(stem, room - 1, byteRoom - 1)}`;
      const full = this.contained(`${base}${suffix}${ext}`);
      if (!this.claimed.has(full.toLowerCase())) yield full;
    }
    throw new Error(`no free file name for "${name}"`);
  }

  claim(full: string): void {
    this.claimed.add(full.toLowerCase());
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
