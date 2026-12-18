/**
 * Turn an attacker-controlled filename into one that is safe to create on
 * ANY host filesystem — specifically including Windows, whose rules are
 * stricter than POSIX in ways that are easy to miss on a mac.
 *
 * The name on a Graph attachment is remote data chosen by whoever sent the
 * mail. `basename()` alone defeats `../` traversal, but leaves a family of
 * Windows-only hazards intact:
 *
 *   `report:secret`  -> NTFS alternate data stream; the bytes after the colon
 *                       vanish from an ordinary directory listing.
 *   `CON`, `NUL`,    -> reserved DOS device names. Opening one addresses the
 *   `AUX`, `COM1`       DEVICE, not a file; the write can hang or be discarded.
 *   `invoice.pdf.`   -> trailing dot/space is silently stripped by Win32, so
 *   `invoice.pdf `      two distinct attachments collapse onto one path.
 *   `<`, `>`, `|`,   -> outright illegal in a Win32 filename.
 *   `"`, `*`, `?`
 *   U+202E etc.   -> bidi overrides that make `x\u202Efdp.exe` display as
 *                       `xexe.pdf`; stripped.
 *
 * Applied unconditionally rather than behind a `process.platform` check: a
 * name that is dangerous on Windows is merely ugly on POSIX, and downloads
 * synced or copied between machines should not change meaning en route.
 */

/** Illegal on Win32, plus the ADS colon. Control chars 0x00-0x1f too. */
// eslint-disable-next-line no-control-regex
const ILLEGAL_CHARS_RE = /[<>:"|?*\u0000-\u001f]/g;

/**
 * Unicode bidi controls (embeddings/overrides, isolates, LRM/RLM). Removed,
 * not replaced: `invoice\u202Efdp.exe` renders as `invoiceexe.pdf` in
 * Explorer, disguising an executable as a document.
 */
const BIDI_CONTROLS_RE = /[\u202A-\u202E\u2066-\u2069\u200E\u200F]/g;

/**
 * DOS device names, with or without an extension (`CON`, `CON.txt`). Win32
 * also treats the superscript-digit ports and the console aliases as devices.
 */
const RESERVED_NAMES = new Set([
  'con',
  'prn',
  'aux',
  'nul',
  ...Array.from({ length: 9 }, (_, i) => `com${i + 1}`),
  ...Array.from({ length: 9 }, (_, i) => `lpt${i + 1}`),
  ...['\u00b9', '\u00b2', '\u00b3'].flatMap((d) => [`com${d}`, `lpt${d}`]),
  'conin$',
  'conout$',
]);

/** Win32 MAX_PATH leaves little room; keep a component well under it. */
const MAX_COMPONENT_LENGTH = 180;

function stem(name: string): string {
  const dot = name.indexOf('.');
  return dot === -1 ? name : name.slice(0, dot);
}

/**
 * True when the part before the first dot, less trailing spaces and dots (which
 * Win32 strips), is a DOS device name (`AUX`, `aux.pdf`, `AUX .pdf`, `Com1.tar.gz`).
 */
export function isReservedName(name: string): boolean {
  return RESERVED_NAMES.has(stem(name).replace(/[. ]+$/, '').toLowerCase());
}

/**
 * @param name     the raw, untrusted filename (already basename'd by caller)
 * @param fallback used when sanitizing leaves nothing usable
 */
export function sanitizeFilename(name: string, fallback: string): string {
  let out = name.replace(BIDI_CONTROLS_RE, '').replace(ILLEGAL_CHARS_RE, '_');

  // Win32 strips these silently, which would let `a.pdf` and `a.pdf.` collide.
  out = out.replace(/[. ]+$/, '');
  out = out.trim();

  if (out === '' || out === '.' || out === '..') return fallback;

  // Prefix rather than replace, so the original name stays legible.
  if (isReservedName(out)) {
    out = `_${out}`;
  }

  if (out.length > MAX_COMPONENT_LENGTH) {
    // Preserve the extension — it is what makes the file openable.
    const lastDot = out.lastIndexOf('.');
    const ext = lastDot > 0 ? out.slice(lastDot, lastDot + 16) : '';
    out = out.slice(0, MAX_COMPONENT_LENGTH - ext.length) + ext;
  }

  // Re-check: truncation can re-expose a trailing dot or space.
  out = out.replace(/[. ]+$/, '');
  if (out === '') return fallback;
  // ...and truncation or the trim can expose a device name: `AUX` + 200 spaces
  // + `x` -> `AUX`, and `AUX` + 200 spaces + `x.pdf` -> `AUX` + 173 spaces +
  // `.pdf`, which is already the full 180 units. Cut one unit before the
  // extension so the prefix keeps the cap; a `_`-led stem is never reserved.
  if (!isReservedName(out)) return out;
  if (out.length >= MAX_COMPONENT_LENGTH) {
    const lastDot = out.lastIndexOf('.');
    const ext = lastDot > 0 ? out.slice(lastDot) : '';
    const head = out.slice(0, MAX_COMPONENT_LENGTH - 1 - ext.length).replace(/[\uD800-\uDBFF]$/, '');
    out = head + ext;
  }
  return `_${out}`.replace(/[. ]+$/, '');
}
