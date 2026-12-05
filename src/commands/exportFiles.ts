/**
 * Local-filesystem primitives for `attachments export`: the abort type, the
 * "any local fs error aborts the run" wrapper, torn-tail repair for the
 * append-only files, no-clobber placement, content comparison for adopting a
 * file a killed run already placed, and Mark-of-the-Web on Windows.
 */

import { createReadStream } from 'node:fs';
import { link, lstat, readFile, rename, stat, truncate, unlink, writeFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { errorText } from './exportFolders.js';

/** Thrown inside the engine to stop the run; the handler turns it into a summary + exit code. */
export class AbortRun extends Error {
  constructor(readonly reason: string, readonly exitCode: number) {
    super(reason);
  }
}

function code(error: unknown): string | undefined {
  return (error as NodeJS.ErrnoException | undefined)?.code;
}

/**
 * Run a local filesystem step. Any failure (disk full, permission, a path
 * that turned into a directory) would repeat for every later attachment, so
 * it stops the run at once instead of being counted as an attachment failure.
 */
export async function local<T>(what: string, fn: () => Promise<T>): Promise<T> {
  try {
    return await fn();
  } catch (error) {
    if (error instanceof AbortRun) throw error;
    throw localAbort(what, error);
  }
}

export function localAbort(what: string, error: unknown): AbortRun {
  return new AbortRun(`local write failed (${what}): ${errorText(error)}`, 1);
}

async function readOrEmpty(path: string): Promise<Buffer> {
  try {
    return await readFile(path);
  } catch (error) {
    if (code(error) === 'ENOENT') return Buffer.alloc(0);
    throw error;
  }
}

/**
 * A killed append can leave a last line with no terminator; the next append
 * would land on that fragment. Cut the file back to its last complete line,
 * so the fragment is dropped rather than misread as a record.
 */
export async function repairLines(path: string): Promise<void> {
  const buf = await readOrEmpty(path);
  if (buf.length === 0 || buf[buf.length - 1] === 0x0a) return;
  await truncate(path, buf.lastIndexOf(0x0a) + 1);
}

/**
 * Same for the CSV manifest, whose records end in CRLF (or LF, if another
 * tool re-saved it) and whose quoted cells may themselves contain line
 * breaks: cut back to the last line break that lies outside quotes, so an
 * unterminated quote cannot swallow later rows. Only the unterminated tail
 * after the last complete record is ever removed. `cut` performs the
 * truncate (the manifest routes it through its locked-file wait). Returns
 * the (repaired) text.
 */
export async function repairCsv(
  path: string,
  cut: (path: string, length: number) => Promise<void> = truncate,
): Promise<string> {
  const buf = await readOrEmpty(path);
  let quoted = false;
  let end = 0;
  for (let i = 0; i < buf.length; i++) {
    const b = buf[i];
    if (b === 0x22) quoted = !quoted;
    else if (b === 0x0a && !quoted) end = i + 1;
  }
  if (end !== buf.length) await cut(path, end);
  return buf.subarray(0, end).toString('utf8');
}

/**
 * Place `temp` at `dest` without ever replacing an existing file: a hard link
 * fails with EEXIST if `dest` exists (rename would silently replace it).
 * Where hard links are unsupported, a same-directory rename after an
 * existence check does the job: a rename is atomic, so a kill or a full disk
 * never leaves a partial file at `dest` (a copy could), and the run lock keeps
 * other runs out of the window between the check and the rename. Returns
 * false when `dest` already exists; the temp file is then left for the caller.
 */
export async function placeNoClobber(temp: string, dest: string): Promise<boolean> {
  try {
    await link(temp, dest);
  } catch (error) {
    if (code(error) === 'EEXIST') return false;
    if (!['EPERM', 'ENOTSUP', 'EOPNOTSUPP', 'ENOSYS', 'EXDEV', 'EMLINK', 'EINVAL', 'EISDIR'].includes(code(error) ?? '')) {
      throw error;
    }
    const taken = await lstat(dest).then(() => true, (e: unknown) => {
      if (code(e) === 'ENOENT') return false;
      throw e;
    });
    if (taken) return false;
    await rename(temp, dest);
    return true;
  }
  // Best effort: the file is placed; a temp an antivirus scanner still holds
  // is swept by the next run.
  await unlink(temp).catch(() => undefined);
  return true;
}

export async function sha256File(path: string): Promise<string> {
  const hash = createHash('sha256');
  for await (const chunk of createReadStream(path)) hash.update(chunk as Buffer);
  return hash.digest('hex');
}

/** Is there a file at `path`, and is it byte-identical to what was just downloaded? */
export async function compareExisting(
  path: string,
  fresh: { bytes: number; sha256: string },
): Promise<'absent' | 'same' | 'different'> {
  let size: number;
  try {
    const st = await stat(path);
    if (!st.isFile()) return 'different';
    size = st.size;
  } catch (error) {
    if (code(error) === 'ENOENT') return 'absent';
    throw error;
  }
  if (size !== fresh.bytes) return 'different';
  return (await sha256File(path)) === fresh.sha256 ? 'same' : 'different';
}

export const ZONE_IDENTIFIER = '[ZoneTransfer]\r\nZoneId=3\r\n';

/**
 * Mark-of-the-Web: on Windows, tag a saved file as downloaded from the
 * Internet (zone 3) so SmartScreen / Office Protected View treat it as such.
 * Best effort — non-NTFS volumes have no alternate data streams.
 */
export async function markOfTheWeb(path: string, platform: string = process.platform): Promise<boolean> {
  if (platform !== 'win32') return false;
  try {
    await writeFile(`${path}:Zone.Identifier`, ZONE_IDENTIFIER);
    return true;
  } catch {
    return false;
  }
}
