/**
 * Streamed `$value` download for `attachments export`.
 *
 * `GET /me/messages/{id}/attachments/{attachmentId}/$value` returns the raw
 * bytes of one attachment (a file's content, or the MIME/iCal/vCard rendering
 * of an item attachment) — unlike the collection GET, which base64-embeds
 * every attachment of the message. The body is piped to a temp file in the
 * destination directory while SHA-256 is computed, so a 150 MB attachment is
 * never held in memory, then renamed into place by the caller.
 */

import { createHash, randomBytes } from 'node:crypto';
import { createWriteStream } from 'node:fs';
import { readdir, unlink } from 'node:fs/promises';
import { join } from 'node:path';
import { Readable, Transform } from 'node:stream';
import { pipeline } from 'node:stream/promises';
import type { ReadableStream as WebReadableStream } from 'node:stream/web';
import type { GraphClient } from '../client.js';

/** Whole-exchange timeout for one attachment: generous, since 150 MB is allowed. */
export const DOWNLOAD_TIMEOUT_MS = 30 * 60_000;

const TEMP_RE = /^\.export-[0-9a-f]+\.part$/;

export function valuePath(messageId: string, attachmentId: string): string {
  return `/me/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}/$value`;
}

export async function openValue(
  client: GraphClient,
  messageId: string,
  attachmentId: string,
): Promise<Response> {
  const spec = client.buildSpec('GET', valuePath(messageId, attachmentId));
  return client.raw({ ...spec, timeoutMs: DOWNLOAD_TIMEOUT_MS });
}

export function tempName(): string {
  return `.export-${randomBytes(6).toString('hex')}.part`;
}

/** Stream `res` to `dest` (created exclusively), returning bytes and hex SHA-256. */
export async function streamToFile(res: Response, dest: string): Promise<{ bytes: number; sha256: string }> {
  const hash = createHash('sha256');
  let bytes = 0;
  const tap = new Transform({
    transform(chunk: Buffer, _enc, cb) {
      hash.update(chunk);
      bytes += chunk.length;
      cb(null, chunk);
    },
  });
  const source = res.body
    ? Readable.fromWeb(res.body as unknown as WebReadableStream<Uint8Array>)
    : Readable.from([]);
  try {
    await pipeline(source, tap, createWriteStream(dest, { flags: 'wx' }));
  } catch (error) {
    await unlink(dest).catch(() => undefined);
    throw error;
  }
  return { bytes, sha256: hash.digest('hex') };
}

/** Remove temp files a killed run left in a message directory. */
export async function removeLeftoverTemps(dirAbs: string): Promise<void> {
  let names: string[];
  try {
    names = await readdir(dirAbs);
  } catch {
    return;
  }
  for (const name of names) {
    if (TEMP_RE.test(name)) await unlink(join(dirAbs, name)).catch(() => undefined);
  }
}
