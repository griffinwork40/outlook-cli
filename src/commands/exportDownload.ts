/**
 * Streamed `$value` download for `attachments export`.
 *
 * `GET /me/messages/{id}/attachments/{attachmentId}/$value` returns the raw
 * bytes of one attachment (a file's content, or the MIME/iCal/vCard rendering
 * of an item attachment) — unlike the collection GET, which base64-embeds
 * every attachment of the message. The body is piped to a temp file in the
 * destination directory while SHA-256 is computed, so a 150 MB attachment is
 * never held in memory, then placed (no-clobber) by the caller.
 *
 * Temp files of a killed run are swept on the next run; the run lock
 * (exportLock.ts) guarantees no other live run owns them.
 */

import { createHash, randomBytes } from 'node:crypto';
import { open, readdir, unlink, type FileHandle } from 'node:fs/promises';
import { join } from 'node:path';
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

/** The local side of a download failed (temp file create/write/close): the run must stop. */
export class LocalWriteError extends Error {
  constructor(readonly cause: unknown) {
    super(cause instanceof Error ? cause.message : String(cause));
  }
}

export interface StreamResult {
  bytes: number;
  sha256: string;
  /** First bytes of the body, for sniffing an item attachment's format. */
  head: Buffer;
}

const HEAD_BYTES = 64;

/**
 * Stream `res` to `dest` (created exclusively), returning bytes, hex SHA-256
 * and the first bytes. A failure reading the body (network, Graph) is thrown
 * as-is; a failure on the local side is thrown as LocalWriteError. Either
 * way the temp file is removed.
 */
export async function streamToFile(res: Response, dest: string): Promise<StreamResult> {
  const hash = createHash('sha256');
  let bytes = 0;
  let head = Buffer.alloc(0);
  let fh: FileHandle | undefined;
  const reader = res.body?.getReader();
  try {
    fh = await localStep(() => open(dest, 'wx'));
    for (;;) {
      const { done, value } = reader ? await reader.read() : { done: true, value: undefined };
      if (done) break;
      const chunk = Buffer.from(value);
      hash.update(chunk);
      bytes += chunk.length;
      if (head.length < HEAD_BYTES) head = Buffer.concat([head, chunk]).subarray(0, HEAD_BYTES);
      const h = fh;
      await localStep(() => h.write(chunk));
    }
    const h = fh;
    fh = undefined;
    await localStep(() => h.close());
  } catch (error) {
    await reader?.cancel().catch(() => undefined);
    await fh?.close().catch(() => undefined);
    await unlink(dest).catch(() => undefined);
    throw error;
  }
  return { bytes, sha256: hash.digest('hex'), head };
}

async function localStep<T>(fn: () => Promise<T>): Promise<T> {
  try {
    return await fn();
  } catch (error) {
    throw new LocalWriteError(error);
  }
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
