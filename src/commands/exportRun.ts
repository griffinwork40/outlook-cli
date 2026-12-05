/**
 * The per-message / per-attachment engine behind `attachments export`.
 * Folder walking lives in exportFolders.ts, paths in exportLayout.ts, the
 * manifest in exportCsv.ts, resume state in exportState.ts. This file only
 * decides, for each attachment, what happens and what gets recorded.
 */

import { mkdir, rename, unlink } from 'node:fs/promises';
import { join, relative } from 'node:path';
import type { CommandContext } from '../command.js';
import { pageItems } from '../paginate.js';
import type { Attachment, Message } from '../types.js';
import type { AttachmentKind, Manifest, ManifestRow } from './exportCsv.js';
import { errorText, isAuthError, type FolderNode } from './exportFolders.js';
import { openValue, removeLeftoverTemps, streamToFile, tempName } from './exportDownload.js';
import { isImage, itemExtension, messageDirRel, messageKey, NameAllocator, safeBaseName } from './exportLayout.js';
import type { ExportState } from './exportState.js';

export interface ExportOptions {
  outDir: string;
  includeInline: boolean;
  maxMessages?: number;
  maxConsecutiveFailures: number;
  filter: string;
}

export interface ExportCounts {
  foldersWalked: number;
  foldersFailed: { path: string; error: string }[];
  messagesSeen: number;
  messagesAlreadyDone: number;
  messagesProcessed: number;
  saved: number;
  alreadySaved: number;
  skippedInline: number;
  skippedLink: number;
  failed: number;
  bytesSaved: number;
}

/** Thrown inside the engine to stop the run; the handler turns it into a summary + exit code. */
export class AbortRun extends Error {
  constructor(readonly reason: string, readonly exitCode: number) {
    super(reason);
  }
}

export const MESSAGE_SELECT = 'id,subject,from,receivedDateTime,internetMessageId';
export const ATTACHMENT_SELECT = 'id,name,contentType,size,isInline';
const PROGRESS_EVERY = 50;

export function newCounts(): ExportCounts {
  return {
    foldersWalked: 0, foldersFailed: [], messagesSeen: 0, messagesAlreadyDone: 0, messagesProcessed: 0,
    saved: 0, alreadySaved: 0, skippedInline: 0, skippedLink: 0, failed: 0, bytesSaved: 0,
  };
}

function odataType(a: Attachment): string {
  return (a['@odata.type'] ?? '').replace(/^#/, '').replace(/^microsoft\.graph\./, '');
}

export class Exporter {
  private consecutiveFailures = 0;
  readonly counts = newCounts();

  constructor(
    private readonly ctx: CommandContext,
    private readonly opts: ExportOptions,
    private readonly manifest: Manifest,
    private readonly state: ExportState,
  ) {}

  /** True once --max-messages is reached. */
  get capped(): boolean {
    return this.opts.maxMessages !== undefined && this.counts.messagesProcessed >= this.opts.maxMessages;
  }

  async exportFolder(folder: FolderNode): Promise<void> {
    if (this.capped) return;
    this.counts.foldersWalked += 1;
    const url = `/me/mailFolders/${encodeURIComponent(folder.id)}/messages`;
    const query = { $filter: this.opts.filter, $select: MESSAGE_SELECT, $top: 100 };
    try {
      for await (const message of pageItems<Message>(this.ctx.client, url, query)) {
        try {
          await this.exportMessage(folder, message);
        } catch (error) {
          // Attachment-level failures are recorded inside exportMessage; what
          // escapes is local (manifest/state write) and would repeat for
          // every message, so stop rather than mislabel it a folder failure.
          if (error instanceof AbortRun) throw error;
          throw new AbortRun(`local write failed: ${errorText(error)}`, 1);
        }
        if (this.capped) return;
      }
    } catch (error) {
      if (error instanceof AbortRun) throw error;
      if (isAuthError(error)) throw new AbortRun(`authentication failed: ${errorText(error)}`, 3);
      this.counts.foldersFailed.push({ path: folder.path, error: errorText(error) });
    }
  }

  private async exportMessage(folder: FolderNode, message: Message): Promise<void> {
    const c = this.counts;
    c.messagesSeen += 1;
    if (c.messagesSeen % PROGRESS_EVERY === 0) {
      this.ctx.err(
        `export: ${c.messagesSeen} messages seen, ${c.saved} saved, ${c.failed} failed (${folder.path})`,
      );
    }
    if (this.state.isDone(message.id)) {
      c.messagesAlreadyDone += 1;
      return;
    }
    c.messagesProcessed += 1;

    const base: ManifestRow = {
      folder: folder.path,
      message_id: message.id,
      message_key: messageKey(message.id),
      internet_message_id: message.internetMessageId,
      received: message.receivedDateTime,
      from: message.from?.emailAddress?.address ?? message.from?.emailAddress?.name,
      subject: message.subject,
    };

    let attachments: Attachment[];
    try {
      attachments = [];
      const url = `/me/messages/${encodeURIComponent(message.id)}/attachments`;
      for await (const a of pageItems<Attachment>(this.ctx.client, url, { $select: ATTACHMENT_SELECT })) {
        attachments.push(a);
      }
    } catch (error) {
      await this.fail(base, error);
      return;
    }

    const dirRel = messageDirRel(message.id, message.receivedDateTime);
    const dirAbs = join(this.opts.outDir, dirRel);
    const allocator = new NameAllocator(dirAbs);
    let prepared = false;
    let allOk = true;

    for (const [index, a] of attachments.entries()) {
      const row: ManifestRow = {
        ...base,
        attachment_id: a.id,
        name: a.name,
        content_type: a.contentType,
        size: a.size,
      };
      if (this.state.savedFor(message.id, a.id) !== undefined) {
        if (this.state.savedFor(message.id, a.id)?.st === undefined) c.alreadySaved += 1;
        continue;
      }
      const type = odataType(a);
      if (type === 'referenceAttachment') {
        await this.skip(message.id, a.id, { ...row, kind: 'link', status: 'skipped-link' });
        continue;
      }
      const inlineImage = type === 'fileAttachment' && a.isInline === true && isImage(a);
      if (inlineImage && !this.opts.includeInline) {
        await this.skip(message.id, a.id, { ...row, kind: 'inline-image', status: 'skipped-inline' });
        continue;
      }
      if (type !== 'fileAttachment' && type !== 'itemAttachment') {
        await this.fail(
          { ...row, kind: 'file' },
          new Error(`unsupported attachment type "${a['@odata.type'] ?? '(none)'}"`),
        );
        allOk = false;
        continue;
      }
      const kind: AttachmentKind = type === 'itemAttachment' ? 'attached-item' : inlineImage ? 'inline-image' : 'file';
      try {
        if (!prepared) {
          await mkdir(dirAbs, { recursive: true });
          await removeLeftoverTemps(dirAbs);
          prepared = true;
        }
        await this.download(message.id, a, index, kind, row, dirAbs, allocator);
      } catch (error) {
        await this.fail({ ...row, kind }, error);
        allOk = false;
      }
    }

    if (allOk) await this.state.markDone(message.id);
  }

  private async download(
    messageId: string,
    a: Attachment,
    index: number,
    kind: AttachmentKind,
    row: ManifestRow,
    dirAbs: string,
    allocator: NameAllocator,
  ): Promise<void> {
    const res = await openValue(this.ctx.client, messageId, a.id);
    let name = safeBaseName(a.name, `attachment-${index + 1}`);
    // A hostile name shaped like our temp files would be swept on the next run.
    if (/^\.export-.*\.part$/i.test(name)) name = `_${name}`;
    if (kind === 'attached-item') {
      const ext = itemExtension(res.headers.get('content-type'));
      if (!name.toLowerCase().endsWith(ext)) name = `${name}${ext}`;
    }
    const temp = join(dirAbs, tempName());
    let result: { bytes: number; sha256: string };
    try {
      result = await streamToFile(res, temp);
    } catch (error) {
      await res.body?.cancel().catch(() => undefined);
      throw error;
    }
    let finalPath: string;
    try {
      finalPath = await allocator.allocate(name);
      await rename(temp, finalPath);
    } catch (error) {
      await unlink(temp).catch(() => undefined);
      throw error;
    }
    const rel = relative(this.opts.outDir, finalPath);
    await this.state.markSaved({ m: messageId, a: a.id, p: rel, s: result.bytes, h: result.sha256 });
    await this.manifest.append({
      ...row,
      kind,
      size: result.bytes,
      sha256: result.sha256,
      path: rel,
      status: 'saved',
    });
    this.counts.saved += 1;
    this.counts.bytesSaved += result.bytes;
    this.consecutiveFailures = 0;
  }

  private async skip(messageId: string, attachmentId: string, row: ManifestRow): Promise<void> {
    const st = row.status as 'skipped-inline' | 'skipped-link';
    await this.manifest.append(row);
    await this.state.markSaved({ m: messageId, a: attachmentId, p: '', s: 0, h: '', st });
    if (st === 'skipped-inline') this.counts.skippedInline += 1;
    else this.counts.skippedLink += 1;
  }

  /** Record one failed attachment (or failed attachment listing); abort on auth or a failure streak. */
  private async fail(row: ManifestRow, error: unknown): Promise<void> {
    if (isAuthError(error)) throw new AbortRun(`authentication failed: ${errorText(error)}`, 3);
    await this.manifest.append({ ...row, status: 'failed', error: errorText(error) });
    this.counts.failed += 1;
    this.consecutiveFailures += 1;
    if (this.consecutiveFailures >= this.opts.maxConsecutiveFailures) {
      throw new AbortRun(
        `${this.consecutiveFailures} attachments failed in a row (--max-consecutive-failures ${this.opts.maxConsecutiveFailures})`,
        1,
      );
    }
  }
}
