/**
 * Resume state for `attachments export`, under `<out>/.export-state/`:
 *
 *   done-messages.txt        one message id per line — every attachment of
 *                            that message reached `saved` or a skipped status,
 *                            so a rerun skips it without any Graph call.
 *   saved-attachments.jsonl  one {m, a, p, s, h[, st]} record per attachment
 *                            that reached saved (or a skipped status), so a
 *                            message retried after a failure neither
 *                            downloads its saved siblings again nor writes
 *                            duplicate manifest rows for them.
 *
 * Both are append-only. A torn last line from a killed run is cut off on
 * load (repairLines) so the next append starts on a fresh line.
 *
 * Write order per attachment is manifest row first, then the state record.
 * A run killed between the two leaves a `saved` row with no record; load()
 * is given the manifest rows and adopts every `saved` row whose file still
 * exists (and every skipped row), so the rerun neither downloads it again
 * nor writes a second row.
 *
 * placements.jsonl (exportIntent.ts) records each placement before it
 * happens, so a kill between placing a file and recording it is resolved
 * without relying on a byte-identical re-download.
 */

import { access, appendFile, mkdir, readFile, truncate } from 'node:fs/promises';
import { isAbsolute, join, relative, resolve } from 'node:path';
import type { CsvRecord } from './exportCsvRead.js';
import { repairLines } from './exportFiles.js';

/** The manifest columns reconcile reads. */
export const RECONCILE_FIELDS = ['message_id', 'attachment_id', 'status', 'path', 'size', 'sha256'] as const;

export const STATE_DIR = '.export-state';

/** One finished attachment. `st` absent = saved (path/size/sha256 set). */
export interface SavedRecord {
  m: string;
  a: string;
  p: string;
  s: number;
  h: string;
  st?: 'skipped-inline' | 'skipped-link';
}

async function readLines(path: string): Promise<string[]> {
  try {
    return (await readFile(path, 'utf8')).split(/\r?\n/).filter((l) => l.trim() !== '');
  } catch {
    return [];
  }
}

export class ExportState {
  private readonly done = new Set<string>();
  private readonly saved = new Map<string, SavedRecord>();
  private readonly doneFile: string;
  private readonly savedFile: string;

  private constructor(readonly dir: string) {
    this.doneFile = join(dir, 'done-messages.txt');
    this.savedFile = join(dir, 'saved-attachments.jsonl');
  }

  private readonly paths = new Set<string>();
  /** Messages with any manifest row: an earlier run already tried them. */
  private readonly attempted = new Set<string>();
  /** Attachments with a `failed` manifest row from an earlier run. */
  private readonly failedKeys = new Set<string>();

  /** @param manifestRows the manifest's records, streamed one at a time (only RECONCILE_FIELDS are read). */
  static async load(
    outDir: string,
    manifestRows: AsyncIterable<CsvRecord> | Iterable<CsvRecord> = [],
  ): Promise<ExportState> {
    const state = new ExportState(join(outDir, STATE_DIR));
    await mkdir(state.dir, { recursive: true });
    await repairLines(state.doneFile);
    await repairLines(state.savedFile);
    for (const id of await readLines(state.doneFile)) state.done.add(id.trim());
    for (const line of await readLines(state.savedFile)) {
      try {
        const rec = JSON.parse(line) as SavedRecord;
        if (typeof rec.m === 'string' && typeof rec.a === 'string') state.remember(rec);
      } catch {
        // Unreadable record: that attachment simply is not recorded.
      }
    }
    await state.reconcile(outDir, manifestRows);
    return state;
  }

  /** Adopt manifest rows whose state record was lost to a kill between the two appends. */
  private async reconcile(outDir: string, rows: AsyncIterable<CsvRecord> | Iterable<CsvRecord>): Promise<void> {
    for await (const raw of rows) {
      const r: Partial<Record<(typeof RECONCILE_FIELDS)[number], string>> = {};
      for (const f of RECONCILE_FIELDS) if (raw[f] !== undefined) r[f] = unneutralize(raw[f]);
      const m = r.message_id ?? '';
      const a = r.attachment_id ?? '';
      if (m !== '') this.attempted.add(m);
      if (m !== '' && a !== '' && r.status === 'failed') this.failedKeys.add(key(m, a));
      if (m === '' || a === '' || this.saved.has(key(m, a))) continue;
      let rec: SavedRecord | undefined;
      if (r.status === 'skipped-inline' || r.status === 'skipped-link') {
        rec = { m, a, p: '', s: 0, h: '', st: r.status };
      } else if (r.status === 'saved' && r.path) {
        const abs = insideOut(outDir, r.path);
        const ok = abs !== undefined && (await access(abs).then(() => true, () => false));
        if (ok) rec = { m, a, p: r.path, s: Number(r.size) || 0, h: r.sha256 ?? '' };
      }
      if (rec) await this.markSaved(rec);
    }
  }

  private remember(rec: SavedRecord): void {
    this.saved.set(key(rec.m, rec.a), rec);
    if (rec.p) this.paths.add(rec.p.toLowerCase());
  }

  /** Is this relative path already the recorded file of some attachment? */
  isRecordedPath(rel: string): boolean {
    return this.paths.has(rel.toLowerCase());
  }

  /** Did an earlier run already work on this message (it has a manifest row)? */
  wasAttempted(messageId: string): boolean {
    return this.attempted.has(messageId);
  }

  /** Did an earlier run record this attachment as `failed` (so a failure now is a retry)? */
  failedBefore(messageId: string, attachmentId: string): boolean {
    return this.failedKeys.has(key(messageId, attachmentId));
  }

  isDone(messageId: string): boolean {
    return this.done.has(messageId);
  }

  savedFor(messageId: string, attachmentId: string): SavedRecord | undefined {
    return this.saved.get(key(messageId, attachmentId));
  }

  async markSaved(rec: SavedRecord): Promise<void> {
    this.remember(rec);
    await appendFile(this.savedFile, `${JSON.stringify(rec)}\n`);
  }

  /** Record a placement about to happen (see exportIntent.ts). */
  async markIntent(intent: object): Promise<void> {
    await appendFile(join(this.dir, 'placements.jsonl'), `${JSON.stringify(intent)}\n`);
  }

  /** The placement in flight is recorded: drop its intents (best effort; a leftover resolves harmlessly). */
  async clearIntents(): Promise<void> {
    await truncate(join(this.dir, 'placements.jsonl'), 0).catch(() => undefined);
  }

  async markDone(messageId: string): Promise<void> {
    this.done.add(messageId);
    await appendFile(this.doneFile, `${messageId}\n`);
  }
}

/** `rel` resolved under `outDir`, or undefined if it would leave it (a hostile CSV cell). */
export function insideOut(outDir: string, rel: string): string | undefined {
  const abs = resolve(outDir, rel);
  const back = relative(resolve(outDir), abs);
  if (back === '' || back === '..' || back.startsWith('../') || back.startsWith('..\\') || isAbsolute(back)) return undefined;
  return abs;
}

/** Undo csvCell's formula neutralization (a leading quote before = + - @ TAB CR). */
function unneutralize(v: string): string {
  return /^'[=+\-@\t\r]/.test(v) ? v.slice(1) : v;
}

function key(m: string, a: string): string {
  return `${m}\n${a}`;
}
