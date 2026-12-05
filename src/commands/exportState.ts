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
 * Both are append-only; a torn last line from a killed run is ignored.
 */

import { appendFile, mkdir, readFile } from 'node:fs/promises';
import { join } from 'node:path';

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

  static async load(outDir: string): Promise<ExportState> {
    const state = new ExportState(join(outDir, STATE_DIR));
    for (const id of await readLines(state.doneFile)) state.done.add(id.trim());
    for (const line of await readLines(state.savedFile)) {
      try {
        const rec = JSON.parse(line) as SavedRecord;
        if (typeof rec.m === 'string' && typeof rec.a === 'string') state.saved.set(key(rec.m, rec.a), rec);
      } catch {
        // Torn write from a killed run: that attachment simply is not recorded.
      }
    }
    await mkdir(state.dir, { recursive: true });
    return state;
  }

  isDone(messageId: string): boolean {
    return this.done.has(messageId);
  }

  savedFor(messageId: string, attachmentId: string): SavedRecord | undefined {
    return this.saved.get(key(messageId, attachmentId));
  }

  async markSaved(rec: SavedRecord): Promise<void> {
    this.saved.set(key(rec.m, rec.a), rec);
    await appendFile(this.savedFile, `${JSON.stringify(rec)}\n`);
  }

  async markDone(messageId: string): Promise<void> {
    this.done.add(messageId);
    await appendFile(this.doneFile, `${messageId}\n`);
  }
}

function key(m: string, a: string): string {
  return `${m}\n${a}`;
}
