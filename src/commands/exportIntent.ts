/**
 * Placement intents for `attachments export`: before a finished temp file is
 * placed at a final name, `<out>/.export-state/placements.jsonl` gets one
 * {m, a, t, row} record — the attachment, its temp file and the manifest row
 * (final `path`, `size`, `sha256`) it will get. A run killed anywhere between
 * "temp complete" and "state record written" is resolved on the next start,
 * under the run lock and before any message is processed:
 *
 *   final file holds the intended bytes  -> adopt it (manifest row + state
 *                                           record), so the rerun neither
 *                                           downloads it again nor writes a
 *                                           " (2)" copy — even when a second
 *                                           download would not be byte-identical
 *   otherwise (never placed, or a foreign
 *   file at that name)                   -> nothing is adopted; the rerun
 *                                           downloads the attachment again
 *
 * The comparison is against the hash of our own temp file, recorded in the
 * intent, never against a re-download. Leftover temps are removed and the
 * file is emptied once every intent is resolved.
 */

import { readFile, truncate, unlink } from 'node:fs/promises';
import { basename, join } from 'node:path';
import type { Manifest, ManifestRow } from './exportCsv.js';
import { compareExisting, repairLines } from './exportFiles.js';
import { insideOut, type ExportState } from './exportState.js';

export const INTENTS_NAME = 'placements.jsonl';

export interface Intent {
  m: string;
  a: string;
  /** Temp file, relative to --out. */
  t: string;
  /** The manifest row the attachment gets once placed (status saved). */
  row: ManifestRow;
}

const TEMP_RE = /^\.export-[0-9a-f]+\.part$/;

function parse(line: string): Intent | undefined {
  try {
    const i = JSON.parse(line) as Intent;
    if (typeof i.m === 'string' && typeof i.a === 'string' && typeof i.t === 'string' && typeof i.row?.path === 'string') {
      return i;
    }
  } catch {
    // a torn or foreign line resolves to nothing
  }
  return undefined;
}

/** Resolve every pending intent. Returns how many attachments were adopted. */
export async function resolveIntents(outDir: string, state: ExportState, manifest: Manifest): Promise<number> {
  const file = join(state.dir, INTENTS_NAME);
  await repairLines(file);
  let text: string;
  try {
    text = await readFile(file, 'utf8');
  } catch {
    return 0;
  }
  let adopted = 0;
  const intents = text.split('\n').map(parse).filter((i): i is Intent => i !== undefined);
  for (const i of intents) {
    if (state.savedFor(i.m, i.a) !== undefined) continue;
    const rel = String(i.row.path);
    const final = insideOut(outDir, rel);
    if (final === undefined || state.isRecordedPath(rel)) continue;
    const fresh = { bytes: Number(i.row.size) || 0, sha256: String(i.row.sha256 ?? '') };
    if ((await compareExisting(final, fresh)) !== 'same') continue;
    await manifest.append({ ...i.row, status: 'saved' });
    await state.markSaved({ m: i.m, a: i.a, p: rel, s: fresh.bytes, h: fresh.sha256 });
    adopted += 1;
  }
  for (const i of intents) {
    const temp = insideOut(outDir, i.t);
    if (temp !== undefined && TEMP_RE.test(basename(temp))) await unlink(temp).catch(() => undefined);
  }
  await truncate(file, 0);
  return adopted;
}
