/**
 * The `attachments export` manifest: `<out>/attachments-live.csv`.
 *
 * Append-only, header written once, RFC 4180 quoting, CRLF line endings.
 * Every value that came from mail (subject, sender, attachment name, Graph
 * error text) is attacker-controlled, and the file is meant to be opened in
 * Excel — so any cell that begins with `=`, `+`, `-`, `@`, TAB or CR gets a
 * leading single quote, which makes a spreadsheet treat it as text instead of
 * a formula (CSV/formula injection).
 */

import { appendFile, stat } from 'node:fs/promises';

export const MANIFEST_NAME = 'attachments-live.csv';

export const MANIFEST_COLUMNS = [
  'folder',
  'message_id',
  'message_key',
  'internet_message_id',
  'received',
  'from',
  'subject',
  'attachment_id',
  'name',
  'kind',
  'content_type',
  'size',
  'sha256',
  'path',
  'status',
  'error',
] as const;

export type ManifestColumn = (typeof MANIFEST_COLUMNS)[number];
export type ManifestRow = Partial<Record<ManifestColumn, string | number | undefined | null>>;

export type AttachmentKind = 'file' | 'attached-item' | 'link' | 'inline-image';
export type AttachmentStatus = 'saved' | 'skipped-inline' | 'skipped-link' | 'failed';

/** Prefix a quote so a spreadsheet cannot evaluate the cell as a formula. */
export function neutralizeFormula(value: string): string {
  return /^[=+\-@\t\r]/.test(value) ? `'${value}` : value;
}

/** One RFC 4180 cell. Numbers pass through; strings are neutralized, then quoted if needed. */
export function csvCell(value: string | number | undefined | null): string {
  if (value === undefined || value === null) return '';
  if (typeof value === 'number') return String(value);
  const safe = neutralizeFormula(value);
  return /[",\r\n]/.test(safe) ? `"${safe.replace(/"/g, '""')}"` : safe;
}

export function csvLine(row: ManifestRow): string {
  return `${MANIFEST_COLUMNS.map((c) => csvCell(row[c])).join(',')}\r\n`;
}

/**
 * Writes rows as they happen (one appendFile per row), so a killed run loses
 * at most the row in flight and "flush on abort" needs no buffering logic.
 */
export class Manifest {
  constructor(readonly path: string) {}

  /** Write the header only when the file is absent or empty. */
  async open(): Promise<void> {
    let size = 0;
    try {
      size = (await stat(this.path)).size;
    } catch {
      size = 0;
    }
    if (size === 0) await appendFile(this.path, `${MANIFEST_COLUMNS.join(',')}\r\n`);
  }

  async append(row: ManifestRow): Promise<void> {
    await appendFile(this.path, csvLine(row));
  }
}
