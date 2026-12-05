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

import { appendFile, truncate } from 'node:fs/promises';
import { readCsvRecords, type CsvRecord } from './exportCsvRead.js';
import { repairCsv } from './exportFiles.js';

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

export interface ManifestOptions {
  busyWaitMs?: number;
  onBusy?: (message: string) => void;
  platform?: string;
  appendImpl?: typeof appendFile;
  truncateImpl?: typeof truncate;
}

/**
 * Writes rows as they happen (one appendFile per row), so a killed run loses
 * at most the row in flight and "flush on abort" needs no buffering logic.
 */
export class Manifest {
  /**
   * Excel on Windows holds an open CSV with a share lock, so appends fail
   * with EBUSY/EPERM while a human looks at it. Wait (up to busyWaitMs) for
   * the file to be closed rather than aborting an unattended run at once.
   */
  private readonly busyWaitMs: number;
  private readonly onBusy: (message: string) => void;
  private readonly platform: string;
  private readonly appendImpl: typeof appendFile;
  private readonly truncateImpl: typeof truncate;

  constructor(readonly path: string, opts: ManifestOptions = {}) {
    this.busyWaitMs = opts.busyWaitMs ?? 10 * 60_000;
    this.onBusy = opts.onBusy ?? (() => undefined);
    this.platform = opts.platform ?? process.platform;
    this.appendImpl = opts.appendImpl ?? appendFile;
    this.truncateImpl = opts.truncateImpl ?? truncate;
  }

  private busy(code: string): boolean {
    return code === 'EBUSY' || (this.platform === 'win32' && (code === 'EPERM' || code === 'EACCES'));
  }

  private write(text: string): Promise<void> {
    return this.waitOut(() => this.appendImpl(this.path, text));
  }

  /** Run one write, waiting out a locked file (Excel) for up to busyWaitMs. */
  private async waitOut(fn: () => Promise<void>): Promise<void> {
    const deadline = Date.now() + this.busyWaitMs;
    let warned = false;
    for (;;) {
      try {
        await fn();
        return;
      } catch (error) {
        const code = (error as NodeJS.ErrnoException).code ?? '';
        if (!this.busy(code) || Date.now() >= deadline) throw error;
        if (!warned) this.onBusy(`export: ${this.path} is locked (${code}; open in Excel?) — waiting for it to be closed`);
        warned = true;
        await new Promise((r) => setTimeout(r, Math.min(1000, Math.max(10, this.busyWaitMs / 10))));
      }
    }
  }

  /**
   * Repair a torn last row from a killed run and write the header when the
   * file is absent or empty. The rows already recorded are read with
   * records(), one at a time.
   */
  async open(): Promise<void> {
    const length = await repairCsv(this.path, (p, n) => this.waitOut(() => this.truncateImpl(p, n)));
    if (length === 0) await this.write(`${MANIFEST_COLUMNS.join(',')}\r\n`);
  }

  /** Stream the recorded rows (call after open()), keeping only `fields`. */
  records(fields?: readonly ManifestColumn[]): AsyncGenerator<CsvRecord> {
    return readCsvRecords(this.path, fields);
  }

  async append(row: ManifestRow): Promise<void> {
    await this.write(csvLine(row));
  }
}

/**
 * Parse RFC 4180 CSV (CRLF or LF records) into objects keyed by the header
 * row. For tests and small inputs; the run itself streams (exportCsvRead.ts).
 */
export function parseCsv(text: string): Record<string, string>[] {
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i] as string;
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') { cell += '"'; i++; }
      else if (ch === '"') quoted = false;
      else cell += ch;
    } else if (ch === '"') quoted = true;
    else if (ch === ',') { row.push(cell); cell = ''; }
    else if (ch === '\r' && text[i + 1] === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; i++; }
    else if (ch === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; }
    else cell += ch;
  }
  const [header = [], ...body] = rows;
  return body.map((r) => Object.fromEntries(header.map((h, i) => [h, r[i] ?? ''])));
}
