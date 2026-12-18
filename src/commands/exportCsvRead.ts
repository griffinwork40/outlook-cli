/**
 * Reading the `attachments export` manifest back. A manifest from a
 * long-running export can hold millions of rows, so it is streamed: the
 * scanner takes the text in pieces (quote state, a `""` escape and a CRLF
 * pair may straddle two pieces) and hands back each record once its end is
 * seen, keeping only the columns asked for. No whole-file string and no
 * array of every row ever exists.
 */

import { createReadStream } from 'node:fs';

export type CsvRecord = Record<string, string>;

/** Incremental RFC 4180 scanner (CRLF or LF records, quoted cells may span lines). */
export class CsvScanner {
  private header: string[] | undefined;
  private picks: [name: string, index: number][] | undefined;
  private wanted: Set<number> | undefined;
  private row: string[] = [];
  private cell = '';
  private keepCell = true;
  private quoted = false;
  private rest = '';

  /** @param fields columns to keep (all when omitted); a column missing from the header is left out. */
  constructor(private readonly fields?: readonly string[]) {}

  /**
   * Feed the next piece of text; `final` marks the end of input. Returns the
   * records completed by this piece. An unterminated last record is dropped
   * (the manifest's repair cuts it off before reading anyway).
   */
  push(piece: string, final = false): CsvRecord[] {
    const text = this.rest + piece;
    this.rest = '';
    const out: CsvRecord[] = [];
    for (let i = 0; i < text.length; i++) {
      const ch = text[i] as string;
      // `"` and CR need one character of lookahead: hold them for the next piece.
      if (!final && i + 1 === text.length && (ch === '"' || ch === '\r')) {
        this.rest = ch;
        break;
      }
      const next = text[i + 1];
      if (this.quoted) {
        if (ch === '"' && next === '"') { this.add('"'); i++; }
        else if (ch === '"') this.quoted = false;
        else this.add(ch);
      } else if (ch === '"') this.quoted = true;
      else if (ch === ',') this.endCell();
      else if (ch === '\r' && next === '\n') { this.endRow(out); i++; }
      else if (ch === '\n') this.endRow(out);
      else this.add(ch);
    }
    return out;
  }

  private add(ch: string): void {
    if (this.keepCell) this.cell += ch;
  }

  private endCell(): void {
    this.row.push(this.cell);
    this.cell = '';
    this.keepCell = this.header === undefined || this.wanted === undefined || this.wanted.has(this.row.length);
  }

  private endRow(out: CsvRecord[]): void {
    this.endCell();
    const row = this.row;
    this.row = [];
    if (this.header === undefined) {
      this.header = row;
      if (this.fields !== undefined) {
        this.picks = this.fields.map((f): [string, number] => [f, row.indexOf(f)]).filter(([, i]) => i >= 0);
        this.wanted = new Set(this.picks.map(([, i]) => i));
      }
    } else if (this.picks !== undefined) {
      out.push(Object.fromEntries(this.picks.map(([f, i]) => [f, row[i] ?? ''])));
    } else {
      out.push(Object.fromEntries(this.header.map((h, i) => [h, row[i] ?? ''])));
    }
    this.keepCell = this.header === undefined || this.wanted === undefined || this.wanted.has(0);
  }
}

/** Stream the records of the CSV file at `path`, one at a time, keeping only `fields`. */
export async function* readCsvRecords(
  path: string,
  fields?: readonly string[],
  chunkBytes = 64 * 1024,
): AsyncGenerator<CsvRecord> {
  const scanner = new CsvScanner(fields);
  for await (const piece of createReadStream(path, { encoding: 'utf8', highWaterMark: chunkBytes })) {
    yield* scanner.push(piece as string);
  }
  yield* scanner.push('', true);
}
