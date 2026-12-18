/**
 * `attachments export` review fixes: the failure streak counts only failures
 * new to this run (item 2), and the manifest is streamed, never held whole
 * (item 4).
 */

import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { attachmentsCommand } from './attachments.js';
import { csvLine, Manifest, MANIFEST_COLUMNS, type ManifestRow } from './exportCsv.js';
import { CsvScanner, readCsvRecords } from './exportCsvRead.js';
import { repairCsv } from './exportFiles.js';
import { ExportState, RECONCILE_FIELDS } from './exportState.js';
import { cleanupTempDirs, exportCtx, parseCsv, tempOut, type FakeMailbox } from './exportTestUtils.js';

cleanupTempDirs();

async function run(argv: string[], box: FakeMailbox) {
  const t = exportCtx(argv, box);
  const error = await attachmentsCommand.handler(t.ctx).then(() => undefined, (e: unknown) => e);
  return { error: error as { exitCode?: number; reason?: string } | undefined, summary: JSON.parse(t.out.join('\n')) };
}

const inbox = [{ id: 'F1', displayName: 'Inbox', wellKnown: 'inbox' }];

function failing(prefix: string, n: number): FakeMailbox['messages'][string] {
  return Array.from({ length: n }, (_, i) => ({ id: `${prefix}${i}`, attachments: [{ id: `${prefix}a${i}`, name: `${prefix}${i}.txt`, body: 'x' }] }));
}

function failPaths(prefix: string, n: number): Record<string, number> {
  return Object.fromEntries(Array.from({ length: n }, (_, i) => [`/attachments/${prefix}a${i}/$value`, 500]));
}

describe('attachments export — failure streak across reruns (item 2)', () => {
  it('N always-failing attachments abort the first run but not the rerun; N brand-new failures still abort', async () => {
    const out = await tempOut();
    const box: FakeMailbox = { folders: inbox, messages: { F1: failing('X', 3) }, failPaths: failPaths('X', 3) };
    const argv = ['--out', out, '--json', '--max-consecutive-failures', '3'];
    const first = await run(argv, box);
    expect(first.error?.exitCode).toBe(1);
    expect(first.summary.aborted.reason).toMatch(/3 attachments failed in a row/);

    const second = await run(argv, box);
    expect(second.error).toBeUndefined();
    expect(second.summary).toMatchObject({ complete: false, aborted: null, attachments: { failed: 3 } });

    const grown: FakeMailbox = {
      folders: inbox,
      messages: { F1: [...failing('X', 3), ...failing('Y', 3)] },
      failPaths: { ...failPaths('X', 3), ...failPaths('Y', 3) },
    };
    const third = await run(argv, grown);
    expect(third.error?.exitCode).toBe(1);
    expect(third.summary.attachments.failed).toBe(6);
  });

  it('a listing failure for a message an earlier run attempted does not extend the streak', async () => {
    const out = await tempOut();
    const msgs = failing('L', 2);
    const box: FakeMailbox = { folders: inbox, messages: { F1: msgs }, failPaths: { '/messages/L0/attachments': 500, '/messages/L1/attachments': 500 } };
    const argv = ['--out', out, '--json', '--max-consecutive-failures', '2'];
    expect((await run(argv, box)).error?.exitCode).toBe(1);
    const second = await run(argv, box);
    expect(second.error).toBeUndefined();
    expect(second.summary).toMatchObject({ complete: false, attachments: { failed: 2 } });
  });
});

const HEADER = `${MANIFEST_COLUMNS.join(',')}\r\n`;

function manifestText(n: number): string {
  const rows: string[] = [HEADER];
  for (let i = 0; i < n; i++) {
    const row: ManifestRow = {
      folder: i % 3 === 0 ? 'In,box' : 'Inbox', message_id: `=M${i % 40}`, attachment_id: `a${i}`,
      subject: i % 5 === 0 ? `multi\r\nline "quoted"\nsubject ${i} 文` : `s${i}`, name: `-n${i}.txt`,
      size: i, sha256: `h${i}`, path: `p/${i}.txt`, status: ['saved', 'failed', 'skipped-inline', 'skipped-link'][i % 4],
    };
    const line = csvLine(row);
    rows.push(i % 7 === 0 ? line.replace(/\r\n$/, '\n') : line);
  }
  return rows.join('');
}

describe('attachments export — streamed manifest (item 4)', () => {
  it('the chunked scanner yields exactly what parseCsv yields, for every chunk size', () => {
    const text = manifestText(60);
    const expected = parseCsv(text);
    for (const size of [1, 2, 3, 5, 64]) {
      const scanner = new CsvScanner();
      const got = [];
      for (let i = 0; i < text.length; i += size) got.push(...scanner.push(text.slice(i, i + size)));
      got.push(...scanner.push('', true));
      expect(got).toEqual(expected);
    }
  });

  it('readCsvRecords keeps only the requested fields across tiny read chunks (multi-byte text split)', async () => {
    const path = join(await tempOut(), 'm.csv');
    const text = manifestText(200);
    await writeFile(path, text);
    const got = [];
    for await (const r of readCsvRecords(path, RECONCILE_FIELDS, 7)) got.push(r);
    const pick = (r: Record<string, string>) => Object.fromEntries(RECONCILE_FIELDS.map((f) => [f, r[f] ?? '']));
    expect(got).toEqual(parseCsv(text).map(pick));
  });

  it('chunked torn-tail repair cuts exactly the unterminated tail and keeps the header', async () => {
    const dir = await tempOut();
    const path = join(dir, 'm.csv');
    const whole = manifestText(30);
    await writeFile(path, `${whole}Inbox,"torn\r\nstill, open`);
    expect(await repairCsv(path, undefined, 4)).toBe(Buffer.byteLength(whole));
    expect(await readFile(path, 'utf8')).toBe(whole);
    await writeFile(path, `${HEADER}Inbox,sav`);
    await repairCsv(path, undefined, 3);
    expect(await readFile(path, 'utf8')).toBe(HEADER);
  });

  it('reconcile through the stream gives the same state as reconcile over parsed rows', async () => {
    const text = `${manifestText(120)}Inbox,"torn`;
    const outs = [await tempOut(), await tempOut()];
    for (const out of outs) {
      await mkdir(join(out, 'p'), { recursive: true });
      for (let i = 0; i < 120; i += 2) await writeFile(join(out, 'p', `${i}.txt`), 'x');
      await writeFile(join(out, 'attachments-live.csv'), text);
    }
    const streamed = new Manifest(join(outs[0] as string, 'attachments-live.csv'));
    await streamed.open();
    const a = await ExportState.load(outs[0] as string, streamed.records(RECONCILE_FIELDS));
    const b = await ExportState.load(outs[1] as string, parseCsv(text.slice(0, text.lastIndexOf('\n') + 1)));
    for (let i = 0; i < 125; i++) {
      const m = `=M${i % 40}`; // stored neutralized as '=M..., read back un-neutralized
      expect([a.wasAttempted(m), a.savedFor(m, `a${i}`), a.failedBefore(m, `a${i}`), a.isRecordedPath(`p/${i}.txt`)])
        .toEqual([b.wasAttempted(m), b.savedFor(m, `a${i}`), b.failedBefore(m, `a${i}`), b.isRecordedPath(`p/${i}.txt`)]);
    }
    expect(a.wasAttempted('=M3')).toBe(true);
    expect(a.failedBefore('=M1', 'a1')).toBe(true);
    expect(a.savedFor('=M0', 'a0')).toMatchObject({ p: 'p/0.txt' });
  });
});
