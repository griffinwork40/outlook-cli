/**
 * `attachments export`: what gets written where — bytes and SHA-256, item
 * attachment extensions, skips, collisions, long paths, hostile names.
 */

import { createHash } from 'node:crypto';
import { readdir, readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { attachmentsCommand } from './attachments.js';
import { cleanupTempDirs, exportCtx, parseCsv, tempOut, type FakeAttachment, type FakeMailbox } from './exportTestUtils.js';
import { messageKey } from './exportLayout.js';

cleanupTempDirs();

const sha = (s: string) => createHash('sha256').update(s).digest('hex');

function box(attachments: FakeAttachment[], received = '2023-11-02T23:30:00Z'): FakeMailbox {
  return {
    folders: [{ id: 'F1', displayName: 'Inbox', wellKnown: 'inbox' }],
    messages: { F1: [{ id: 'MSG-1', received, attachments }] },
  };
}

async function run(b: FakeMailbox, extra: string[] = []) {
  const out = await tempOut();
  const t = exportCtx(['--out', out, ...extra], b);
  await attachmentsCommand.handler(t.ctx);
  const rows = parseCsv(await readFile(join(out, 'attachments-live.csv'), 'utf8'));
  const dir = join(out, '2023', `2023-11-02_L${messageKey('MSG-1')}`);
  return { out, t, rows, dir };
}

describe('attachments export — downloads', () => {
  it('streams $value bytes to the dated layout with the right SHA-256', async () => {
    const body = 'PDF-bytes-\u00e9';
    const { rows, dir, out } = await run(box([{ id: 'a1', name: 'report.pdf', contentType: 'application/pdf', body }]));
    expect(await readFile(join(dir, 'report.pdf'), 'utf8')).toBe(body);
    const row = rows[0];
    expect(row).toMatchObject({ status: 'saved', kind: 'file', name: 'report.pdf', sha256: sha(body) });
    expect(row?.size).toBe(String(Buffer.byteLength(body)));
    expect(row?.path).toBe(join('2023', `2023-11-02_L${messageKey('MSG-1')}`, 'report.pdf'));
    expect(row?.message_key).toBe(messageKey('MSG-1'));
    expect(await readdir(out)).toEqual(expect.arrayContaining(['2023', 'attachments-live.csv', '.export-state']));
  });

  it.each([
    ['message/rfc822', 'Fwd mail', 'Fwd mail.eml'],
    ['text/calendar; charset=utf-8', 'Meeting', 'Meeting.ics'],
    ['text/vcard', 'Bob', 'Bob.vcf'],
    ['text/x-vcard', 'Alice', 'Alice.vcf'],
    ['application/x-unknown', 'Thing', 'Thing.bin'],
  ])('item attachment with Content-Type %s is saved as %s', async (valueType, name, file) => {
    const { rows, dir } = await run(box([{ id: 'i1', name, type: 'item', valueType, body: 'MIME' }]));
    expect(await readFile(join(dir, file), 'utf8')).toBe('MIME');
    expect(rows[0]).toMatchObject({ kind: 'attached-item', status: 'saved' });
  });

  it('reference attachments are never downloaded', async () => {
    const { rows, t } = await run(box([{ id: 'r1', name: 'cloud.docx', type: 'reference' }]));
    expect(rows[0]).toMatchObject({ kind: 'link', status: 'skipped-link' });
    expect(t.calls.some((c) => c.path.endsWith('/$value'))).toBe(false);
  });

  it('an unknown attachment type fails without stopping its siblings', async () => {
    const { rows, dir } = await run(
      box([{ id: 'x1', name: 'weird', type: 'other' }, { id: 'a2', name: 'ok.txt', body: 'ok' }]),
    );
    expect(rows[0]).toMatchObject({ status: 'failed' });
    expect(rows[0]?.error).toContain('somethingNew');
    expect(await readFile(join(dir, 'ok.txt'), 'utf8')).toBe('ok');
  });

  it('a failing download does not stop its siblings', async () => {
    const b = box([{ id: 'bad', name: 'bad.txt', body: 'x' }, { id: 'good', name: 'good.txt', body: 'g' }]);
    b.failPaths = { '/attachments/bad/$value': 500 };
    const { rows } = await run(b);
    expect(rows.map((r) => r.status)).toEqual(['failed', 'saved']);
  });
});

describe('attachments export — inline', () => {
  const inline: FakeAttachment[] = [
    { id: 'img', name: 'image001.png', contentType: 'image/png', isInline: true, body: 'png' },
    { id: 'img2', name: 'logo.JPG', contentType: 'application/octet-stream', isInline: true, body: 'jpg' },
    { id: 'txt', name: 'inline.txt', contentType: 'text/plain', isInline: true, body: 'txt' },
  ];

  it('skips inline images by default (by content type or extension) but saves inline non-images', async () => {
    const { rows, t } = await run(box(inline));
    expect(rows.map((r) => `${r.name}:${r.kind}:${r.status}`)).toEqual([
      'image001.png:inline-image:skipped-inline',
      'logo.JPG:inline-image:skipped-inline',
      'inline.txt:file:saved',
    ]);
    expect(t.calls.filter((c) => c.path.endsWith('/$value'))).toHaveLength(1);
  });

  it('--include-inline saves inline images', async () => {
    const { rows, dir } = await run(box(inline), ['--include-inline']);
    expect(rows.map((r) => r.status)).toEqual(['saved', 'saved', 'saved']);
    expect(rows[0]?.kind).toBe('inline-image');
    expect(await readFile(join(dir, 'image001.png'), 'utf8')).toBe('png');
  });
});

describe('attachments export — names and paths', () => {
  it('same-name attachments on one message get distinct names (case-insensitive)', async () => {
    const { dir } = await run(
      box([
        { id: 'a', name: 'scan.pdf', body: '1' },
        { id: 'b', name: 'SCAN.pdf', body: '2' },
        { id: 'c', name: 'scan.pdf', body: '3' },
      ]),
    );
    expect((await readdir(dir)).sort()).toEqual(['SCAN (2).pdf', 'scan (3).pdf', 'scan.pdf']);
  });

  it('keeps every full path at or under 240 characters, keeping the extension', async () => {
    const long = `${'x'.repeat(230)}.xlsx`;
    const { rows, out } = await run(box([{ id: 'a', name: long, body: 'L' }, { id: 'b', name: long, body: 'M' }]));
    for (const row of rows) {
      const full = join(out, row.path ?? '');
      expect(full.length).toBeLessThanOrEqual(240);
      expect(full.endsWith('.xlsx')).toBe(true);
      expect(row.name).toBe(long);
    }
    expect(rows[0]?.path).not.toBe(rows[1]?.path);
  });

  it('neutralizes path traversal and reserved Windows names', async () => {
    const { rows, out, dir } = await run(
      box([
        { id: 'a', name: '../../escape.txt', body: 'e' },
        { id: 'b', name: '..\\..\\win.txt', body: 'w' },
        { id: 'c', name: 'CON', body: 'c' },
        { id: 'd', name: 'nul.txt', body: 'n' },
        { id: 'e', name: 'a:b?.txt', body: 's' },
        { id: 'f', name: '..', body: 'dots' },
      ]),
    );
    expect((await readdir(dir)).sort()).toEqual(['_CON', '_nul.txt', 'a_b_.txt', 'attachment-6', 'escape.txt', 'win.txt']);
    expect(rows.every((r) => r.status === 'saved')).toBe(true);
    expect(await readdir(join(out, '..'))).not.toContain('escape.txt');
  });

  it('puts messages without receivedDateTime under undated/', async () => {
    const b = box([{ id: 'a', name: 'n.txt', body: 'n' }], 'not a date');
    const { rows } = await run(b);
    expect(rows[0]?.path).toBe(join('undated', `L${messageKey('MSG-1')}`, 'n.txt'));
  });
});
