/**
 * `attachments export`: resume, leftover temp files, consecutive-failure
 * abort, and the manifest's CSV quoting and formula neutralization.
 */

import { readdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { ExportAbortedError } from '../errors.js';
import { attachmentsCommand } from './attachments.js';
import { csvCell, MANIFEST_COLUMNS } from './exportCsv.js';
import { messageKey } from './exportLayout.js';
import { cleanupTempDirs, exportCtx, parseCsv, tempOut, type FakeMailbox } from './exportTestUtils.js';

cleanupTempDirs();

function mailbox(): FakeMailbox {
  return {
    folders: [{ id: 'F1', displayName: 'Inbox', wellKnown: 'inbox' }],
    messages: {
      F1: [
        { id: 'M1', attachments: [{ id: 'a1', name: 'one.txt', body: '1' }, { id: 'a2', name: 'two.txt', body: '2' }] },
        {
          id: 'M2',
          attachments: [
            { id: 'b1', name: 'img.png', contentType: 'image/png', isInline: true, body: 'p' },
            { id: 'b2', name: 'link', type: 'reference' },
          ],
        },
      ],
    },
  };
}

async function runJson(out: string, box: FakeMailbox, extra: string[] = []) {
  const t = exportCtx(['--out', out, '--json', ...extra], box);
  const error = await attachmentsCommand.handler(t.ctx).then(() => undefined, (e: unknown) => e);
  return { t, error, summary: JSON.parse(t.out.join('\n')) };
}

const manifest = async (out: string) => parseCsv(await readFile(join(out, 'attachments-live.csv'), 'utf8'));
const valueCalls = (t: { calls: { path: string }[] }) => t.calls.filter((c) => c.path.endsWith('/$value'));

describe('attachments export — resume', () => {
  it('a second run over a finished mailbox saves nothing and makes no attachment calls', async () => {
    const out = await tempOut();
    const first = await runJson(out, mailbox());
    expect(first.summary.attachments).toMatchObject({ saved: 2, skippedInline: 1, skippedLink: 1, failed: 0 });

    const second = await runJson(out, mailbox());
    expect(second.summary.messages).toEqual({ seen: 2, alreadyDone: 2, processed: 0 });
    expect(second.summary.attachments.saved).toBe(0);
    expect(second.t.calls.some((c) => c.path.includes('/attachments'))).toBe(false);
    expect(await manifest(out)).toHaveLength(4); // no duplicate rows, header once
    const text = await readFile(join(out, 'attachments-live.csv'), 'utf8');
    expect(text.split('folder,message_id').length - 1).toBe(1);

    const human = exportCtx(['--out', out], mailbox());
    await attachmentsCommand.handler(human.ctx);
    expect(human.out.join('\n')).toContain('Nothing new to save.');
  });

  it('retries a failed attachment without re-downloading its saved sibling', async () => {
    const out = await tempOut();
    const broken = mailbox();
    broken.failPaths = { '/attachments/a2/$value': 503 };
    const first = await runJson(out, broken);
    expect(first.summary.attachments).toMatchObject({ saved: 1, failed: 1 });

    const second = await runJson(out, mailbox());
    expect(second.summary.messages).toMatchObject({ alreadyDone: 1, processed: 1 });
    expect(second.summary.attachments).toMatchObject({ saved: 1, alreadySaved: 1, failed: 0 });
    expect(valueCalls(second.t).map((c) => c.path)).toEqual(['/me/messages/M1/attachments/a2/$value']);

    const dir = join(out, '2024', `2024-03-05_L${messageKey('M1')}`);
    expect((await readdir(dir)).sort()).toEqual(['one.txt', 'two.txt']);
    const rows = await manifest(out);
    expect(rows.filter((r) => r.attachment_id === 'a2').map((r) => r.status)).toEqual(['failed', 'saved']);
    expect(rows.filter((r) => r.attachment_id === 'a1')).toHaveLength(1);

    const third = await runJson(out, mailbox());
    expect(third.summary.messages.processed).toBe(0);
  });

  it('removes leftover temp files and never overwrites an unrecorded existing file', async () => {
    const out = await tempOut();
    const dir = join(out, '2024', `2024-03-05_L${messageKey('M1')}`);
    const { mkdir } = await import('node:fs/promises');
    await mkdir(dir, { recursive: true });
    await writeFile(join(dir, '.export-0123abcd.part'), 'half-written');
    await writeFile(join(dir, 'one.txt'), 'from a killed run, not recorded');

    const run = await runJson(out, mailbox());
    expect(run.summary.attachments.saved).toBe(2);
    expect((await readdir(dir)).sort()).toEqual(['one (2).txt', 'one.txt', 'two.txt']);
    expect(await readFile(join(dir, 'one.txt'), 'utf8')).toBe('from a killed run, not recorded');
    expect(await readFile(join(dir, 'one (2).txt'), 'utf8')).toBe('1');
  });
});

describe('attachments export — consecutive failures', () => {
  function failing(n: number): FakeMailbox {
    const attachments = Array.from({ length: n }, (_, i) => ({ id: `x${i}`, name: `f${i}.txt`, body: 'b' }));
    return {
      folders: [{ id: 'F1', displayName: 'Inbox' }],
      messages: { F1: [{ id: 'M1', attachments }, { id: 'M2', attachments: [{ id: 'y', name: 'y.txt', body: 'y' }] }] },
      failPaths: { '/$value': 500 },
    };
  }

  it('aborts after --max-consecutive-failures in a row, flushes the manifest, exits 1', async () => {
    const out = await tempOut();
    const { error, summary, t } = await runJson(out, failing(5), ['--max-consecutive-failures', '3']);
    expect(error).toBeInstanceOf(ExportAbortedError);
    expect((error as ExportAbortedError).exitCode).toBe(1);
    expect(summary.aborted.reason).toMatch(/3 attachments failed in a row/);
    expect(summary.attachments.failed).toBe(3);
    expect(await manifest(out)).toHaveLength(3);
    expect(t.calls.some((c) => c.path.includes('M2'))).toBe(false);
  });

  it('defaults to 25', async () => {
    const out = await tempOut();
    const { summary } = await runJson(out, failing(30));
    expect(summary.attachments.failed).toBe(25);
    expect(summary.aborted.reason).toContain('25');
  });
});

describe('attachments export — manifest CSV', () => {
  it('has the contract column order', () => {
    expect(MANIFEST_COLUMNS.join(',')).toBe(
      'folder,message_id,message_key,internet_message_id,received,from,subject,attachment_id,name,kind,content_type,size,sha256,path,status,error',
    );
  });

  it.each([
    ['plain', 'plain'],
    ['a,b', '"a,b"'],
    ['say "hi"', '"say ""hi"""'],
    ['line\nbreak', '"line\nbreak"'],
    ['=HYPERLINK("http://x")', `"'=HYPERLINK(""http://x"")"`],
    ['+1', "'+1"],
    ['-2', "'-2"],
    ['@SUM(A1)', "'@SUM(A1)"],
    ['\tcmd', "'\tcmd"],
    ['\rcmd', `"'\rcmd"`],
  ])('csvCell(%j) -> %j', (input, expected) => {
    expect(csvCell(input)).toBe(expected);
  });

  it('neutralizes hostile subjects and names end to end', async () => {
    const out = await tempOut();
    const box: FakeMailbox = {
      folders: [{ id: 'F1', displayName: 'Inbox' }],
      messages: { F1: [{ id: 'M1', subject: '=cmd|"/c calc"!A1', from: '@evil', attachments: [{ id: 'a', name: '+x.txt', body: 'x' }] }] },
    };
    await runJson(out, box);
    const row = (await manifest(out))[0];
    expect(row).toMatchObject({ subject: `'=cmd|"/c calc"!A1`, from: "'@evil", name: "'+x.txt" });
  });
});
