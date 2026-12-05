/**
 * `attachments export`: manifest repair with LF endings and an Excel-locked
 * truncate, `--skip-folder` without a value, reconcile confinement, dry-run
 * aborts and --max-messages forward progress.
 */

import { mkdir, readFile, truncate, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { UsageError } from '../errors.js';
import { attachmentsCommand } from './attachments.js';
import { Manifest } from './exportCsv.js';
import { repairCsv } from './exportFiles.js';
import { cleanupTempDirs, exportCtx, parseCsv, tempOut, type FakeMailbox } from './exportTestUtils.js';

cleanupTempDirs();

function mailbox(): FakeMailbox {
  return {
    folders: [{ id: 'F1', displayName: 'Inbox', wellKnown: 'inbox' }],
    messages: { F1: [{ id: 'M1', attachments: [{ id: 'a1', name: 'one.txt', body: '1' }] }] },
  };
}

async function run(argv: string[], box: FakeMailbox = mailbox()) {
  const t = exportCtx(argv, box);
  const error = await attachmentsCommand.handler(t.ctx).then(() => undefined, (e: unknown) => e);
  return { t, error };
}

describe('attachments export — CSV repair', () => {
  it('accepts LF-only record ends and keeps every complete row', async () => {
    const path = join(await tempOut(), 'm.csv');
    await writeFile(path, 'folder,status\nInbox,saved\n"multi\nline",failed\nInbox,"torn');
    const length = await repairCsv(path);
    const text = await readFile(path, 'utf8');
    expect(text).toBe('folder,status\nInbox,saved\n"multi\nline",failed\n');
    expect(length).toBe(Buffer.byteLength(text));
    expect(parseCsv(text)).toEqual([{ folder: 'Inbox', status: 'saved' }, { folder: 'multi\nline', status: 'failed' }]);
  });

  it('never truncates the header away', async () => {
    const path = join(await tempOut(), 'm.csv');
    await writeFile(path, 'folder,status\nInbox,sav');
    expect(await repairCsv(path)).toBe('folder,status\n'.length);
    expect(await readFile(path, 'utf8')).toBe('folder,status\n');
  });

  it('waits out an Excel-locked file when cutting a torn row', async () => {
    const path = join(await tempOut(), 'm.csv');
    await writeFile(path, 'folder,status\r\nInbox,"torn');
    let failures = 2;
    const lines: string[] = [];
    const truncateImpl = (async (p: string, n: number) => {
      if (failures-- > 0) throw Object.assign(new Error('busy'), { code: 'EBUSY' });
      await truncate(p, n);
    }) as unknown as typeof truncate;
    const m = new Manifest(path, { busyWaitMs: 1000, onBusy: (l) => lines.push(l), truncateImpl });
    await m.open();
    expect(lines).toHaveLength(1);
    expect(await readFile(path, 'utf8')).toBe('folder,status\r\n');
  });
});

describe('attachments export — --skip-folder without a value', () => {
  for (const argv of [['--skip-folder', '--json'], ['--skip-folder='], ['--skip-folder', ''], ['--skip-folder', ' , ']]) {
    it(`is a usage error: ${JSON.stringify(argv)}`, async () => {
      const out = await tempOut();
      const { error, t } = await run(['--out', out, ...argv]);
      expect(error).toBeInstanceOf(UsageError);
      expect(t.calls).toHaveLength(0);
    });
  }

  it('is a usage error under --dry-run too', async () => {
    const { error } = await run(['--out', await tempOut(), '--dry-run', '--skip-folder=']);
    expect(error).toBeInstanceOf(UsageError);
  });
});


describe('attachments export — reconcile confinement', () => {
  it('a manifest row whose path leaves --out is not adopted', async () => {
    const root = await tempOut();
    const out = join(root, 'out');
    await mkdir(out);
    await writeFile(join(root, 'outside.txt'), 'x');
    const header = 'folder,message_id,message_key,internet_message_id,received,from,subject,attachment_id,name,kind,content_type,size,sha256,path,status,error';
    await writeFile(join(out, 'attachments-live.csv'), `${header}\r\nInbox,M1,k,,,,,a1,one.txt,file,,1,h,../outside.txt,saved,\r\n`);
    const { error, t } = await run(['--out', out, '--json']);
    expect(error).toBeUndefined();
    expect(JSON.parse(t.out.join('\n')).attachments).toMatchObject({ saved: 1, alreadySaved: 0 });
  });
});

describe('attachments export — dry-run abort', () => {
  it('prints the dry-run summary with aborted before exiting non-zero', async () => {
    const { error, t } = await run(['--out', await tempOut(), '--dry-run', '--json', '--skip-folder', 'F-TYPO']);
    expect((error as { exitCode: number }).exitCode).toBe(1);
    const summary = JSON.parse(t.out.join('\n'));
    expect(summary).toMatchObject({ dryRun: true, totalMessages: 0, aborted: { reason: expect.stringMatching(/F-TYPO/) } });
  });
});

describe('attachments export — --max-messages forward progress', () => {
  it('messages that failed in an earlier run do not count toward the cap', async () => {
    const out = await tempOut();
    const box: FakeMailbox = {
      folders: [{ id: 'F1', displayName: 'Inbox', wellKnown: 'inbox' }],
      messages: {
        F1: [
          { id: 'M1', attachments: [{ id: 'bad', name: 'bad.txt', body: 'b' }] },
          { id: 'M2', attachments: [{ id: 'good', name: 'good.txt', body: 'g' }] },
        ],
      },
      failPaths: { '/attachments/bad/$value': 500 },
    };
    const first = await run(['--out', out, '--json', '--max-messages', '1'], box);
    expect(JSON.parse(first.t.out.join('\n'))).toMatchObject({ capped: true, attachments: { failed: 1, saved: 0 } });
    const second = await run(['--out', out, '--json', '--max-messages', '1'], box);
    const s = JSON.parse(second.t.out.join('\n'));
    expect(s.attachments).toMatchObject({ saved: 1, failed: 1 });
    expect(s.messages.processed).toBe(2);
  });
});
