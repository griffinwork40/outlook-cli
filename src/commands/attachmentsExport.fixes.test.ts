/**
 * `attachments export`: manifest repair with LF endings and an Excel-locked
 * truncate, `--skip-folder` without a value, reconcile confinement, dry-run
 * aborts and --max-messages forward progress.
 */

import { readFile, truncate, writeFile } from 'node:fs/promises';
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
    const text = await repairCsv(path);
    expect(text).toBe('folder,status\nInbox,saved\n"multi\nline",failed\n');
    expect(await readFile(path, 'utf8')).toBe(text);
    expect(parseCsv(text)).toEqual([{ folder: 'Inbox', status: 'saved' }, { folder: 'multi\nline', status: 'failed' }]);
  });

  it('never truncates the header away', async () => {
    const path = join(await tempOut(), 'm.csv');
    await writeFile(path, 'folder,status\nInbox,sav');
    expect(await repairCsv(path)).toBe('folder,status\n');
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
    expect(await m.open()).toEqual([]);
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

