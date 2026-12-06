/**
 * `attachments export`: convergence after kills and failed local writes,
 * torn last lines, the run lock and no-clobber placement.
 */

import { appendFile, chmod, mkdir, readdir, readFile, writeFile } from 'node:fs/promises';
import { hostname } from 'node:os';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { ExportAbortedError } from '../errors.js';
import { attachmentsCommand } from './attachments.js';
import { LocalWriteError, streamToFile } from './exportDownload.js';
import { placeNoClobber } from './exportFiles.js';
import { messageKey } from './exportLayout.js';
import { cleanupTempDirs, exportCtx, parseCsv, tempOut, type FakeMailbox } from './exportTestUtils.js';

cleanupTempDirs();

function mailbox(): FakeMailbox {
  return {
    folders: [{ id: 'F1', displayName: 'Inbox', wellKnown: 'inbox' }],
    messages: {
      F1: [{ id: 'M1', attachments: [{ id: 'a1', name: 'one.txt', body: '1' }, { id: 'a2', name: 'two.txt', body: '2' }] }],
    },
  };
}

async function runJson(out: string, box: FakeMailbox, extra: string[] = []) {
  const t = exportCtx(['--out', out, '--json', ...extra], box);
  const error = await attachmentsCommand.handler(t.ctx).then(() => undefined, (e: unknown) => e);
  return { t, error, summary: JSON.parse(t.out.join('\n')) };
}

const csvPath = (out: string) => join(out, 'attachments-live.csv');
const manifest = async (out: string) => parseCsv(await readFile(csvPath(out), 'utf8'));
const stateFile = (out: string, f: string) => join(out, '.export-state', f);
const msgDir = (out: string) => join(out, '2024', `2024-03-05_L${messageKey('M1')}`);
const savedRows = async (out: string, a: string) =>
  (await manifest(out)).filter((r) => r.attachment_id === a && r.status === 'saved');

async function expectConverged(out: string) {
  expect((await readdir(msgDir(out))).sort()).toEqual(['one.txt', 'two.txt']);
  expect(await savedRows(out, 'a1')).toHaveLength(1);
  expect(await savedRows(out, 'a2')).toHaveLength(1);
}

describe('attachments export — convergence', () => {
  it('a saved row whose state record was lost (kill between appends) is adopted, not re-downloaded', async () => {
    const out = await tempOut();
    await runJson(out, mailbox());
    const lines = (await readFile(stateFile(out, 'saved-attachments.jsonl'), 'utf8')).trim().split('\n');
    await writeFile(stateFile(out, 'saved-attachments.jsonl'), `${lines[0]}\n`);
    await writeFile(stateFile(out, 'done-messages.txt'), '');

    const second = await runJson(out, mailbox());
    expect(second.summary.attachments).toMatchObject({ saved: 0, alreadySaved: 2, failed: 0 });
    expect(second.t.calls.some((c) => c.path.endsWith('/$value'))).toBe(false);
    await expectConverged(out);
  });

  it('an unrecorded file with identical bytes at the natural name is adopted, not duplicated as " (2)"', async () => {
    const out = await tempOut();
    await mkdir(msgDir(out), { recursive: true });
    await writeFile(join(msgDir(out), 'one.txt'), '1');
    const run = await runJson(out, mailbox());
    expect(run.summary.attachments.saved).toBe(2);
    await expectConverged(out);
  });

  it('a failed state append aborts at once (exit 1, not an attachment failure) and a rerun converges', async () => {
    const out = await tempOut();
    await mkdir(join(out, '.export-state'), { recursive: true });
    await writeFile(stateFile(out, 'saved-attachments.jsonl'), '');
    await chmod(stateFile(out, 'saved-attachments.jsonl'), 0o444);
    const first = await runJson(out, mailbox());
    expect(first.error).toBeInstanceOf(ExportAbortedError);
    expect((first.error as ExportAbortedError).exitCode).toBe(1);
    expect(first.summary.aborted.reason).toMatch(/local write failed \(saved-attachments\.jsonl\)/);
    expect(first.summary.attachments.failed).toBe(0);
    expect(first.summary.complete).toBe(false);
    expect(first.t.calls.filter((c) => c.path.endsWith('/$value'))).toHaveLength(1);

    await chmod(stateFile(out, 'saved-attachments.jsonl'), 0o644);
    const second = await runJson(out, mailbox());
    expect(second.summary.complete).toBe(true);
    await expectConverged(out);
  });

  it('a directory that cannot be created aborts the run instead of failing each attachment', async () => {
    const out = await tempOut();
    await writeFile(join(out, '2024'), 'a file where the year directory should be');
    const run = await runJson(out, mailbox());
    expect((run.error as ExportAbortedError).exitCode).toBe(1);
    expect(run.summary.aborted.reason).toMatch(/local write failed \(create message directory\)/);
    expect(run.summary.attachments.failed).toBe(0);
  });

  it('a temp file that cannot be written is a LocalWriteError, not a network error', async () => {
    const res = new Response('bytes');
    await expect(streamToFile(res, join(await tempOut(), 'missing-dir', 'x.part'))).rejects.toBeInstanceOf(LocalWriteError);
  });
});

describe('attachments export — torn last lines', () => {
  it('repairs torn JSONL, done file and CSV so the next two runs stay consistent', async () => {
    const out = await tempOut();
    const broken = mailbox();
    broken.failPaths = { '/attachments/a2/$value': 503 };
    await runJson(out, broken);
    await appendFile(stateFile(out, 'saved-attachments.jsonl'), '{"m":"M1","a":"zz');
    await appendFile(stateFile(out, 'done-messages.txt'), 'M-TORN');
    await appendFile(csvPath(out), 'Inbox,M1,k,"unterminated');

    const second = await runJson(out, mailbox());
    expect(second.summary.attachments).toMatchObject({ saved: 1, alreadySaved: 1, failed: 0 });
    const third = await runJson(out, mailbox());
    expect(third.summary.messages).toMatchObject({ alreadyDone: 1, processed: 0 });

    for (const line of (await readFile(stateFile(out, 'saved-attachments.jsonl'), 'utf8')).trim().split('\n')) {
      expect(() => JSON.parse(line)).not.toThrow();
    }
    expect((await readFile(stateFile(out, 'done-messages.txt'), 'utf8')).split('\n')).toEqual(['M1', '']);
    const rows = await manifest(out);
    expect(rows.map((r) => r.status)).toEqual(['saved', 'failed', 'saved']);
    await expectConverged(out);
  });
});

describe('attachments export — run lock', () => {
  const lockPath = (out: string) => stateFile(out, 'run.lock');

  it('refuses a second run while the holder is alive, touching nothing', async () => {
    const out = await tempOut();
    await mkdir(join(out, '.export-state'), { recursive: true });
    const holder = { pid: process.ppid, hostname: hostname(), startedAt: '2026-01-01T00:00:00Z' };
    await writeFile(lockPath(out), JSON.stringify(holder));
    const run = await runJson(out, mailbox());
    expect((run.error as ExportAbortedError).exitCode).toBe(1);
    expect(run.summary.aborted.reason).toMatch(/another attachments export is already running/);
    expect(await readdir(out)).toEqual(['.export-state']);
    expect(JSON.parse(await readFile(lockPath(out), 'utf8'))).toEqual(holder);
    expect(run.t.calls.some((c) => c.path.includes('/messages'))).toBe(false);
  });

  it('takes over a stale lock from a crashed run and releases it at the end', async () => {
    const out = await tempOut();
    await mkdir(join(out, '.export-state'), { recursive: true });
    await writeFile(lockPath(out), JSON.stringify({ pid: 2 ** 22 - 3, hostname: hostname(), startedAt: 'x' }));
    const run = await runJson(out, mailbox());
    expect(run.summary.complete).toBe(true);
    expect(await readdir(join(out, '.export-state'))).not.toContain('run.lock');
  });

  it('releases the lock on an aborted run too', async () => {
    const out = await tempOut();
    const box = mailbox();
    box.failPaths = { '/attachments/a1/$value': 401 };
    const run = await runJson(out, box);
    expect((run.error as ExportAbortedError).exitCode).toBe(3);
    expect(await readdir(join(out, '.export-state'))).not.toContain('run.lock');
  });

  it('final placement never replaces an existing file', async () => {
    const dir = await tempOut();
    await writeFile(join(dir, 'temp'), 'new');
    await writeFile(join(dir, 'dest'), 'theirs');
    expect(await placeNoClobber(join(dir, 'temp'), join(dir, 'dest'))).toBe(false);
    expect(await readFile(join(dir, 'dest'), 'utf8')).toBe('theirs');
    expect(await placeNoClobber(join(dir, 'temp'), join(dir, 'free'))).toBe(true);
    expect((await readdir(dir)).sort()).toEqual(['dest', 'free']);
  });
});

describe('attachments export — manifest held open by Excel', () => {
  it('waits out a transient EBUSY on win32, then gives up with the error', async () => {
    const { Manifest } = await import('./exportCsv.js');
    const out = await tempOut();
    const lines: string[] = [];
    let failures = 2;
    const appendImpl = (async (p: string, text: string) => {
      if (failures-- > 0) throw Object.assign(new Error('busy'), { code: 'EPERM' });
      await appendFile(p, text);
    }) as unknown as typeof appendFile;
    const m = new Manifest(csvPath(out), { busyWaitMs: 1000, onBusy: (l) => lines.push(l), platform: 'win32', appendImpl });
    await m.open();
    expect(lines).toHaveLength(1);
    expect(await readFile(csvPath(out), 'utf8')).toMatch(/^folder,message_id/);
    const stuck = new Manifest(csvPath(out), {
      busyWaitMs: 30,
      platform: 'linux',
      appendImpl: (async () => { throw Object.assign(new Error('nope'), { code: 'EPERM' }); }) as unknown as typeof appendFile,
    });
    await expect(stuck.append({ folder: 'x' })).rejects.toThrow('nope');
  });
});
