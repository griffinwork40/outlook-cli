/**
 * `attachments export` run lock: heartbeat, bounded staleness (pid reuse),
 * atomic takeover, token-checked release and losing the lock mid-run.
 */

import { mkdir, readdir, readFile, utimes, writeFile } from 'node:fs/promises';
import { hostname } from 'node:os';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { AbortRun } from './exportFiles.js';
import { acquireLock } from './exportLock.js';
import { cleanupTempDirs, tempOut } from './exportTestUtils.js';

cleanupTempDirs();

const live = (extra: object = {}) => ({ pid: process.ppid, hostname: hostname(), startedAt: '2026-01-01T00:00:00Z', ...extra });
const dead = () => ({ pid: 2 ** 22 - 3, hostname: hostname(), startedAt: 'x' });
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

async function stateDir(lock?: object | string, ageMs = 0): Promise<string> {
  const dir = join(await tempOut(), '.export-state');
  await mkdir(dir, { recursive: true });
  if (lock !== undefined) {
    const path = join(dir, 'run.lock');
    await writeFile(path, typeof lock === 'string' ? lock : JSON.stringify(lock));
    const t = new Date(Date.now() - ageMs);
    await utimes(path, t, t);
  }
  return dir;
}

const read = async (dir: string) => JSON.parse(await readFile(join(dir, 'run.lock'), 'utf8'));

describe('attachments export — run lock', () => {
  it('a lock whose pid is alive (reused) but has no heartbeat for the stale period is taken over', async () => {
    const dir = await stateDir(live(), 11 * 60_000);
    const lock = await acquireLock(dir);
    expect((await read(dir)).pid).toBe(process.pid);
    await lock.release();
    expect(await readdir(dir)).toEqual([]);
  });

  it('an unreadable lock with a recent heartbeat is never removed (antivirus, a starting run)', async () => {
    const dir = await stateDir('{garbage', 60_000);
    await expect(acquireLock(dir)).rejects.toBeInstanceOf(AbortRun);
    expect(await readFile(join(dir, 'run.lock'), 'utf8')).toBe('{garbage');
  });

  it('an unreadable lock with no heartbeat for the stale period is taken over', async () => {
    const dir = await stateDir('', 11 * 60_000);
    const lock = await acquireLock(dir);
    expect((await read(dir)).pid).toBe(process.pid);
    await lock.release();
  });

  it('takeover never deletes a fresh lock another starter wrote after the stale check', async () => {
    const dir = await stateDir(dead());
    const other = live({ token: 'theirs' });
    const attempt = acquireLock(dir, {
      beforeTakeover: async () => {
        // Starter B took the stale lock over in between A's check and A's move.
        await writeFile(join(dir, 'run.lock'), JSON.stringify(other));
      },
    });
    await expect(attempt).rejects.toThrow(/already running/);
    expect(await read(dir)).toEqual(other);
    expect(await readdir(dir)).toEqual(['run.lock']);
  });

  it('of many concurrent starters against a stale lock exactly one proceeds', async () => {
    const dir = await stateDir(dead());
    const results = await Promise.allSettled(Array.from({ length: 8 }, () => acquireLock(dir)));
    const won = results.filter((r) => r.status === 'fulfilled');
    expect(won).toHaveLength(1);
    for (const r of results) if (r.status === 'rejected') expect(r.reason).toBeInstanceOf(AbortRun);
    await (won[0] as PromiseFulfilledResult<Awaited<ReturnType<typeof acquireLock>>>).value.release();
  });

  it('release leaves a lock that is no longer this run\'s', async () => {
    const dir = await stateDir();
    const lock = await acquireLock(dir);
    const other = live({ token: 'theirs' });
    await writeFile(join(dir, 'run.lock'), JSON.stringify(other));
    await lock.release();
    expect(await read(dir)).toEqual(other);
  });

  it('the heartbeat keeps the lock fresh', async () => {
    const dir = await stateDir();
    const lock = await acquireLock(dir, { heartbeatMs: 10 });
    const old = new Date(Date.now() - 5 * 60_000);
    await utimes(join(dir, 'run.lock'), old, old);
    await sleep(80);
    const { mtimeMs } = await import('node:fs/promises').then((f) => f.stat(join(dir, 'run.lock')));
    expect(Date.now() - mtimeMs).toBeLessThan(5_000);
    await expect(lock.check()).resolves.toBeUndefined();
    await lock.release();
  });

  it('a holder whose heartbeat finds the lock taken over stops (exit 1) instead of running beside the new owner', async () => {
    const dir = await stateDir();
    const lock = await acquireLock(dir, { heartbeatMs: 10 });
    await writeFile(join(dir, 'run.lock'), JSON.stringify(live({ token: 'theirs' })));
    await sleep(80);
    const thrown = await lock.check().then(() => undefined, (e: unknown) => e);
    expect(thrown).toBeInstanceOf(AbortRun);
    expect((thrown as AbortRun).exitCode).toBe(1);
    expect((thrown as AbortRun).reason).toMatch(/taken over by pid/);
    await lock.release();
    expect((await read(dir)).token).toBe('theirs');
  });

  it('an export whose lock is taken over mid-run aborts with exit 1 before writing beside the new owner', async () => {
    const out = await tempOut();
    const { exportCtx } = await import('./exportTestUtils.js');
    const { attachmentsCommand } = await import('./attachments.js');
    const box = {
      folders: [{ id: 'F1', displayName: 'Inbox', wellKnown: 'inbox' }],
      messages: { F1: [{ id: 'M1', attachments: [{ id: 'a1', name: 'one.txt', body: '1' }] }] },
    };
    const t = exportCtx(['--out', out, '--json'], box);
    const realFetch = t.fetchImpl.getMockImplementation() as (u: string | URL) => Promise<Response>;
    t.fetchImpl.mockImplementation(async (u: string | URL) => {
      if (String(u).endsWith('/$value')) {
        await writeFile(join(out, '.export-state', 'run.lock'), JSON.stringify(live({ token: 'theirs' })));
      }
      return realFetch(u);
    });
    const error = await attachmentsCommand.handler(t.ctx).then(() => undefined, (e: unknown) => e);
    expect((error as { exitCode: number }).exitCode).toBe(1);
    const summary = JSON.parse(t.out.join('\n'));
    expect(summary.aborted.reason).toMatch(/taken over by pid/);
    expect(summary.attachments.saved).toBe(0);
    expect((await read(join(out, '.export-state'))).token).toBe('theirs');
  });
});
