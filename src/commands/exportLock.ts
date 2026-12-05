/**
 * Exclusive run lock for `attachments export`: `<out>/.export-state/run.lock`
 * holds {pid, hostname, startedAt, token}. Its mtime is a heartbeat: the
 * holder touches it every HEARTBEAT_MS (on an unref'd timer, so it never
 * keeps the process alive).
 *
 * - A second run while the holder is alive refuses before writing anything.
 * - A lock with no heartbeat for STALE_MS is stale whatever its pid says
 *   (Windows reuses pids; another host's pid cannot be checked at all). A
 *   lock whose same-host pid is dead is stale at once.
 * - Takeover is atomic: the stale lock is renamed to a unique name, the moved
 *   file is checked to be the one judged stale, and only then discarded; if
 *   it turns out to be a newer (live) lock it is put back.
 * - Release removes the lock only if it still carries this run's token.
 * - A holder whose heartbeat finds the lock gone or someone else's stops the
 *   run (check() throws AbortRun, exit 1) instead of running beside the new
 *   owner.
 */

import { randomBytes } from 'node:crypto';
import { link, readFile, rename, stat, unlink, utimes, writeFile } from 'node:fs/promises';
import { hostname } from 'node:os';
import { join } from 'node:path';
import { AbortRun } from './exportFiles.js';

export const LOCK_NAME = 'run.lock';
export const HEARTBEAT_MS = 60_000;
export const STALE_MS = 10 * 60_000;

interface Holder {
  pid: number;
  hostname: string;
  startedAt: string;
  token?: string;
}

export interface LockOptions {
  heartbeatMs?: number;
  staleMs?: number;
  /** Test seam: runs after a lock was judged stale, before it is moved aside. */
  beforeTakeover?: () => Promise<void>;
}

export interface RunLock {
  /**
   * Re-read the lock; throws AbortRun if it is gone or someone else's (or the
   * heartbeat already found so). A lock that cannot be read right now
   * (antivirus) passes: only a readable foreign token or absence stops the run.
   */
  check(): Promise<void>;
  /** Stop the heartbeat; remove the lock only if it is still this run's. */
  release(): Promise<void>;
}

type Seen = { holder: Holder | 'unreadable'; mtimeMs: number } | 'gone';

const errCode = (e: unknown) => (e as NodeJS.ErrnoException | undefined)?.code;

function pidAlive(h: Holder): boolean {
  if (h.hostname !== hostname() || h.pid === process.pid) return true; // cannot tell: assume alive
  try {
    process.kill(h.pid, 0);
    return true;
  } catch (error) {
    return errCode(error) === 'EPERM';
  }
}

/**
 * The lock's mtime cannot be read (EACCES, EPERM, EIO, ...): its age is
 * unknown, so it can be neither judged busy nor taken over. Stop with the
 * real cause instead of reporting a run that may not exist.
 */
function statFailed(path: string, error: unknown): AbortRun {
  const why = errCode(error) ?? (error instanceof Error ? error.message : String(error));
  return new AbortRun(
    `local write failed (lock): cannot read the run lock's status (${why}); ` +
      `fix its permissions or remove it if no export is running; lock file: ${path}`,
    1,
  );
}

/**
 * Read the lock. A stat failure other than ENOENT is `statError`: callers
 * that only need "is it still ours" (heartbeat, release, takeover check)
 * treat it as unreadable; a starter deciding busy-or-stale cannot (lookToStart).
 */
async function look(path: string): Promise<Seen | { statError: unknown }> {
  let mtimeMs: number;
  try {
    mtimeMs = (await stat(path)).mtimeMs;
  } catch (error) {
    if (errCode(error) === 'ENOENT') return 'gone';
    return { statError: error };
  }
  try {
    const h = JSON.parse(await readFile(path, 'utf8')) as Holder;
    if (typeof h.pid === 'number' && typeof h.hostname === 'string') return { holder: h, mtimeMs };
  } catch (error) {
    if (errCode(error) === 'ENOENT') return 'gone';
  }
  return { holder: 'unreadable', mtimeMs };
}

/** For a holder: a lock that cannot be stat-ed right now is unreadable (its mtime unknown, so never "the same"). */
async function peek(path: string): Promise<Seen> {
  const seen = await look(path);
  return typeof seen === 'object' && 'statError' in seen ? { holder: 'unreadable', mtimeMs: Number.NaN } : seen;
}

/** For a starter: retry a failing stat briefly (antivirus), then abort with its cause. */
async function lookToStart(path: string): Promise<Seen> {
  for (let attempt = 0; ; attempt++) {
    const seen = await look(path);
    if (!(typeof seen === 'object' && 'statError' in seen)) return seen;
    if (attempt >= 2) throw statFailed(path, seen.statError);
    await new Promise((r) => setTimeout(r, 200));
  }
}

const sameLock = (a: Seen, b: Seen) =>
  a !== 'gone' && b !== 'gone' && a.mtimeMs === b.mtimeMs && JSON.stringify(a.holder) === JSON.stringify(b.holder);

/** Create the lock with its content in one step (hard link of a full temp file). */
async function create(path: string, text: string, token: string): Promise<boolean> {
  const temp = `${path}.${token}.tmp`;
  await writeFile(temp, text);
  try {
    await link(temp, path);
    return true;
  } catch (error) {
    if (errCode(error) === 'EEXIST') return false;
    // No hard links here: an exclusive create (content follows a moment later;
    // a starter that sees it empty treats it as young and unreadable = busy).
    try {
      await writeFile(path, text, { flag: 'wx' });
      return true;
    } catch (wxError) {
      if (errCode(wxError) === 'EEXIST') return false;
      throw wxError;
    }
  } finally {
    await unlink(temp).catch(() => undefined);
  }
}

/** Move `seen` aside if it is still the lock at `path`; put back anything else. */
async function takeOver(path: string, seen: Seen): Promise<void> {
  const aside = `${path}.${randomBytes(6).toString('hex')}.stale`;
  try {
    await rename(path, aside);
  } catch (error) {
    if (errCode(error) === 'ENOENT') return; // someone else moved it first
    if (['EBUSY', 'EPERM', 'EACCES'].includes(errCode(error) ?? '')) {
      throw busy(path, 'a lock that is in use and cannot be moved right now');
    }
    throw error;
  }
  if (!sameLock(await peek(aside), seen)) {
    // Not the lock we judged stale (a newer run's): restore it, never over
    // a lock that appeared meanwhile.
    await link(aside, path).catch(async (error: unknown) => {
      if (errCode(error) === 'EEXIST') return;
      await writeFile(path, await readFile(aside), { flag: 'wx' }).catch(() => undefined);
    });
  }
  await unlink(aside).catch(() => undefined);
}

/** Take the lock or throw AbortRun. */
export async function acquireLock(stateDir: string, opts: LockOptions = {}): Promise<RunLock> {
  const heartbeatMs = opts.heartbeatMs ?? HEARTBEAT_MS;
  const staleMs = opts.staleMs ?? STALE_MS;
  const path = join(stateDir, LOCK_NAME);
  const token = randomBytes(12).toString('hex');
  const me: Holder = { pid: process.pid, hostname: hostname(), startedAt: new Date().toISOString(), token };
  for (let attempt = 0; attempt < 5; attempt++) {
    if (await create(path, `${JSON.stringify(me)}\n`, token)) return hold(path, token, heartbeatMs);
    const seen = await lookToStart(path);
    if (seen === 'gone') continue;
    const age = Date.now() - seen.mtimeMs;
    if (age < staleMs) {
      if (seen.holder === 'unreadable') throw busy(path, 'a run whose lock cannot be read right now');
      if (pidAlive(seen.holder)) {
        const h = seen.holder;
        throw busy(path, `pid ${h.pid} on ${h.hostname}, started ${h.startedAt}, heartbeat ${Math.round(age / 1000)}s ago`);
      }
    }
    await opts.beforeTakeover?.();
    await takeOver(path, seen);
  }
  throw busy(path, 'a run that keeps re-taking the lock');
}

function hold(path: string, token: string, heartbeatMs: number): RunLock {
  let lost: string | undefined;
  let beating = false;
  const verify = async (): Promise<boolean> => {
    if (lost !== undefined) return false;
    let seen = await peek(path);
    // A starter checking a lock it judged stale moves it aside for a moment
    // and puts it back if it is ours: look again before concluding it is gone.
    if (seen === 'gone') seen = await new Promise((r) => setTimeout(r, 250)).then(() => peek(path));
    if (seen === 'gone') lost = 'the run lock was removed';
    else if (seen.holder !== 'unreadable' && seen.holder.token !== token) {
      lost = `the run lock was taken over by pid ${seen.holder.pid} on ${seen.holder.hostname}`;
    }
    return lost === undefined;
  };
  const beat = async () => {
    if (beating) return;
    beating = true;
    try {
      if (await verify()) {
        const now = new Date();
        await utimes(path, now, now).catch(() => undefined); // transient (AV scan): stale only after STALE_MS
      }
    } finally {
      beating = false;
    }
  };
  const timer = setInterval(() => void beat(), heartbeatMs);
  timer.unref();
  return {
    async check() {
      if (!(await verify())) throw new AbortRun(`${lost}; stopping so two runs never write the same --out (lock file: ${path})`, 1);
    },
    async release() {
      clearInterval(timer);
      const seen = await peek(path);
      if (seen !== 'gone' && seen.holder !== 'unreadable' && seen.holder.token === token) await takeOver(path, seen);
    },
  };
}

function busy(path: string, who: string): AbortRun {
  return new AbortRun(
    `another attachments export is already running against this --out (${who}); ` +
      `a lock with no heartbeat for ${STALE_MS / 60_000} minutes is taken over automatically; lock file: ${path}`,
    1,
  );
}
