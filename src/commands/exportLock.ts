/**
 * Exclusive run lock for `attachments export`: `<out>/.export-state/run.lock`
 * holds {pid, hostname, startedAt}. A second run against the same --out while
 * the holder is alive refuses before writing anything; a lock whose holder is
 * dead on this host (a crashed run) is taken over automatically.
 */

import { readFile, stat, unlink, writeFile } from 'node:fs/promises';
import { hostname } from 'node:os';
import { join } from 'node:path';
import { AbortRun } from './exportFiles.js';

export const LOCK_NAME = 'run.lock';

interface Holder {
  pid: number;
  hostname: string;
  startedAt: string;
}

/** A just-created lock may not have its content yet; give it this long. */
const FRESH_MS = 30_000;

function alive(h: Holder): boolean {
  if (h.hostname !== hostname()) return true; // cannot tell from here: assume alive
  if (h.pid === process.pid) return true;
  try {
    process.kill(h.pid, 0);
    return true;
  } catch (error) {
    return (error as NodeJS.ErrnoException).code === 'EPERM';
  }
}

async function readHolder(path: string): Promise<Holder | 'gone' | 'unreadable'> {
  let text: string;
  try {
    text = await readFile(path, 'utf8');
  } catch (error) {
    return (error as NodeJS.ErrnoException).code === 'ENOENT' ? 'gone' : 'unreadable';
  }
  try {
    const h = JSON.parse(text) as Holder;
    if (typeof h.pid === 'number' && typeof h.hostname === 'string') return h;
  } catch {
    // fall through
  }
  return 'unreadable';
}

/** Take the lock or throw AbortRun. Returns the release function. */
export async function acquireLock(stateDir: string): Promise<() => Promise<void>> {
  const path = join(stateDir, LOCK_NAME);
  const me: Holder = { pid: process.pid, hostname: hostname(), startedAt: new Date().toISOString() };
  for (let attempt = 0; attempt < 5; attempt++) {
    try {
      await writeFile(path, `${JSON.stringify(me)}\n`, { flag: 'wx' });
      return async () => {
        await unlink(path).catch(() => undefined);
      };
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error;
    }
    const holder = await readHolder(path);
    if (holder === 'gone') continue;
    if (holder === 'unreadable') {
      const age = await stat(path).then((s) => Date.now() - s.mtimeMs, () => Infinity);
      if (age < FRESH_MS) throw busy(path, 'a run that is just starting');
    } else if (alive(holder)) {
      throw busy(path, `pid ${holder.pid} on ${holder.hostname}, started ${holder.startedAt}`);
    }
    await unlink(path).catch(() => undefined); // stale: its holder is gone
  }
  throw busy(path, 'a run that keeps re-taking the lock');
}

function busy(path: string, who: string): AbortRun {
  return new AbortRun(
    `another attachments export is already running against this --out (${who}); lock file: ${path}`,
    1,
  );
}
