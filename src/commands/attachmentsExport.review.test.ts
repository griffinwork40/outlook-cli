/**
 * `attachments export` review fixes that need a filesystem fault injected:
 * long multi-byte names (UTF-8 byte cap, ENAMETOOLONG fails one attachment
 * only) and a run lock whose status cannot be read.
 */

import { mkdir, readdir, writeFile } from 'node:fs/promises';
import { hostname } from 'node:os';
import { basename, join } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { attachmentsCommand } from './attachments.js';
import { AbortRun } from './exportFiles.js';
import { MAX_NAME_BYTES, NameAllocator } from './exportLayout.js';
import { acquireLock } from './exportLock.js';
import { cleanupTempDirs, exportCtx, parseCsv, tempOut, type FakeMailbox } from './exportTestUtils.js';

const hooks = vi.hoisted(() => ({
  link: undefined as undefined | ((dest: string) => void),
  stat: undefined as undefined | ((path: string) => void),
}));

vi.mock('node:fs/promises', async (importOriginal) => {
  const real = await importOriginal<typeof import('node:fs/promises')>();
  return {
    ...real,
    link: async (from: string, to: string) => {
      hooks.link?.(String(to));
      return real.link(from, to);
    },
    stat: async (path: string, ...rest: []) => {
      hooks.stat?.(String(path));
      return real.stat(path, ...rest);
    },
  };
});

cleanupTempDirs();
afterEach(() => {
  hooks.link = undefined;
  hooks.stat = undefined;
});

const errno = (code: string) => Object.assign(new Error(`${code}: fake`), { code });

async function run(argv: string[], box: FakeMailbox) {
  const t = exportCtx(argv, box);
  const error = await attachmentsCommand.handler(t.ctx).then(() => undefined, (e: unknown) => e);
  return { t, error, summary: error === undefined ? JSON.parse(t.out.join('\n')) : undefined };
}

async function savedFiles(out: string): Promise<string[]> {
  const { readFile } = await import('node:fs/promises');
  const rows = parseCsv(await readFile(join(out, 'attachments-live.csv'), 'utf8'));
  return rows.filter((r) => r.status === 'saved').map((r) => r.path ?? '');
}

describe('attachments export — long multi-byte names (item 1)', () => {
  it('a 200-character CJK name is saved under a name of at most 255 UTF-8 bytes, keeping the extension', async () => {
    const out = await tempOut();
    const box: FakeMailbox = {
      folders: [{ id: 'F1', displayName: 'Inbox', wellKnown: 'inbox' }],
      messages: { F1: [{ id: 'M1', attachments: [{ id: 'a1', name: `${'文'.repeat(200)}.pdf`, body: 'x' }] }] },
    };
    const { error, summary } = await run(['--out', out, '--json'], box);
    expect(error).toBeUndefined();
    expect(summary).toMatchObject({ complete: true, attachments: { saved: 1, failed: 0 } });
    const [path = ''] = await savedFiles(out);
    const name = basename(path);
    expect(Buffer.byteLength(name, 'utf8')).toBeLessThanOrEqual(MAX_NAME_BYTES);
    expect(name.endsWith('.pdf')).toBe(true);
    expect(name.startsWith('文文文')).toBe(true);
  });

  it('candidates() cuts on code points (no lone surrogate) and leaves names that fit unchanged', () => {
    const alloc = new NameAllocator('/x');
    expect(alloc.candidates('report.pdf').next().value).toBe(join('/x', 'report.pdf'));
    const emoji = basename(alloc.candidates(`${'😀'.repeat(100)}.txt`).next().value as string);
    expect(Buffer.byteLength(emoji, 'utf8')).toBeLessThanOrEqual(MAX_NAME_BYTES);
    expect(emoji).not.toMatch(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])/);
    expect(emoji.endsWith('.txt')).toBe(true);
    const second = basename([...take(alloc.candidates(`${'é'.repeat(200)}.doc`), 2)][1] as string);
    expect(Buffer.byteLength(second, 'utf8')).toBeLessThanOrEqual(MAX_NAME_BYTES);
    expect(second.endsWith(' (2).doc')).toBe(true);
  });

  it('ENAMETOOLONG on placement fails that attachment only; its siblings are saved and the run goes on', async () => {
    const out = await tempOut();
    hooks.link = (dest) => {
      if (basename(dest).startsWith('toolong')) throw errno('ENAMETOOLONG');
    };
    const box: FakeMailbox = {
      folders: [{ id: 'F1', displayName: 'Inbox', wellKnown: 'inbox' }],
      messages: {
        F1: [
          { id: 'M1', attachments: [{ id: 'a1', name: 'before.txt', body: '1' }, { id: 'a2', name: 'toolong.txt', body: '2' }, { id: 'a3', name: 'after.txt', body: '3' }] },
          { id: 'M2', attachments: [{ id: 'b1', name: 'next.txt', body: '4' }] },
        ],
      },
    };
    const { error, summary, t } = await run(['--out', out, '--json'], box);
    expect(error).toBeUndefined();
    expect(summary).toMatchObject({ complete: false, aborted: null, attachments: { saved: 3, failed: 1 } });
    expect((await savedFiles(out)).map((p) => basename(p)).sort()).toEqual(['after.txt', 'before.txt', 'next.txt']);
    expect(t.err.join('\n')).toMatch(/ENAMETOOLONG/);
    // No temp file is left behind in the message directory.
    const dirs = await readdir(join(out, '2024'));
    for (const d of dirs) expect((await readdir(join(out, '2024', d))).some((f) => f.endsWith('.part'))).toBe(false);
  });
});

function* take<T>(it: Iterable<T>, n: number): Generator<T> {
  for (const v of it) {
    if (n-- <= 0) return;
    yield v;
  }
}

describe('attachments export — a lock that cannot be stat-ed (item 3)', () => {
  it('is a distinct abort naming the error code and the lock path, not "already running"', async () => {
    const dir = join(await tempOut(), '.export-state');
    await mkdir(dir, { recursive: true });
    await writeFile(join(dir, 'run.lock'), JSON.stringify({ pid: process.ppid, hostname: hostname(), startedAt: 'x' }));
    hooks.stat = (p) => {
      if (p.endsWith('run.lock')) throw errno('EACCES');
    };
    const error = await acquireLock(dir).then(() => undefined, (e: unknown) => e);
    expect(error).toBeInstanceOf(AbortRun);
    expect((error as AbortRun).exitCode).toBe(1);
    expect((error as AbortRun).reason).toMatch(/EACCES/);
    expect((error as AbortRun).reason).toContain(join(dir, 'run.lock'));
    expect((error as AbortRun).reason).not.toMatch(/already running/);
  });

  it('a holder whose lock briefly cannot be stat-ed keeps running', async () => {
    const dir = join(await tempOut(), '.export-state');
    await mkdir(dir, { recursive: true });
    const lock = await acquireLock(dir);
    hooks.stat = (p) => {
      if (p.endsWith('run.lock')) throw errno('EACCES');
    };
    await expect(lock.check()).resolves.toBeUndefined();
    hooks.stat = undefined;
    await lock.release();
    expect(await readdir(dir)).toEqual([]);
  });
});
