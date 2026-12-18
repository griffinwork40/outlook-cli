/**
 * `attachments export`: Mark-of-the-Web is applied to the temp file before it
 * becomes visible at its final name, so a kill after placement can never leave
 * an untagged attacker file that a rerun then skips forever.
 */

import { access, readdir } from 'node:fs/promises';
import { basename, dirname, join } from 'node:path';
import { describe, expect, it, vi } from 'vitest';
import { attachmentsCommand } from './attachments.js';
import { cleanupTempDirs, exportCtx, tempOut } from './exportTestUtils.js';

const seen = vi.hoisted(() => [] as { name: string; finalExists: boolean; dir: string[] }[]);

vi.mock('./exportFiles.js', async (importOriginal) => {
  const real = await importOriginal<typeof import('./exportFiles.js')>();
  return {
    ...real,
    markOfTheWeb: async (path: string) => {
      const dir = dirname(path);
      const finalExists = await access(join(dir, 'a.exe')).then(() => true, () => false);
      seen.push({ name: basename(path), finalExists, dir: await readdir(dir) });
      return true;
    },
  };
});

cleanupTempDirs();

describe('attachments export — Mark-of-the-Web ordering', () => {
  it('tags the temp file before placement, never the final name after the records', async () => {
    const out = await tempOut();
    const t = exportCtx(['--out', out, '--json'], {
      folders: [{ id: 'F1', displayName: 'Inbox', wellKnown: 'inbox' }],
      messages: { F1: [{ id: 'M1', attachments: [{ id: 'a', name: 'a.exe', body: 'MZ' }] }] },
    });
    await attachmentsCommand.handler(t.ctx);
    expect(seen).toHaveLength(1);
    expect(seen[0]?.name).toMatch(/^\.export-[0-9a-f]+\.part$/);
    expect(seen[0]?.finalExists).toBe(false);
  });
});
