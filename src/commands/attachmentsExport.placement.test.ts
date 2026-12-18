/**
 * `attachments export`: a kill between "temp complete" and "state record
 * written" converges to one file and one saved row without relying on a
 * byte-identical re-download, and the no-hard-link fallback never leaves a
 * partial file at a final name.
 */

import { readdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { describe, expect, it, vi } from 'vitest';
import { attachmentsCommand } from './attachments.js';
import { placeNoClobber } from './exportFiles.js';
import { messageKey } from './exportLayout.js';
import { cleanupTempDirs, exportCtx, parseCsv, tempOut, type FakeMailbox } from './exportTestUtils.js';

const knobs = vi.hoisted(() => ({ killAfterPlace: false, noLinks: false }));

vi.mock('node:fs/promises', async (importOriginal) => {
  const real = await importOriginal<typeof import('node:fs/promises')>();
  const fail = (code: string) => Object.assign(new Error(code), { code });
  return {
    ...real,
    link: async (a: string, b: string) => {
      if (knobs.noLinks) throw fail('EPERM');
      return real.link(a, b);
    },
    copyFile: async (_a: string, b: string) => {
      await real.writeFile(b, 'PARTIAL'); // a copy killed by a full disk
      throw fail('ENOSPC');
    },
  };
});

vi.mock('./exportFiles.js', async (importOriginal) => {
  const real = await importOriginal<typeof import('./exportFiles.js')>();
  return {
    ...real,
    placeNoClobber: async (temp: string, dest: string) => {
      const placed = await real.placeNoClobber(temp, dest);
      if (placed && knobs.killAfterPlace) throw new Error('simulated kill right after placement');
      return placed;
    },
  };
});

cleanupTempDirs();

function mailbox(body: string): FakeMailbox {
  return {
    folders: [{ id: 'F1', displayName: 'Inbox', wellKnown: 'inbox' }],
    messages: { F1: [{ id: 'M1', attachments: [{ id: 'i1', name: 'Fwd', type: 'item', body, valueType: 'message/rfc822' }] }] },
  };
}

async function run(out: string, box: FakeMailbox) {
  const t = exportCtx(['--out', out, '--json'], box);
  const error = await attachmentsCommand.handler(t.ctx).then(() => undefined, (e: unknown) => e);
  return { t, error, summary: JSON.parse(t.out.join('\n')) };
}

const msgDir = (out: string) => join(out, '2024', `2024-03-05_L${messageKey('M1')}`);

describe('attachments export — placement intents', () => {
  it('a file placed by a killed run is adopted even when the re-download renders differently', async () => {
    const out = await tempOut();
    knobs.killAfterPlace = true;
    const first = await run(out, mailbox('From: a\r\n\r\nrender one'));
    knobs.killAfterPlace = false;
    expect((first.error as { exitCode: number }).exitCode).toBe(1);
    expect(await readdir(msgDir(out))).toEqual(['Fwd.eml']);

    const second = await run(out, mailbox('From: a\r\n\r\nrender TWO, not byte-identical'));
    expect(second.summary).toMatchObject({ complete: true, attachments: { saved: 0, failed: 0 } });
    expect(second.t.calls.some((c) => c.path.endsWith('/$value'))).toBe(false);
    expect(await readdir(msgDir(out))).toEqual(['Fwd.eml']);
    expect(await readFile(join(msgDir(out), 'Fwd.eml'), 'utf8')).toBe('From: a\r\n\r\nrender one');
    const rows = parseCsv(await readFile(join(out, 'attachments-live.csv'), 'utf8'));
    expect(rows.filter((r) => r.status === 'saved').map((r) => r.attachment_id)).toEqual(['i1']);
    expect(await readFile(join(out, '.export-state', 'placements.jsonl'), 'utf8')).toBe('');
  });

  it('an intent whose final name holds someone else\'s file adopts nothing and the attachment is downloaded again', async () => {
    const out = await tempOut();
    knobs.killAfterPlace = true;
    await run(out, mailbox('mine'));
    knobs.killAfterPlace = false;
    await writeFile(join(msgDir(out), 'Fwd.eml'), 'replaced by a human');
    const second = await run(out, mailbox('mine'));
    expect(second.summary.attachments.saved).toBe(1);
    expect((await readdir(msgDir(out))).sort()).toEqual(['Fwd (2).eml', 'Fwd.eml']);
  });

  it('without hard links, placement renames (never copies) and still refuses an existing name', async () => {
    knobs.noLinks = true;
    try {
      const dir = await tempOut();
      await writeFile(join(dir, 'temp'), 'whole file');
      await writeFile(join(dir, 'taken'), 'theirs');
      expect(await placeNoClobber(join(dir, 'temp'), join(dir, 'taken'))).toBe(false);
      expect(await readFile(join(dir, 'taken'), 'utf8')).toBe('theirs');
      expect(await placeNoClobber(join(dir, 'temp'), join(dir, 'free'))).toBe(true);
      expect(await readFile(join(dir, 'free'), 'utf8')).toBe('whole file');
      expect((await readdir(dir)).sort()).toEqual(['free', 'taken']);

      const out = await tempOut();
      const r = await run(out, mailbox('From: a\r\n\r\nbody'));
      expect(r.summary.complete).toBe(true);
      expect(await readFile(join(msgDir(out), 'Fwd.eml'), 'utf8')).toBe('From: a\r\n\r\nbody');
    } finally {
      knobs.noLinks = false;
    }
  });
});

