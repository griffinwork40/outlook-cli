/**
 * `attachments export`: what the caller sees — exit codes, `complete`,
 * stderr lines — plus Mark-of-the-Web, bidi names and item extensions.
 */

import { mkdir, readdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { ExportAbortedError } from '../errors.js';
import { sanitizeFilename } from '../safeFilename.js';
import { attachmentsCommand } from './attachments.js';
import { markOfTheWeb, ZONE_IDENTIFIER } from './exportFiles.js';
import { itemExtension, messageKey } from './exportLayout.js';
import { cleanupTempDirs, exportCtx, parseCsv, tempOut, type FakeAttachment, type FakeMailbox } from './exportTestUtils.js';

cleanupTempDirs();

function box(attachments: FakeAttachment[]): FakeMailbox {
  return {
    folders: [
      { id: 'F1', displayName: 'Inbox', wellKnown: 'inbox' },
      { id: 'F-JUNK', displayName: 'Junk Email', wellKnown: 'junkemail' },
    ],
    messages: { F1: [{ id: 'M1', attachments }], 'F-JUNK': [{ id: 'MJ', attachments: [{ id: 'j', name: 'spam.exe', body: 'x' }] }] },
  };
}

async function runJson(b: FakeMailbox, extra: string[] = [], out?: string) {
  const dir = out ?? (await tempOut());
  const t = exportCtx(['--out', dir, '--json', ...extra], b);
  const error = await attachmentsCommand.handler(t.ctx).then(() => undefined, (e: unknown) => e);
  return { out: dir, t, error, summary: JSON.parse(t.out.join('\n')) };
}

const exitOf = (e: unknown) => (e as ExportAbortedError | undefined)?.exitCode;

describe('attachments export — total read failure', () => {
  it('root listing failure is an abort (exit 1) naming the failure, not "Nothing new to save."', async () => {
    const b = box([]);
    b.failPaths = { '/me/mailFolders': 500 };
    const out = await tempOut();
    const t = exportCtx(['--out', out], b);
    const error = await attachmentsCommand.handler(t.ctx).catch((e: unknown) => e);
    expect(exitOf(error)).toBe(1);
    const text = t.out.join('\n');
    expect(text).toMatch(/ABORTED: could not read any folder \(\(mailbox root\): /);
    expect(text).not.toContain('Nothing new to save.');
  });

  it('an unfetchable --folder is an abort with complete:false', async () => {
    const { error, summary } = await runJson(box([]), ['--folder', 'NOPE']);
    expect(exitOf(error)).toBe(1);
    expect(summary.complete).toBe(false);
    expect(summary.aborted.reason).toContain('NOPE');
  });

  it('complete is true only when nothing failed; failures print an Incomplete line', async () => {
    const ok = await runJson(box([{ id: 'a', name: 'a.txt', body: 'a' }]));
    expect(ok.summary.complete).toBe(true);
    const b = box([{ id: 'a', name: 'a.txt', body: 'a' }]);
    b.failPaths = { '/attachments/a/$value': 500 };
    const out = await tempOut();
    const t = exportCtx(['--out', out], b);
    await attachmentsCommand.handler(t.ctx);
    expect(t.out.join('\n')).toContain('Incomplete: 1 attachment(s) failed, 0 folder(s) could not be read.');
    const capped = await runJson(box([{ id: 'a', name: 'a.txt', body: 'a' }]), ['--max-messages', '1']);
    expect(capped.summary).toMatchObject({ complete: false, capped: true });
  });
});

describe('attachments export — --skip-folder', () => {
  it('an entry that cannot be resolved aborts before anything is exported', async () => {
    const b = box([{ id: 'a', name: 'a.txt', body: 'a' }]);
    b.failPaths = { '/me/mailFolders/junkemail': 503 };
    const { error, summary, t, out } = await runJson(b, ['--skip-folder', 'junkemail']);
    expect(exitOf(error)).toBe(1);
    expect(summary.aborted.reason).toMatch(/--skip-folder "junkemail" could not be resolved/);
    expect(t.calls.some((c) => c.path.includes('/messages'))).toBe(false);
    expect(await readdir(out)).toEqual([]);
  });

  it('an unknown id is refused too', async () => {
    const { error, summary } = await runJson(box([]), ['--skip-folder', 'F-TYPO']);
    expect(exitOf(error)).toBe(1);
    expect(summary.aborted.reason).toContain('F-TYPO');
  });
});

describe('attachments export — per-attachment failures and stderr', () => {
  it.each([[403], [404], [429]])('a %i on one attachment does not stop its siblings', async (status) => {
    const b = box([{ id: 'a', name: 'a.txt', body: 'a' }, { id: 'b', name: 'b.txt', body: 'b' }]);
    b.failPaths = { '/attachments/a/$value': status };
    const { summary, error, t } = await runJson(b, ['--skip-folder', 'junkemail']);
    expect(error).toBeUndefined();
    expect(summary.attachments).toMatchObject({ saved: 1, failed: 1 });
    const line = t.err.find((l) => l.startsWith('export: failed attachment'));
    expect(line).toContain(messageKey('M1'));
    expect(line).not.toContain('a.txt');
  });

  it('a body that errors partway leaves no temp file and records a failure', async () => {
    const { summary, out } = await runJson(box([{ id: 'a', name: 'a.txt', body: 'abcdef', streamError: true }]));
    expect(summary.attachments.failed).toBe(1);
    const dir = join(out, '2024', `2024-03-05_L${messageKey('M1')}`);
    expect(await readdir(dir)).toEqual([]);
    const rows = parseCsv(await readFile(join(out, 'attachments-live.csv'), 'utf8'));
    expect(rows.find((r) => r.attachment_id === 'a')?.status).toBe('failed');
  });

  it('prints a stderr line per unreadable folder and a progress line every 50 messages', async () => {
    const msgs = Array.from({ length: 50 }, (_, i) => ({ id: `M${i}`, attachments: [] }));
    const b: FakeMailbox = {
      folders: [{ id: 'F1', displayName: 'Inbox' }, { id: 'F2', displayName: 'Broken' }],
      messages: { F1: msgs },
      failPaths: { '/me/mailFolders/F2/messages': 500 },
    };
    const { t } = await runJson(b);
    expect(t.err).toContain('export: 50 messages seen, 0 saved, 0 failed (Inbox)');
    expect(t.err.some((l) => l.startsWith('export: could not read folder Broken:'))).toBe(true);
  });

  it('a skip resets the consecutive-failure streak', async () => {
    const atts: FakeAttachment[] = [
      { id: 'x1', name: 'x1.txt' }, { id: 'l', name: 'link', type: 'reference' }, { id: 'x2', name: 'x2.txt' },
    ];
    const b = box(atts);
    b.failPaths = { '/$value': 500 };
    const { error, summary } = await runJson(b, ['--max-consecutive-failures', '2', '--skip-folder', 'junkemail']);
    expect(error).toBeUndefined();
    expect(summary.attachments).toMatchObject({ failed: 2, skippedLink: 1 });
  });

  it.each(['force', 'all'])('refuses --%s', async (flag) => {
    const t = exportCtx(['--out', await tempOut(), `--${flag}`], box([]));
    await expect(attachmentsCommand.handler(t.ctx)).rejects.toMatchObject({ exitCode: 2 });
  });
});

describe('attachments export — Mark-of-the-Web and names', () => {
  it('writes the Zone.Identifier stream on win32 only', async () => {
    const dir = await tempOut();
    const file = join(dir, 'f.exe');
    await writeFile(file, 'x');
    expect(await markOfTheWeb(file, 'darwin')).toBe(false);
    expect(await readdir(dir)).toEqual(['f.exe']);
    expect(await markOfTheWeb(file, 'win32')).toBe(true); // POSIX: lands as a sibling file named f.exe:Zone.Identifier
    expect(await readFile(`${file}:Zone.Identifier`, 'utf8')).toBe('[ZoneTransfer]\r\nZoneId=3\r\n');
    expect(ZONE_IDENTIFIER).toBe('[ZoneTransfer]\r\nZoneId=3\r\n');
    expect(await markOfTheWeb(join(dir, 'missing', 'x'), 'win32')).toBe(false);
  });

  it('the export tags each placed file on win32', async () => {
    const real = process.platform;
    Object.defineProperty(process, 'platform', { value: 'win32' });
    try {
      const { out } = await runJson(box([{ id: 'a', name: 'a.exe', body: 'MZ' }]), ['--skip-folder', 'junkemail']);
      const dir = join(out, '2024', `2024-03-05_L${messageKey('M1')}`);
      // The tag goes on the temp file before placement (on NTFS the stream
      // travels with the link/rename); on POSIX it lands as a sibling file.
      const tags = (await readdir(dir)).filter((n) => /^\.export-[0-9a-f]+\.part:Zone\.Identifier$/.test(n));
      expect(tags).toHaveLength(1);
      expect(await readFile(join(dir, tags[0] as string), 'utf8')).toBe(ZONE_IDENTIFIER);
    } finally {
      Object.defineProperty(process, 'platform', { value: real });
    }
  });

  it('strips bidi controls so an .exe cannot pose as a .pdf', () => {
    expect(sanitizeFilename('invoice\u202Efdp.exe', 'f')).toBe('invoicefdp.exe');
    expect(sanitizeFilename('\u2066a\u2069\u200E\u200Fb\u202A\u202B\u202C\u202D.txt', 'f')).toBe('ab.txt');
  });

  it('a hostile bidi name is saved stripped by the export', async () => {
    const { out } = await runJson(box([{ id: 'a', name: 'invoice\u202Efdp.exe', body: 'MZ' }]), ['--skip-folder', 'junkemail']);
    const dir = join(out, '2024', `2024-03-05_L${messageKey('M1')}`);
    expect(await readdir(dir)).toEqual(['invoicefdp.exe']);
  });
});

describe('attachments export — item attachment extension', () => {
  const head = (s: string) => Buffer.from(s);
  it('sniffs the body before trusting Content-Type, and defaults to .eml', () => {
    expect(itemExtension(head('BEGIN:VCARD\r\nVERSION:3.0'), 'application/octet-stream')).toBe('.vcf');
    expect(itemExtension(head('\uFEFFBEGIN:VCALENDAR\r\n'), null)).toBe('.ics');
    expect(itemExtension(head('Received: from x'), 'text/calendar')).toBe('.ics');
    expect(itemExtension(head('Received: from x'), null)).toBe('.eml');
  });

  it('an event with no Content-Type is saved as .ics', async () => {
    const b = box([{ id: 'i', name: 'Meeting', type: 'item', valueType: '', body: 'BEGIN:VCALENDAR\r\nEND:VCALENDAR\r\n' }]);
    const out = await tempOut();
    await mkdir(out, { recursive: true });
    await runJson(b, ['--skip-folder', 'junkemail'], out);
    const dir = join(out, '2024', `2024-03-05_L${messageKey('M1')}`);
    expect(await readdir(dir)).toEqual(['Meeting.ics']);
  });
});
