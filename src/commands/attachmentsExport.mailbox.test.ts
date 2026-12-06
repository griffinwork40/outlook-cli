/**
 * `attachments export` binds `--out` to one mailbox: the first run records
 * the Inbox id under `.export-state/`, a later run under another mailbox
 * aborts before the manifest, the state or any download is touched.
 */

import { mkdir, readdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import type { ResolvedAccount } from '../accounts.js';
import type { ExportAbortedError } from '../errors.js';
import { attachmentsCommand } from './attachments.js';
import { MAILBOX_RECORD } from './attachmentsExport.js';
import { cleanupTempDirs, exportCtx, tempOut, type FakeMailbox } from './exportTestUtils.js';

cleanupTempDirs();

const mailbox = (inboxId: string, name = 'one.txt'): FakeMailbox => ({
  folders: [{ id: inboxId, displayName: 'Inbox', wellKnown: 'inbox' }],
  messages: { [inboxId]: [{ id: `M-${inboxId}`, attachments: [{ id: 'a1', name, body: inboxId }] }] },
});

async function runJson(out: string, box: FakeMailbox, extra: string[] = [], account?: ResolvedAccount) {
  const t = exportCtx(['--out', out, '--json', ...extra], box);
  if (account !== undefined) t.ctx.account = account;
  const error = await attachmentsCommand.handler(t.ctx).then(() => undefined, (e: unknown) => e);
  return { t, error: error as ExportAbortedError | undefined, summary: JSON.parse(t.out.join('\n')) };
}

const record = (out: string) => join(out, '.export-state', MAILBOX_RECORD);
const manifest = (out: string) => readFile(join(out, 'attachments-live.csv'), 'utf8');
const work: ResolvedAccount = { name: 'work', path: '/w.json', source: 'flag' };
const personal: ResolvedAccount = { name: 'personal', path: '/p.json', source: 'env' };

describe('attachments export — mailbox binding', () => {
  it('records the mailbox, and a run as another mailbox aborts before any download, row or lock leak', async () => {
    const out = await tempOut();
    const first = await runJson(out, mailbox('INBOX-A'), [], work);
    expect(first.summary.complete).toBe(true);
    expect(JSON.parse(await readFile(record(out), 'utf8'))).toEqual({ inboxId: 'INBOX-A', account: 'work' });
    const rows = await manifest(out);

    const second = await runJson(out, mailbox('INBOX-B', 'two.txt'), [], personal);
    expect(second.error?.exitCode).toBe(1);
    expect(second.summary.aborted.reason).toMatch(/another mailbox/);
    expect(second.summary.aborted.reason).toMatch(/"work", inbox INBOX-A/);
    expect(second.summary.aborted.reason).toMatch(/"personal", inbox INBOX-B/);
    expect(second.t.calls.some((c) => c.path.includes('/messages'))).toBe(false);
    expect(await manifest(out)).toBe(rows);
    expect(await readdir(join(out, '.export-state'))).not.toContain('run.lock');
    expect(JSON.parse(await readFile(record(out), 'utf8')).inboxId).toBe('INBOX-A');
  });

  it('the same mailbox resumes even when the account label differs (labels are not compared)', async () => {
    const out = await tempOut();
    await runJson(out, mailbox('INBOX-A'), [], work);
    const again = await runJson(out, mailbox('INBOX-A'));
    expect(again.error).toBeUndefined();
    expect(again.summary.complete).toBe(true);
  });

  it('a state directory from before the record existed adopts the current mailbox', async () => {
    const out = await tempOut();
    await mkdir(join(out, '.export-state'), { recursive: true });
    const run = await runJson(out, mailbox('INBOX-A'));
    expect(run.summary.complete).toBe(true);
    expect(JSON.parse(await readFile(record(out), 'utf8'))).toEqual({ inboxId: 'INBOX-A', account: 'default' });
  });

  it('--dry-run writes no record', async () => {
    const out = await tempOut();
    await runJson(out, mailbox('INBOX-A'), ['--dry-run']);
    await expect(readdir(out)).resolves.toEqual([]);
  });

  it.each([
    [500, 1, /could not identify the mailbox/],
    [401, 3, /authentication failed/],
  ])('an Inbox lookup failing with %i aborts (exit %i) before anything is written', async (status, exit, reason) => {
    const out = await tempOut();
    const box = { ...mailbox('INBOX-A'), inboxId: 'INBOX-A', failPaths: { '/me/mailFolders/inbox': status } };
    const run = await runJson(out, box, ['--folder', 'INBOX-A']);
    expect(run.error?.exitCode).toBe(exit);
    expect(run.summary.aborted.reason).toMatch(reason);
    expect(await readdir(join(out, '.export-state'))).toEqual([]);
    expect(await readdir(out)).toEqual(['.export-state']);
    expect(run.t.calls.some((c) => c.path.includes('/messages'))).toBe(false);
  });

  it.each([['empty', ''], ['whitespace-only', ' \n\t\n']])('a torn (%s) record is adopted like a missing one', async (_, body) => {
    const out = await tempOut();
    await mkdir(join(out, '.export-state'), { recursive: true });
    await writeFile(record(out), body);
    const run = await runJson(out, mailbox('INBOX-A'));
    expect(run.error).toBeUndefined();
    expect(run.summary.complete).toBe(true);
    expect(JSON.parse(await readFile(record(out), 'utf8'))).toEqual({ inboxId: 'INBOX-A', account: 'default' });
  });

  it.each([['{}'], ['garbage{']])('a record with content but no inboxId (%s) still aborts', async (body) => {
    const out = await tempOut();
    await mkdir(join(out, '.export-state'), { recursive: true });
    await writeFile(record(out), body);
    const run = await runJson(out, mailbox('INBOX-A'));
    expect(run.error?.exitCode).toBe(1);
    expect(run.summary.aborted.reason).toMatch(/unreadable mailbox record/);
    expect(run.t.calls.some((c) => c.path.includes('/messages'))).toBe(false);
  });
});
