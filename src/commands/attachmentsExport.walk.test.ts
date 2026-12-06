/**
 * `attachments export`: folder scope, exact Graph queries, failure policy at
 * the folder/auth level, --dry-run, and the OUTLOOK_POLICY exemption.
 */

import { readdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { ExportAbortedError } from '../errors.js';
import { attachmentsCommand } from './attachments.js';
import { cleanupTempDirs, exportCtx, parseCsv, tempOut, type FakeMailbox } from './exportTestUtils.js';

cleanupTempDirs();

const one = (id: string, folder: string) => ({ id, attachments: [{ id: `${id}-a`, name: `${folder}.txt`, body: folder }] });

function tree(): FakeMailbox {
  return {
    folders: [
      {
        id: 'F-INBOX', displayName: 'Inbox', wellKnown: 'inbox',
        children: [{ id: 'F-CLIENTS', displayName: 'Clients', children: [{ id: 'F-ACME', displayName: 'Acme' }] }],
      },
      { id: 'F-JUNK', displayName: 'Junk Email', wellKnown: 'junkemail', children: [{ id: 'F-JUNKSUB', displayName: 'Deep' }] },
      { id: 'F-SENT', displayName: 'Sent Items', wellKnown: 'sentitems' },
    ],
    messages: {
      'F-INBOX': [one('m-inbox', 'inbox')],
      'F-ACME': [one('m-acme', 'acme')],
      'F-JUNKSUB': [one('m-junk', 'junk')],
      'F-SENT': [one('m-sent', 'sent')],
    },
  };
}

async function manifest(out: string) {
  return parseCsv(await readFile(join(out, 'attachments-live.csv'), 'utf8'));
}

describe('attachments export — folder walk', () => {
  it('walks every folder recursively and records display paths', async () => {
    const out = await tempOut();
    const t = exportCtx(['--out', out], tree());
    await attachmentsCommand.handler(t.ctx);
    const rows = await manifest(out);
    expect(rows.map((r) => r.folder).sort()).toEqual(['Inbox', 'Inbox/Clients/Acme', 'Junk Email/Deep', 'Sent Items']);
    expect(rows.every((r) => r.status === 'saved')).toBe(true);
  });

  it('--folder restricts to that folder and its descendants', async () => {
    const out = await tempOut();
    const t = exportCtx(['--out', out, '--folder', 'inbox'], tree());
    await attachmentsCommand.handler(t.ctx);
    expect((await manifest(out)).map((r) => r.folder).sort()).toEqual(['Inbox', 'Inbox/Clients/Acme']);
    expect(t.calls.some((c) => c.path === '/me/mailFolders/inbox')).toBe(true);
  });

  it('--skip-folder skips well-known names and ids with their descendants', async () => {
    const out = await tempOut();
    const t = exportCtx(['--out', out, '--skip-folder', 'junkemail,F-CLIENTS'], tree());
    await attachmentsCommand.handler(t.ctx);
    expect((await manifest(out)).map((r) => r.folder).sort()).toEqual(['Inbox', 'Sent Items']);
    expect(t.calls.some((c) => c.path.startsWith('/me/mailFolders/F-JUNK/'))).toBe(false);
    expect(t.calls.some((c) => c.path.startsWith('/me/mailFolders/F-ACME'))).toBe(false);
  });
});

describe('attachments export — Graph queries', () => {
  it('lists messages with hasAttachments filter, exact $select, and no $orderby', async () => {
    const out = await tempOut();
    const t = exportCtx(['--out', out, '--folder', 'sentitems'], tree());
    await attachmentsCommand.handler(t.ctx);
    const call = t.calls.find((c) => c.path === '/me/mailFolders/F-SENT/messages');
    expect(call?.query).toContain('$filter=hasAttachments eq true&');
    expect(call?.query).toContain('$select=id,subject,from,receivedDateTime,internetMessageId');
    expect(call?.query).not.toContain('orderby');
  });

  it('adds receivedDateTime ge/lt for --since/--before', async () => {
    const out = await tempOut();
    const t = exportCtx(['--out', out, '--folder', 'sentitems', '--since', '2020-01-01', '--before', '2021-06-30T12:00:00Z'], tree());
    await attachmentsCommand.handler(t.ctx);
    const call = t.calls.find((c) => c.path === '/me/mailFolders/F-SENT/messages');
    expect(call?.query).toContain(
      '$filter=hasAttachments eq true and receivedDateTime ge 2020-01-01T00:00:00Z and receivedDateTime lt 2021-06-30T12:00:00Z',
    );
  });

  it('lists attachment metadata only and downloads via /$value', async () => {
    const out = await tempOut();
    const t = exportCtx(['--out', out, '--folder', 'sentitems'], tree());
    await attachmentsCommand.handler(t.ctx);
    const list = t.calls.find((c) => c.path === '/me/messages/m-sent/attachments');
    expect(list?.query).toBe('$select=id,name,contentType,size,isInline');
    expect(t.calls.some((c) => c.path === '/me/messages/m-sent/attachments/m-sent-a/$value')).toBe(true);
  });

  it('rejects an unparseable --since', async () => {
    const t = exportCtx(['--out', await tempOut(), '--since', 'yesterday'], tree());
    await expect(attachmentsCommand.handler(t.ctx)).rejects.toMatchObject({ exitCode: 2 });
  });

  it('--max-messages caps messages processed', async () => {
    const out = await tempOut();
    const t = exportCtx(['--out', out, '--max-messages', '2', '--json'], tree());
    await attachmentsCommand.handler(t.ctx);
    const summary = JSON.parse(t.out.join('\n'));
    expect(summary.messages.processed).toBe(2);
    expect(await manifest(out)).toHaveLength(2);
  });
});

describe('attachments export — failure policy', () => {
  it('an unlistable folder is reported and the run continues', async () => {
    const out = await tempOut();
    const box = tree();
    box.failPaths = { '/me/mailFolders/F-INBOX/messages': 500, '/me/mailFolders/F-JUNK/childFolders': 500 };
    const t = exportCtx(['--out', out, '--json'], box);
    await attachmentsCommand.handler(t.ctx);
    const summary = JSON.parse(t.out.join('\n'));
    expect(summary.folders.failed.map((f: { path: string }) => f.path).sort()).toEqual(['Inbox', 'Junk Email']);
    expect((await manifest(out)).map((r) => r.folder).sort()).toEqual(['Inbox/Clients/Acme', 'Sent Items']);
    expect(summary.aborted).toBeNull();
  });

  it('authentication failure aborts at once with exit 3 and prints the summary', async () => {
    const out = await tempOut();
    const box = tree();
    box.failPaths = { '/me/messages/m-inbox/attachments': 401 };
    const t = exportCtx(['--out', out, '--json'], box);
    const error = await attachmentsCommand.handler(t.ctx).catch((e: unknown) => e);
    expect(error).toBeInstanceOf(ExportAbortedError);
    expect((error as ExportAbortedError).exitCode).toBe(3);
    const summary = JSON.parse(t.out.join('\n'));
    expect(summary.aborted.reason).toMatch(/authentication/);
    expect(summary.messages.processed).toBe(1);
    expect(t.calls.some((c) => c.path.includes('m-acme'))).toBe(false);
  });

  it('auth failure during the folder walk also aborts with exit 3', async () => {
    const box = tree();
    box.failPaths = { '/me/mailFolders': 401 };
    const t = exportCtx(['--out', await tempOut()], box);
    await expect(attachmentsCommand.handler(t.ctx)).rejects.toMatchObject({ exitCode: 3 });
    expect(t.out.join('\n')).toContain('ABORTED');
  });
});

describe('attachments export --dry-run', () => {
  it('counts messages per folder and writes nothing, not even --out', async () => {
    const parent = await tempOut();
    const out = join(parent, 'never', 'created');
    const t = exportCtx(['--out', out, '--dry-run', '--json'], tree());
    await attachmentsCommand.handler(t.ctx);
    const plan = JSON.parse(t.out.join('\n'));
    expect(plan.dryRun).toBe(true);
    expect(plan.totalMessages).toBe(4);
    expect(plan.folders).toContainEqual({ folder: 'Inbox/Clients/Acme', messagesWithAttachments: 1 });
    expect(await readdir(parent)).toEqual([]);
    expect(t.calls.some((c) => c.path.includes('/attachments'))).toBe(false);
  });
});

describe('attachments export --dry-run auth', () => {
  it('maps an auth failure to exit 3', async () => {
    const box = tree();
    box.failPaths = { '/me/mailFolders': 401 };
    const t = exportCtx(['--out', await tempOut(), '--dry-run'], box);
    await expect(attachmentsCommand.handler(t.ctx)).rejects.toMatchObject({ exitCode: 3 });
  });
});

describe('attachments export under OUTLOOK_POLICY', () => {
  it('is not refused by a policy of {"allowCommands": []}', async () => {
    const out = await tempOut();
    const policy = join(await tempOut(), 'policy.json');
    await writeFile(policy, JSON.stringify({ allowCommands: [] }));
    const t = exportCtx(['--out', out, '--folder', 'sentitems'], tree(), { OUTLOOK_POLICY: policy });
    await attachmentsCommand.handler(t.ctx);
    expect(await readFile(join(out, '2024', '2024-03-05_L' + (await manifest(out))[0]?.message_key, 'sent.txt'), 'utf8')).toBe('sent');
  });
});
