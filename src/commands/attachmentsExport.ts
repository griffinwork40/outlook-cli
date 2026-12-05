/**
 * `outlook attachments export` — pull every attachment out of the mailbox in
 * one resumable run. See README "Bulk attachment export" for the contract.
 *
 * Every Graph call here is a GET, so like `attachments download` this never
 * goes through guardMutation and an OUTLOOK_POLICY of `{"allowCommands": []}`
 * does not refuse it. `--dry-run` is honored directly: it walks and counts
 * but writes nothing, not even the --out directory.
 */

import { mkdir } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { emit, type CommandContext } from '../command.js';
import { ExportAbortedError, UsageError } from '../errors.js';
import { pageItems } from '../paginate.js';
import { Manifest, MANIFEST_NAME } from './exportCsv.js';
import { errorText, isAuthError, resolveSkipIds, walkFolders, type WalkResult } from './exportFolders.js';
import { AbortRun, Exporter, newCounts, type ExportCounts } from './exportRun.js';
import { ExportState } from './exportState.js';

export const EXPORT_USAGE =
  'outlook attachments export --out <dir> [--folder <name|id>] [--skip-folder <name|id>[,<name|id>...]] ' +
  '[--since <ISO date>] [--before <ISO date>] [--include-inline] [--max-messages <n>] ' +
  '[--max-consecutive-failures <n>] [--dry-run] [--json]';

function isoDate(ctx: CommandContext, flag: string): string | undefined {
  const raw = ctx.args.str(flag);
  if (raw === undefined) {
    if (ctx.args.has(flag)) throw new UsageError(`--${flag} requires an ISO date`);
    return undefined;
  }
  const t = Date.parse(raw);
  if (Number.isNaN(t)) throw new UsageError(`--${flag} expects an ISO date (e.g. 2024-01-31), got "${raw}"`);
  return new Date(t).toISOString().replace(/\.000Z$/, 'Z');
}

function positiveInt(ctx: CommandContext, flag: string): number | undefined {
  const n = ctx.args.num(flag);
  if (n === undefined) return undefined;
  if (!Number.isInteger(n) || n < 1) throw new UsageError(`--${flag} must be a positive integer`);
  return n;
}

/** `$filter` for the per-folder message listing. No `$orderby` (InefficientFilter, see list.ts). */
export function messageFilter(since?: string, before?: string): string {
  const parts = ['hasAttachments eq true'];
  if (since !== undefined) parts.push(`receivedDateTime ge ${since}`);
  if (before !== undefined) parts.push(`receivedDateTime lt ${before}`);
  return parts.join(' and ');
}

function skipList(ctx: CommandContext): string[] {
  return ctx.args
    .strAll('skip-folder')
    .flatMap((v) => v.split(','))
    .map((v) => v.trim())
    .filter((v) => v !== '');
}

async function walk(ctx: CommandContext): Promise<WalkResult> {
  const skip = await resolveSkipIds(ctx.client, skipList(ctx));
  const root = ctx.args.str('folder');
  if (ctx.args.has('folder') && root === undefined) throw new UsageError('--folder requires a folder name or id');
  return walkFolders(ctx.client, { ...(root === undefined ? {} : { root }), skip });
}

export async function exportHandler(ctx: CommandContext): Promise<void> {
  for (const flag of ['force', 'all']) {
    if (ctx.args.has(flag)) throw new UsageError(`attachments export does not accept --${flag}: it never overwrites and always exports everything in scope`);
  }
  const out = ctx.args.str('out');
  if (out === undefined) throw new UsageError(`Missing required flag: --out\n\nUsage: ${EXPORT_USAGE}`);
  const outDir = resolve(out);
  const since = isoDate(ctx, 'since');
  const before = isoDate(ctx, 'before');
  const maxMessages = positiveInt(ctx, 'max-messages');
  const maxConsecutiveFailures = positiveInt(ctx, 'max-consecutive-failures') ?? 25;
  const filter = messageFilter(since, before);

  if (ctx.dryRun) return dryRun(ctx, outDir, filter);

  const counts = newCounts();
  let walked: WalkResult;
  try {
    walked = await walk(ctx);
  } catch (error) {
    if (!isAuthError(error)) throw error;
    return finish(ctx, outDir, counts, new AbortRun(`authentication failed: ${errorText(error)}`, 3));
  }

  await mkdir(outDir, { recursive: true });
  const manifest = new Manifest(join(outDir, MANIFEST_NAME));
  await manifest.open();
  const state = await ExportState.load(outDir);
  const exporter = new Exporter(
    ctx,
    { outDir, includeInline: ctx.args.bool('include-inline'), maxConsecutiveFailures, filter, ...(maxMessages === undefined ? {} : { maxMessages }) },
    manifest,
    state,
  );

  let aborted: AbortRun | undefined;
  try {
    for (const folder of walked.folders) {
      if (exporter.capped) break;
      await exporter.exportFolder(folder);
    }
  } catch (error) {
    if (!(error instanceof AbortRun)) throw error;
    aborted = error;
  }
  const c = exporter.counts;
  c.foldersFailed.unshift(...walked.failed.map((f) => ({ path: f.path, error: f.error })));
  return finish(ctx, outDir, c, aborted);
}

function finish(ctx: CommandContext, outDir: string, c: ExportCounts, aborted?: AbortRun): void {
  const summary = {
    outDir,
    manifest: join(outDir, MANIFEST_NAME),
    folders: { walked: c.foldersWalked, failed: c.foldersFailed },
    messages: { seen: c.messagesSeen, alreadyDone: c.messagesAlreadyDone, processed: c.messagesProcessed },
    attachments: {
      saved: c.saved,
      alreadySaved: c.alreadySaved,
      skippedInline: c.skippedInline,
      skippedLink: c.skippedLink,
      failed: c.failed,
    },
    bytesSaved: c.bytesSaved,
    aborted: aborted === undefined ? null : { reason: aborted.reason },
  };
  emit(ctx, summary, () => renderSummary(summary, c));
  if (aborted !== undefined) throw new ExportAbortedError(aborted.reason, aborted.exitCode);
}

function renderSummary(s: { outDir: string; manifest: string; aborted: { reason: string } | null }, c: ExportCounts): string {
  const lines = [
    s.aborted ? `Export ABORTED: ${s.aborted.reason}` : 'Export complete.',
    `  out dir:      ${s.outDir}`,
    `  manifest:     ${s.manifest}`,
    `  folders:      ${c.foldersWalked} walked, ${c.foldersFailed.length} failed`,
    ...c.foldersFailed.map((f) => `    failed: ${f.path} — ${f.error}`),
    `  messages:     ${c.messagesSeen} seen, ${c.messagesAlreadyDone} already done, ${c.messagesProcessed} processed`,
    `  attachments:  ${c.saved} saved, ${c.alreadySaved} already saved, ${c.skippedInline} skipped-inline, ` +
      `${c.skippedLink} skipped-link, ${c.failed} failed`,
    `  bytes saved:  ${c.bytesSaved}`,
  ];
  if (!s.aborted && c.saved === 0 && c.failed === 0) lines.push('', 'Nothing new to save.');
  if (s.aborted) lines.push('', 'Rerun the same command to resume where it stopped.');
  return lines.join('\n');
}

/** Walk and count only; touches nothing on disk. */
async function dryRun(ctx: CommandContext, outDir: string, filter: string): Promise<void> {
  try {
    await dryRunPlan(ctx, outDir, filter);
  } catch (error) {
    if (!isAuthError(error)) throw error;
    throw new ExportAbortedError(`authentication failed: ${errorText(error)}`, 3);
  }
}

async function dryRunPlan(ctx: CommandContext, outDir: string, filter: string): Promise<void> {
  const walked = await walk(ctx);
  const plan: { folder: string; messagesWithAttachments: number | null; error?: string }[] = [];
  for (const folder of walked.folders) {
    let n = 0;
    try {
      const url = `/me/mailFolders/${encodeURIComponent(folder.id)}/messages`;
      for await (const _m of pageItems(ctx.client, url, { $filter: filter, $select: 'id', $top: 1000 })) n += 1;
      plan.push({ folder: folder.path, messagesWithAttachments: n });
    } catch (error) {
      if (isAuthError(error)) throw error;
      plan.push({ folder: folder.path, messagesWithAttachments: null, error: errorText(error) });
    }
  }
  const total = plan.reduce((sum, p) => sum + (p.messagesWithAttachments ?? 0), 0);
  const failed = walked.failed.map((f) => ({ path: f.path, error: f.error }));
  emit(ctx, { dryRun: true, outDir, filter, folders: plan, foldersFailed: failed, totalMessages: total }, () =>
    [
      'DRY RUN — nothing was written. Messages with attachments per folder:',
      '',
      ...plan.map((p) => `  ${String(p.messagesWithAttachments ?? 'ERR').padStart(7)}  ${p.folder}${p.error ? ` — ${p.error}` : ''}`),
      ...failed.map((f) => `  (could not list children of ${f.path}: ${f.error})`),
      '',
      `  total: ${total} messages in ${plan.length} folders -> ${outDir}`,
    ].join('\n'),
  );
}
