/**
 * `outlook attachments export` — pull every attachment out of the mailbox in
 * one resumable run. See README "Bulk attachment export" for the contract.
 *
 * Every Graph call here is a GET, so like `attachments download` this never
 * goes through guardMutation and an OUTLOOK_POLICY of `{"allowCommands": []}`
 * does not refuse it. `--dry-run` is honored directly: it walks and counts
 * but writes nothing, not even the --out directory.
 */

import { mkdir, open, readFile, rename } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { emit, type CommandContext } from '../command.js';
import { ExportAbortedError, UsageError } from '../errors.js';
import { pageItems } from '../paginate.js';
import { Manifest, MANIFEST_NAME } from './exportCsv.js';
import { errorText, isAuthError, resolveSkipIds, SkipFolderError, walkFolders, type WalkResult } from './exportFolders.js';
import { AbortRun, local } from './exportFiles.js';
import { resolveIntents } from './exportIntent.js';
import { acquireLock, type RunLock } from './exportLock.js';
import { Exporter, newCounts, type ExportCounts } from './exportRun.js';
import { ExportState, RECONCILE_FIELDS, STATE_DIR } from './exportState.js';
import { renderSummary } from './exportSummary.js';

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

/**
 * `--skip-folder` with no value (`--skip-folder --json`, `--skip-folder=`, an
 * empty shell variable) must not silently export the folder the caller meant
 * to skip: it is a usage error, like `--folder` without a value.
 */
function skipList(ctx: CommandContext): string[] {
  if (!ctx.args.has('skip-folder')) return [];
  const raw = ctx.args.strAll('skip-folder');
  const entries = raw.map((v) => v.split(',').map((x) => x.trim()).filter((x) => x !== ''));
  if (ctx.args.str('skip-folder') === undefined || raw.length === 0 || entries.some((e) => e.length === 0)) {
    throw new UsageError('--skip-folder requires a folder name or id (comma-separated for several)');
  }
  return entries.flat();
}

/** `<out>/.export-state/mailbox.json`: which mailbox this export belongs to. */
export const MAILBOX_RECORD = 'mailbox.json';

interface MailboxRecord {
  inboxId: string;
  account: string;
}

/**
 * Bind the export directory to one mailbox. The Inbox id identifies it (works
 * with mail read scope only, unlike `/me`); the account label is for messages
 * only (`name` is undefined under GRAPH_TOKEN_CACHE). A state directory with
 * no record (made before this check existed) adopts the current mailbox.
 * Runs under the lock, before the manifest is opened or anything is written.
 */
async function bindMailbox(ctx: CommandContext, stateDir: string): Promise<void> {
  const account = ctx.account?.name ?? ctx.account?.source ?? 'default';
  let inboxId: string | undefined;
  try {
    inboxId = (await ctx.client.get<{ id?: string }>('/me/mailFolders/inbox', { $select: 'id' }))?.id;
  } catch (error) {
    if (isAuthError(error)) throw new AbortRun(`authentication failed: ${errorText(error)}`, 3);
    throw new AbortRun(`could not identify the mailbox (Inbox lookup failed: ${errorText(error)}); nothing was exported`, 1);
  }
  if (!inboxId) throw new AbortRun('could not identify the mailbox (Inbox lookup returned no id); nothing was exported', 1);
  const path = join(stateDir, MAILBOX_RECORD);
  const raw = await local(MAILBOX_RECORD, () =>
    readFile(path, 'utf8').catch((e: NodeJS.ErrnoException) => (e.code === 'ENOENT' ? undefined : Promise.reject(e))),
  );
  // An empty record is a write torn by a crash before the data reached disk:
  // treat it as missing rather than blocking every later run.
  if (raw === undefined || raw.trim() === '') {
    const record: MailboxRecord = { inboxId, account };
    await local(MAILBOX_RECORD, async () => {
      const handle = await open(`${path}.tmp`, 'w');
      try {
        await handle.writeFile(`${JSON.stringify(record)}\n`);
        await handle.sync();
      } finally {
        await handle.close();
      }
      await rename(`${path}.tmp`, path);
    });
    return;
  }
  let recorded: Partial<MailboxRecord> | undefined;
  try {
    recorded = JSON.parse(raw) as Partial<MailboxRecord>;
  } catch {
    recorded = undefined;
  }
  if (typeof recorded?.inboxId !== 'string') throw new AbortRun(`unreadable mailbox record ${path}; nothing was exported`, 1);
  if (recorded.inboxId !== inboxId) {
    throw new AbortRun(
      `this --out holds an export of another mailbox (recorded: account "${recorded.account ?? '?'}", inbox ${recorded.inboxId}; ` +
        `current: account "${account}", inbox ${inboxId}); use a different --out`,
      1,
    );
  }
}

/** Resolve skips and walk. Throws AbortRun when the run must not start. */
async function walk(ctx: CommandContext): Promise<WalkResult> {
  const root = ctx.args.str('folder');
  let skip: Set<string>;
  try {
    skip = await resolveSkipIds(ctx.client, skipList(ctx));
  } catch (error) {
    if (error instanceof SkipFolderError) throw new AbortRun(error.message, 1);
    throw error;
  }
  const walked = await walkFolders(ctx.client, { ...(root === undefined ? {} : { root }), skip });
  if (walked.folders.length === 0 && walked.failed.length > 0) {
    const f = walked.failed[0] as { path: string; error: string };
    throw new AbortRun(`could not read any folder (${f.path}: ${f.error})`, 1);
  }
  return walked;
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
  if (ctx.args.has('folder') && ctx.args.str('folder') === undefined) throw new UsageError('--folder requires a folder name or id');
  skipList(ctx); // validate before anything touches Graph or disk

  if (ctx.dryRun) return dryRun(ctx, outDir, filter);

  const counts = newCounts();
  let walked: WalkResult;
  try {
    walked = await walk(ctx);
  } catch (error) {
    if (error instanceof AbortRun) return finish(ctx, outDir, counts, false, error);
    if (!isAuthError(error)) throw error;
    return finish(ctx, outDir, counts, false, new AbortRun(`authentication failed: ${errorText(error)}`, 3));
  }
  counts.foldersFailed.push(...walked.failed.map((f) => ({ path: f.path, error: f.error })));
  for (const f of walked.failed) ctx.err(`export: could not read folder ${f.path}: ${f.error}`);

  let lock: RunLock | undefined;
  let exporter: Exporter | undefined;
  let aborted: AbortRun | undefined;
  try {
    lock = await local('lock', async () => {
      await mkdir(join(outDir, STATE_DIR), { recursive: true });
      return acquireLock(join(outDir, STATE_DIR));
    });
    await bindMailbox(ctx, join(outDir, STATE_DIR));
    const manifest = new Manifest(join(outDir, MANIFEST_NAME), { onBusy: (line) => ctx.err(line) });
    await local('manifest', () => manifest.open());
    // Streamed: the manifest is never held in memory whole.
    const state = await local('state', () => ExportState.load(outDir, manifest.records(RECONCILE_FIELDS)));
    await local('placements.jsonl', () => resolveIntents(outDir, state, manifest));
    exporter = new Exporter(
      ctx,
      {
        outDir, includeInline: ctx.args.bool('include-inline'), maxConsecutiveFailures, filter,
        guard: async () => lock?.check(), ...(maxMessages === undefined ? {} : { maxMessages }),
      },
      manifest,
      state,
      counts,
    );
    for (const folder of walked.folders) {
      if (exporter.capped) break;
      await exporter.exportFolder(folder);
    }
  } catch (error) {
    if (!(error instanceof AbortRun)) throw error;
    aborted = error;
  } finally {
    await lock?.release().catch(() => undefined);
  }
  return finish(ctx, outDir, counts, exporter?.capped ?? false, aborted);
}

function finish(ctx: CommandContext, outDir: string, c: ExportCounts, capped: boolean, aborted?: AbortRun): void {
  const complete = aborted === undefined && !capped && c.failed === 0 && c.foldersFailed.length === 0;
  const summary = {
    outDir,
    manifest: join(outDir, MANIFEST_NAME),
    complete,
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
    capped,
    aborted: aborted === undefined ? null : { reason: aborted.reason },
  };
  emit(ctx, summary, () => renderSummary(summary, c));
  if (aborted !== undefined) throw new ExportAbortedError(aborted.reason, aborted.exitCode);
}

/** Walk and count only; touches nothing on disk. */
async function dryRun(ctx: CommandContext, outDir: string, filter: string): Promise<void> {
  let aborted: AbortRun;
  try {
    return await dryRunPlan(ctx, outDir, filter);
  } catch (error) {
    if (error instanceof AbortRun) aborted = error;
    else if (isAuthError(error)) aborted = new AbortRun(`authentication failed: ${errorText(error)}`, 3);
    else throw error;
  }
  // Same shape as a finished dry run, so the caller always gets a summary.
  emit(ctx, { dryRun: true, outDir, filter, folders: [], foldersFailed: [], totalMessages: 0, aborted: { reason: aborted.reason } }, () =>
    `DRY RUN — nothing was written. Aborted: ${aborted.reason}`,
  );
  throw new ExportAbortedError(aborted.reason, aborted.exitCode);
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
  emit(ctx, { dryRun: true, outDir, filter, folders: plan, foldersFailed: failed, totalMessages: total, aborted: null }, () =>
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
