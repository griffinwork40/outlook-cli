/** Plain-text rendering of the `attachments export` summary. */

import type { ExportCounts } from './exportRun.js';

export interface SummaryHead {
  outDir: string;
  manifest: string;
  complete: boolean;
  capped: boolean;
  aborted: { reason: string } | null;
}

export function renderSummary(s: SummaryHead, c: ExportCounts): string {
  const head = s.aborted ? `Export ABORTED: ${s.aborted.reason}` : s.complete ? 'Export complete.' : 'Export finished INCOMPLETE.';
  const lines = [
    head,
    `  out dir:      ${s.outDir}`,
    `  manifest:     ${s.manifest}`,
    `  folders:      ${c.foldersWalked} walked, ${c.foldersFailed.length} failed`,
    ...c.foldersFailed.map((f) => `    failed: ${f.path} — ${f.error}`),
    `  messages:     ${c.messagesSeen} seen, ${c.messagesAlreadyDone} already done, ${c.messagesProcessed} processed`,
    `  attachments:  ${c.saved} saved, ${c.alreadySaved} already saved, ${c.skippedInline} skipped-inline, ` +
      `${c.skippedLink} skipped-link, ${c.failed} failed`,
    `  bytes saved:  ${c.bytesSaved}`,
  ];
  if (s.complete && c.saved === 0) lines.push('', 'Nothing new to save.');
  if (!s.complete) {
    lines.push(
      '',
      `Incomplete: ${c.failed} attachment(s) failed, ${c.foldersFailed.length} folder(s) could not be read` +
        `${s.capped ? ', stopped at --max-messages' : ''}.`,
    );
  }
  if (!s.complete) lines.push('Rerun the same command to resume where it stopped.');
  return lines.join('\n');
}
