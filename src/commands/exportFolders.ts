/**
 * Recursive mail-folder walk for `attachments export`.
 *
 * `GET /me/mailFolders` returns root-level folders only (docs/01 §2); every
 * level below has to be fetched from `/childFolders`, so this walks the tree
 * depth-first, recording each folder's display path (`Inbox/Clients/Acme`).
 * A folder whose children cannot be listed is reported and the walk goes on;
 * an authentication failure is rethrown so the run aborts at once.
 */

import type { GraphClient } from '../client.js';
import { GraphError, OutlookCliError } from '../errors.js';
import { pageItems } from '../paginate.js';
import { isWellKnownFolder, type MailFolder } from '../types.js';

export interface FolderNode {
  id: string;
  path: string;
}

export interface FolderFailure {
  path: string;
  id: string;
  error: string;
}

export interface WalkResult {
  folders: FolderNode[];
  failed: FolderFailure[];
}

/** Credentials gone or rejected: no point continuing, every call will fail. */
export function isAuthError(error: unknown): boolean {
  if (error instanceof GraphError) return error.status === 401;
  return error instanceof OutlookCliError && error.exitCode === 3;
}

export function errorText(error: unknown): string {
  const raw = error instanceof Error ? error.message : String(error);
  return raw.split('\n')[0] ?? raw;
}

/** Well-known names are lowercase literals; ids are opaque and encoded. */
export function folderSegment(folder: string): string {
  return isWellKnownFolder(folder) ? folder.toLowerCase() : encodeURIComponent(folder);
}

const SELECT = { $select: 'id,displayName,childFolderCount' };

/**
 * Resolve each `--skip-folder` entry to a folder id. Well-known names have to
 * be looked up (the walk only ever sees ids); an entry that cannot be resolved
 * is kept verbatim, so a raw id still matches.
 */
export async function resolveSkipIds(client: GraphClient, entries: readonly string[]): Promise<Set<string>> {
  const ids = new Set<string>();
  for (const entry of entries) {
    ids.add(entry);
    if (!isWellKnownFolder(entry)) continue;
    try {
      const f = await client.get<MailFolder>(`/me/mailFolders/${folderSegment(entry)}`, { $select: 'id' });
      if (f?.id) ids.add(f.id);
    } catch (error) {
      if (isAuthError(error)) throw error;
    }
  }
  return ids;
}

export async function walkFolders(
  client: GraphClient,
  opts: { root?: string; skip: Set<string> },
): Promise<WalkResult> {
  const result: WalkResult = { folders: [], failed: [] };

  const visit = async (folder: MailFolder, parentPath: string): Promise<void> => {
    if (opts.skip.has(folder.id)) return;
    const path = parentPath ? `${parentPath}/${folder.displayName}` : folder.displayName;
    result.folders.push({ id: folder.id, path });
    if (folder.childFolderCount === 0) return;
    const children = await list(`/me/mailFolders/${encodeURIComponent(folder.id)}/childFolders`, path, folder.id);
    for (const child of children) await visit(child, path);
  };

  const list = async (url: string, path: string, id: string): Promise<MailFolder[]> => {
    const out: MailFolder[] = [];
    try {
      for await (const f of pageItems<MailFolder>(client, url, SELECT)) out.push(f);
    } catch (error) {
      if (isAuthError(error)) throw error;
      result.failed.push({ path, id, error: errorText(error) });
    }
    return out;
  };

  if (opts.root !== undefined) {
    let root: MailFolder;
    try {
      root = await client.get<MailFolder>(`/me/mailFolders/${folderSegment(opts.root)}`, SELECT);
    } catch (error) {
      if (isAuthError(error)) throw error;
      result.failed.push({ path: opts.root, id: opts.root, error: errorText(error) });
      return result;
    }
    await visit(root, '');
    return result;
  }

  for (const top of await list('/me/mailFolders', '(mailbox root)', '')) await visit(top, '');
  return result;
}
