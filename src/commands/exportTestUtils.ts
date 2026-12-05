/**
 * A fake Graph mailbox for the `attachments export` tests: a real GraphClient
 * whose fetch is routed by URL to an in-memory folder tree, message lists and
 * attachment bytes. Every request is recorded so tests can assert the exact
 * query strings and that nothing was fetched that should not have been.
 */

import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, vi } from 'vitest';
import { GraphClient } from '../client.js';
import { GRAPH_BASE } from '../types.js';
import { makeCtx, type TestCtx } from './testUtils.js';

export interface FakeFolder {
  id: string;
  displayName: string;
  wellKnown?: string;
  children?: FakeFolder[];
}

export interface FakeAttachment {
  id: string;
  name: string;
  type?: 'file' | 'item' | 'reference' | 'other';
  contentType?: string;
  isInline?: boolean;
  /** Bytes served by `$value`. */
  body?: string;
  /** Content-Type header on the `$value` response. */
  valueType?: string;
}

export interface FakeMessage {
  id: string;
  subject?: string;
  from?: string;
  received?: string;
  attachments: FakeAttachment[];
}

export interface FakeMailbox {
  folders: FakeFolder[];
  messages: Record<string, FakeMessage[]>;
  /** URL path substring -> HTTP status to fail with. */
  failPaths?: Record<string, number>;
}

export interface Call {
  path: string;
  query: string;
}

const TYPES = {
  file: '#microsoft.graph.fileAttachment',
  item: '#microsoft.graph.itemAttachment',
  reference: '#microsoft.graph.referenceAttachment',
  other: '#microsoft.graph.somethingNew',
};

function json(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } });
}

function graphError(status: number): Response {
  const code = status === 401 ? 'InvalidAuthenticationToken' : 'ErrorInternalServerError';
  return json({ error: { code, message: `fake failure ${status}` } }, status);
}

function allFolders(list: FakeFolder[]): FakeFolder[] {
  return list.flatMap((f) => [f, ...allFolders(f.children ?? [])]);
}

function folderView(f: FakeFolder) {
  return { id: f.id, displayName: f.displayName, childFolderCount: (f.children ?? []).length };
}

export function fakeFetch(box: FakeMailbox, calls: Call[]) {
  return vi.fn(async (input: string | URL) => {
    const url = String(input).slice(GRAPH_BASE.length);
    const [rawPath = '', query = ''] = url.split('?');
    const path = rawPath.split('/').map(decodeURIComponent).join('/');
    calls.push({ path, query: decodeURIComponent(query) });
    for (const [frag, status] of Object.entries(box.failPaths ?? {})) {
      if (path.includes(frag)) return graphError(status);
    }
    const seg = path.split('/');
    const folders = allFolders(box.folders);
    const find = (key: string) => folders.find((f) => f.id === key || f.wellKnown === key);
    const msg = (id: string) => Object.values(box.messages).flat().find((m) => m.id === id);

    if (path === '/me/mailFolders') return json({ value: box.folders.map(folderView) });
    if (seg[1] === 'me' && seg[2] === 'mailFolders') {
      const folder = find(seg[3] ?? '');
      if (!folder) return json({ error: { code: 'ErrorFolderNotFound', message: 'nope' } }, 404);
      if (seg.length === 4) return json(folderView(folder));
      if (seg[4] === 'childFolders') return json({ value: (folder.children ?? []).map(folderView) });
      if (seg[4] === 'messages') {
        const value = (box.messages[folder.id] ?? []).map((m) => ({
          id: m.id,
          subject: m.subject ?? 'subject',
          from: { emailAddress: { address: m.from ?? 'a@example.com' } },
          receivedDateTime: m.received ?? '2024-03-05T10:00:00Z',
          internetMessageId: `<${m.id}@example.com>`,
        }));
        return json({ value });
      }
    }
    if (seg[1] === 'me' && seg[2] === 'messages') {
      const m = msg(seg[3] ?? '');
      if (!m) return json({ error: { code: 'ErrorItemNotFound', message: 'nope' } }, 404);
      if (seg.length === 5) {
        const value = m.attachments.map((a) => ({
          id: a.id,
          name: a.name,
          contentType: a.contentType ?? 'application/octet-stream',
          size: (a.body ?? '').length,
          isInline: a.isInline ?? false,
          '@odata.type': TYPES[a.type ?? 'file'],
        }));
        return json({ value });
      }
      const a = m.attachments.find((x) => x.id === seg[5]);
      if (a && seg[6] === '$value') {
        return new Response(a.body ?? '', {
          status: 200,
          headers: { 'content-type': a.valueType ?? a.contentType ?? 'application/octet-stream' },
        });
      }
    }
    throw new Error(`unexpected request in test: ${url}`);
  });
}

export interface ExportCtx extends TestCtx {
  calls: Call[];
}

export function exportCtx(argv: string[], box: FakeMailbox, env: Record<string, string> = {}): ExportCtx {
  const t = makeCtx(['export', ...argv], env, { command: 'attachments' });
  const calls: Call[] = [];
  const fetchImpl = fakeFetch(box, calls);
  t.ctx.client = new GraphClient({
    getToken: async () => 'test-token',
    fetchImpl: fetchImpl as unknown as typeof fetch,
    sleep: async () => undefined,
    maxRetries: 0,
  });
  return { ...t, fetchImpl, calls };
}

const dirs: string[] = [];

export async function tempOut(): Promise<string> {
  const dir = await mkdtemp(join(tmpdir(), 'outlook-export-'));
  dirs.push(dir);
  return dir;
}

export function cleanupTempDirs(): void {
  afterEach(async () => {
    await Promise.all(dirs.splice(0).map((d) => rm(d, { recursive: true, force: true })));
  });
}

/** Parse the manifest into objects keyed by header (handles RFC 4180 quoting). */
export function parseCsv(text: string): Record<string, string>[] {
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i] as string;
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') { cell += '"'; i++; }
      else if (ch === '"') quoted = false;
      else cell += ch;
    } else if (ch === '"') quoted = true;
    else if (ch === ',') { row.push(cell); cell = ''; }
    else if (ch === '\r' && text[i + 1] === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; i++; }
    else cell += ch;
  }
  const [header = [], ...body] = rows;
  return body.map((r) => Object.fromEntries(header.map((h, i) => [h, r[i] ?? ''])));
}
