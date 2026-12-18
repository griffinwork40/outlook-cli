/**
 * Tests for the attachment-policy fix (PR #27 items 1 & 2):
 *   (a) attachment POST failure → error message contains "attach inline signature image"
 *       and the draft DELETE was issued.
 *   (b) OUTLOOK_POLICY that refuses → no attachment POST happens.
 *   (c) --dry-run --json with inline image → step '2b' entry with name/contentId/bytes,
 *       no base64 payload substring.
 */

import { mkdtemp, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { beforeAll, describe, expect, it, vi } from 'vitest';
import type { Message } from '../types.js';
import { replyCommand } from './reply.js';
import { makeCtx, text } from './testUtils.js';
import { GraphClient } from '../client.js';

// Minimal 1×1 transparent PNG as base64.
const PNG_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

let outlookSigPath: string;

beforeAll(async () => {
  const dir = await mkdtemp(join(tmpdir(), 'reply-draft-policy-'));
  const outlookHtm =
    '<html><head></head>' +
    `<body><p>Sig</p><img src="data:image/png;base64,${PNG_B64}"></body></html>`;
  outlookSigPath = join(dir, 'outlook.htm');
  await writeFile(outlookSigPath, outlookHtm);
});

const HTML_DRAFT_BODY =
  '<html><body><div id="divRplyFwdMsg">--- quoted ---</div></body></html>';

// ---------------------------------------------------------------------------
// (a) Attachment POST failure → correct step label + draft deleted
// ---------------------------------------------------------------------------

describe('item 2: step label when attachment POST fails', () => {
  it('error message contains "attach inline signature image" and draft DELETE was issued', async () => {
    const { ctx, client } = makeCtx(
      ['MSG1', '--body', 'Hi'],
      { OUTLOOK_SIGNATURE_HTML_FILE: outlookSigPath },
    );

    const deleteSpy = vi.spyOn(client, 'del').mockResolvedValue(undefined);

    vi.spyOn(client, 'post').mockImplementation(async (path: string) => {
      if (/create(Reply|ReplyAll|Forward)/i.test(path)) {
        return { id: 'DRAFT1' } as Message as never;
      }
      if (path.includes('/attachments')) {
        throw new Error('Graph 413 attachment too large');
      }
      return undefined as never;
    });
    vi.spyOn(client, 'get').mockResolvedValue({
      id: 'DRAFT1',
      body: { contentType: 'html', content: HTML_DRAFT_BODY },
    } as Message as never);
    vi.spyOn(client, 'patch').mockResolvedValue(undefined as never);

    const err = await replyCommand.handler(ctx).then(
      () => undefined,
      (e: unknown) => e,
    );

    expect(err).toBeInstanceOf(Error);
    expect((err as Error).message).toContain('attach inline signature image');
    expect(deleteSpy).toHaveBeenCalledOnce();
  });
});

// ---------------------------------------------------------------------------
// (b) Policy refuses attachment spec → no attachment POST
// ---------------------------------------------------------------------------

describe('item 1: policy enforcement covers attachments spec', () => {
  it('refusing policy blocks before attachment POST, no network attachment call', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'policy-attach-'));
    const refuseAll = { allowCommands: [] as string[] };
    const policyPath = join(dir, 'policy.json');
    await writeFile(policyPath, JSON.stringify(refuseAll));

    const { ctx, out, client } = makeCtx(
      ['MSG1', '--body', 'Hi', '--dry-run', '--json'],
      {
        OUTLOOK_SIGNATURE_HTML_FILE: outlookSigPath,
        OUTLOOK_POLICY: policyPath,
      },
      { command: 'reply' },
    );

    // dry-run: no network calls expected; spy to confirm no attachment POST
    const postSpy = vi.spyOn(client, 'post');

    await replyCommand.handler(ctx);

    // No real POST should have fired (dry-run)
    expect(postSpy).not.toHaveBeenCalled();

    // The JSON output must include a step '2b' entry with a policy verdict
    const output = text(out);
    const parsed = JSON.parse(output) as {
      dryRun: boolean;
      steps: Array<{ step: unknown; policy?: { allowed: boolean } }>;
    };
    const step2b = parsed.steps.find((s) => s.step === '2b');
    expect(step2b).toBeDefined();
    // Policy should be present and refusing
    expect(step2b?.policy).toBeDefined();
    expect(step2b?.policy?.allowed).toBe(false);
  });
});

// ---------------------------------------------------------------------------
// (c) --dry-run --json includes step '2b' with name/contentId/bytes, no base64
// ---------------------------------------------------------------------------

describe('item 1: --dry-run --json step 2b shape', () => {
  it('includes step 2b with name, contentId, bytes; no base64 substring', async () => {
    const { ctx, out } = makeCtx(
      ['MSG1', '--body', 'Hi', '--dry-run', '--json'],
      { OUTLOOK_SIGNATURE_HTML_FILE: outlookSigPath },
    );

    await replyCommand.handler(ctx);

    const output = text(out);

    // Must not contain the raw base64 payload
    expect(output).not.toContain(PNG_B64);

    const parsed = JSON.parse(output) as {
      dryRun: boolean;
      steps: Array<{
        step: unknown;
        label?: string;
        images?: Array<{ name: string; contentId: string; bytes: number }>;
        request?: unknown;
      }>;
    };

    expect(parsed.dryRun).toBe(true);

    const step2b = parsed.steps.find((s) => s.step === '2b');
    expect(step2b).toBeDefined();
    expect(step2b?.label).toBe('attach inline images');
    expect(step2b?.images).toHaveLength(1);

    const img = step2b!.images![0]!;
    expect(img.name).toMatch(/signature-image-1\.(png|jpg|gif|webp)/);
    expect(img.contentId).toMatch(/^sig-img-[0-9a-f]{16}@outlook-cli$/);
    expect(typeof img.bytes).toBe('number');
    expect(img.bytes).toBeGreaterThan(0);

    // request must not contain the raw base64
    const requestStr = JSON.stringify(step2b?.request);
    expect(requestStr).not.toContain(PNG_B64);
    expect(requestStr).toContain('<base64 omitted>');
  });
});
