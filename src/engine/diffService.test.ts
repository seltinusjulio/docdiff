import { test, vi } from 'vitest';
import assert from 'node:assert/strict';
import {
  computeDiffAsync,
  parseDocxAsync,
  resetDiffWorkerState,
  WORKER_TIMEOUT_MS,
} from './diffService';
import { generateSampleDocxPair } from './sampleDocuments';

test('diffService falls back cleanly to main-thread execution when Worker is unavailable', async () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('pks');
  const [docA, docB] = await Promise.all([
    parseDocxAsync(oldBuffer, meta.originalName, oldBuffer.byteLength),
    parseDocxAsync(newBuffer, meta.revisedName, newBuffer.byteLength),
  ]);

  assert.equal(docA.fileName, meta.originalName);
  assert.ok(docA.blocks.length > 0);
  assert.ok(docB.blocks.length > 0);

  const diff = await computeDiffAsync(docA.blocks, docB.blocks, {
    mode: 'full',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  assert.ok(diff.stats.totalChanges > 0);
  assert.ok(diff.stats.imageChangeCount >= 1);
  assert.ok(diff.stats.styleOnlyCount >= 1);
});

test('diffService rejects invalid binary payloads cleanly', async () => {
  const bad = new TextEncoder().encode('not a docx').buffer;
  await assert.rejects(
    () => parseDocxAsync(bad, 'rusak.docx', bad.byteLength),
    /bukan dokumen DOCX yang valid/i,
  );
});

test('diffService resolves timed-out Worker tasks via fallback instead of hanging', async () => {
  resetDiffWorkerState();
  vi.useFakeTimers();

  let terminated = false;
  class HungMockWorker {
    onmessage: ((event: MessageEvent) => void) | null = null;
    onerror: ((event: ErrorEvent) => void) | null = null;
    onmessageerror: ((event: MessageEvent) => void) | null = null;
    postMessage(): void {
      // Intentionally never responds to simulate a hung Web Worker
    }
    terminate(): void {
      terminated = true;
    }
  }

  const originalWorker = globalThis.Worker;
  globalThis.Worker = HungMockWorker as unknown as typeof Worker;

  try {
    const { meta, oldBuffer } = generateSampleDocxPair('pks');
    const parsePromise = parseDocxAsync(oldBuffer, meta.originalName, oldBuffer.byteLength);

    await vi.advanceTimersByTimeAsync(WORKER_TIMEOUT_MS + 10);
    const parsed = await parsePromise;

    assert.equal(terminated, true);
    assert.equal(parsed.fileName, meta.originalName);
    assert.ok(parsed.blocks.length > 0);
  } finally {
    globalThis.Worker = originalWorker;
    resetDiffWorkerState();
    vi.useRealTimers();
  }
});
