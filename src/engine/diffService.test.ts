import { test } from 'vitest';
import assert from 'node:assert/strict';
import { computeDiffAsync, parseDocxAsync } from './diffService';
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
