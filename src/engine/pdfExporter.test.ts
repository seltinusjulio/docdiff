import { test } from 'vitest';
import assert from 'node:assert/strict';
import { computeDocumentDiff } from './diffAlgorithm';
import { parseDocxBuffer } from './docxParser';
import { exportComparisonToPdf } from './pdfExporter';
import { generateSampleDocxPair } from './sampleDocuments';

test('exports PKS comparison (full mode with styles & images) to both split and unified PDFs', () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('pks');
  const docA = parseDocxBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const docB = parseDocxBuffer(new Uint8Array(newBuffer), meta.revisedName);
  const diff = computeDocumentDiff(docA.blocks, docB.blocks, {
    mode: 'full',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  const splitSummary = exportComparisonToPdf(
    docA,
    docB,
    diff,
    {
      scope: 'changes',
      layout: 'split',
      includeSummary: true,
      includeLineNumbers: true,
      fileName: 'laporan-split',
    },
    false,
  );

  assert.ok(splitSummary.pageCount >= 1);
  assert.equal(splitSummary.exportedRows, diff.stats.totalChanges);
  assert.equal(splitSummary.fileName, 'laporan-split.pdf');

  const unifiedSummary = exportComparisonToPdf(
    docA,
    docB,
    diff,
    {
      scope: 'all',
      layout: 'unified',
      includeSummary: true,
      includeLineNumbers: true,
      fileName: 'laporan-unified.pdf',
    },
    false,
  );

  assert.ok(unifiedSummary.pageCount >= 1);
  assert.equal(unifiedSummary.exportedRows, diff.stats.totalRows);
  assert.equal(unifiedSummary.fileName, 'laporan-unified.pdf');
});

test('exports clean 1-page PDF when comparing identical documents with changes-only scope', () => {
  const { meta, oldBuffer } = generateSampleDocxPair('sop');
  const docA = parseDocxBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const diff = computeDocumentDiff(docA.blocks, docA.blocks, {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  const summary = exportComparisonToPdf(
    docA,
    docA,
    diff,
    {
      scope: 'changes',
      layout: 'split',
      includeSummary: true,
      includeLineNumbers: false,
      fileName: 'identik.pdf',
    },
    false,
  );

  assert.equal(summary.pageCount, 1);
  assert.equal(summary.exportedRows, 0);
});
