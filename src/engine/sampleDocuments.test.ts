import assert from 'node:assert/strict';
import { test } from 'vitest';
import { computeDocumentDiff } from './diffAlgorithm';
import { parseDocumentAsync } from './diffService';
import { buildDocxBuffer, parseDocxBuffer } from './docxParser';
import { generateSampleDocxPair, SAMPLE_PRESETS } from './sampleDocuments';
import type { DiffOptions } from '../types/diff';

const STRICT_TEXT_OPTS: DiffOptions = {
  mode: 'text',
  ignoreWhitespace: false,
  ignoreCase: false,
  ignoreSoftHyphen: false,
};

const STRICT_FULL_OPTS: DiffOptions = {
  mode: 'full',
  ignoreWhitespace: false,
  ignoreCase: false,
  ignoreSoftHyphen: false,
};

test('buildDocxBuffer round-trips inline runs, table cell styles, tabs, and soft hyphens', () => {
  const bytes = buildDocxBuffer([
    {
      kind: 'paragraph',
      runs: [
        { text: '\tKlausul ' },
        { text: 'Penting', style: { bold: true, color: '#B91C1C', highlight: 'yellow' } },
        { text: ' per\u00ADjanjian.' },
      ],
    },
    {
      kind: 'table',
      tableRows: [
        ['Kolom', 'Nilai'],
        ['\tBaris 1', 'Rp\t100'],
      ],
      tableCellStyles: [
        [{ bold: true }, { bold: true }],
        [undefined, { bold: true, color: '#047857', align: 'right' }],
      ],
    },
  ]);

  const parsed = parseDocxBuffer(bytes, 'roundtrip.docx');
  assert.equal(parsed.blocks.length, 2);

  const para = parsed.blocks[0];
  assert.equal(para.text, '\tKlausul Penting per\u00ADjanjian.');
  assert.ok(para.runs && para.runs.length >= 3);
  assert.equal(para.runs[1]?.style?.bold, true);
  assert.equal(para.runs[1]?.style?.color, '#B91C1C');

  const table = parsed.blocks[1];
  assert.equal(table.kind, 'table');
  assert.equal(table.tableRows?.[1]?.[0], '\tBaris 1');
  assert.equal(table.tableRows?.[1]?.[1], 'Rp\t100');
  assert.equal(table.tableCellStyles?.[1]?.[1]?.bold, true);
  assert.equal(table.tableCellStyles?.[1]?.[1]?.color, '#047857');
  assert.equal(table.tableCellStyles?.[1]?.[1]?.align, 'right');
});

test('all SAMPLE_PRESETS generate valid DOCX/PDF files and parse cleanly', async () => {
  assert.equal(SAMPLE_PRESETS.length, 7);
  for (const preset of SAMPLE_PRESETS) {
    const { meta, oldBuffer, newBuffer } = generateSampleDocxPair(preset.id);
    assert.equal(meta.id, preset.id);
    const [docA, docB] = await Promise.all([
      parseDocumentAsync(oldBuffer, meta.originalName, oldBuffer.byteLength),
      parseDocumentAsync(newBuffer, meta.revisedName, newBuffer.byteLength),
    ]);
    assert.ok(docA.blocks.length > 0, `${preset.id} docA should have blocks`);
    assert.ok(docB.blocks.length > 0, `${preset.id} docB should have blocks`);
  }
});

test('pdf-kontrak preset parses 2-page PDFs with table, lists, headings, and produces rich diff', async () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('pdf-kontrak');
  const [docA, docB] = await Promise.all([
    parseDocumentAsync(oldBuffer, meta.originalName, oldBuffer.byteLength),
    parseDocumentAsync(newBuffer, meta.revisedName, newBuffer.byteLength),
  ]);

  assert.equal(docA.format, 'pdf');
  assert.equal(docB.format, 'pdf');
  assert.equal(docA.pageCount, 2);
  assert.equal(docB.pageCount, 2);
  assert.ok(docA.tableCount >= 1, 'PDF v1 should detect tabular block');
  assert.ok(docB.tableCount >= 1, 'PDF v2 should detect tabular block');

  const diff = computeDocumentDiff(docA.blocks, docB.blocks, STRICT_TEXT_OPTS);
  assert.ok(diff.stats.totalChanges >= 4, 'PDF comparison should detect paragraph, list, and table changes');
  assert.ok(diff.stats.addedCount >= 1, 'PDF v2 adds a new bullet item');
  const tableDiffRow = diff.rows.find((r) => r.tableDiff);
  assert.ok(tableDiffRow?.tableDiff, 'PDF tables should produce structured tableDiff');
  assert.ok(tableDiffRow.tableDiff.stats.addedRows >= 1, 'PDF v2 table adds a row');
  assert.ok(tableDiffRow.tableDiff.stats.modifiedCells >= 2, 'PDF v2 table edits cell values');
});

test('pks preset showcases text, table (row/cell/style/tab), partial inline runs, whitespace, and image diffs', () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('pks');
  const docA = parseDocxBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const docB = parseDocxBuffer(new Uint8Array(newBuffer), meta.revisedName);
  const diff = computeDocumentDiff(docA.blocks, docB.blocks, STRICT_FULL_OPTS);

  assert.ok(diff.stats.totalChanges > 0);
  assert.ok(diff.stats.imageChangeCount >= 1, 'should include image diff');
  assert.ok(diff.stats.styleOnlyCount >= 2, 'should include full-paragraph and partial-run style-only diffs');

  // Verify table diff includes inserted row, deleted row, modified cell, whitespace cell, and style-only cell
  const tableRow = diff.rows.find((r) => r.tableDiff);
  assert.ok(tableRow?.tableDiff, 'should include structured tableDiff');
  assert.ok(tableRow.tableDiff.stats.addedRows >= 1, 'table should have added row');
  assert.ok(tableRow.tableDiff.stats.removedRows >= 1, 'table should have removed row');
  assert.ok(tableRow.tableDiff.stats.modifiedCells >= 1, 'table should have modified cells');
  assert.ok(tableRow.tableDiff.stats.styleChangedCells >= 1, 'table should have style-only cell');
  const hasWhitespaceCell = tableRow.tableDiff.rows.some((r) =>
    r.cells.some((c) => c.hasWhitespaceDiff),
  );
  assert.equal(hasWhitespaceCell, true, 'table should include tab-vs-space cell diff');

  // Verify partial inline run style-only note exists
  const hasPartialInlineStyle = diff.rows.some(
    (r) => r.isStyleOnlyChange && r.styleChanges?.some((note) => note.includes('sebagian teks')),
  );
  assert.equal(hasPartialInlineStyle, true, 'should include partial inline run style-only diff');
});

test('whitespace preset responds accurately to each ignore toggle and reaches 0 changes when all 3 are enabled', () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('whitespace');
  const docA = parseDocxBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const docB = parseDocxBuffer(new Uint8Array(newBuffer), meta.revisedName);

  const strict = computeDocumentDiff(docA.blocks, docB.blocks, STRICT_TEXT_OPTS);
  assert.ok(strict.stats.totalChanges >= 7, 'strict mode should detect leading tab, tab/space, case, soft-hyphen, and table diffs');

  const noWs = computeDocumentDiff(docA.blocks, docB.blocks, {
    ...STRICT_TEXT_OPTS,
    ignoreWhitespace: true,
  });
  assert.ok(noWs.stats.totalChanges < strict.stats.totalChanges, 'ignoreWhitespace should reduce changes');
  assert.ok(noWs.stats.totalChanges > 0, 'case and soft-hyphen diffs should still remain');

  const noCase = computeDocumentDiff(docA.blocks, docB.blocks, {
    ...STRICT_TEXT_OPTS,
    ignoreCase: true,
  });
  assert.ok(noCase.stats.totalChanges < strict.stats.totalChanges, 'ignoreCase should reduce changes');

  const noHyphen = computeDocumentDiff(docA.blocks, docB.blocks, {
    ...STRICT_TEXT_OPTS,
    ignoreSoftHyphen: true,
  });
  assert.ok(noHyphen.stats.totalChanges < strict.stats.totalChanges, 'ignoreSoftHyphen should reduce changes');

  const ignoreAll = computeDocumentDiff(docA.blocks, docB.blocks, {
    mode: 'text',
    ignoreWhitespace: true,
    ignoreCase: true,
    ignoreSoftHyphen: true,
  });
  assert.equal(ignoreAll.stats.totalChanges, 0, 'enabling all 3 ignore options should leave 0 changes');
  assert.equal(ignoreAll.stats.similarityPercent, 100);
});

test('style-only preset has 0 changes in text mode and rich style-only diffs (including table cells) in full mode', () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('style-only');
  const docA = parseDocxBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const docB = parseDocxBuffer(new Uint8Array(newBuffer), meta.revisedName);

  const textDiff = computeDocumentDiff(docA.blocks, docB.blocks, STRICT_TEXT_OPTS);
  assert.equal(textDiff.stats.totalChanges, 0, 'text mode should report 0 changes');
  assert.equal(textDiff.stats.similarityPercent, 100);

  const fullDiff = computeDocumentDiff(docA.blocks, docB.blocks, STRICT_FULL_OPTS);
  assert.ok(fullDiff.stats.styleOnlyCount >= 5, 'full mode should detect paragraph, partial-run, and table cell style-only diffs');
  assert.equal(fullDiff.stats.totalChanges, fullDiff.stats.styleOnlyCount, 'every change should be style-only');

  const tableRow = fullDiff.rows.find((r) => r.tableDiff);
  assert.ok(tableRow?.tableDiff && tableRow.tableDiff.stats.styleChangedCells >= 4);
});

test('identical preset reports 0 changes and 100% similarity in both text and full modes', () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('identical');
  const docA = parseDocxBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const docB = parseDocxBuffer(new Uint8Array(newBuffer), meta.revisedName);

  const textDiff = computeDocumentDiff(docA.blocks, docB.blocks, STRICT_TEXT_OPTS);
  const fullDiff = computeDocumentDiff(docA.blocks, docB.blocks, STRICT_FULL_OPTS);

  assert.equal(textDiff.stats.totalChanges, 0);
  assert.equal(textDiff.stats.similarityPercent, 100);
  assert.equal(fullDiff.stats.totalChanges, 0);
  assert.equal(fullDiff.stats.similarityPercent, 100);
});

test('sop preset exercises table row insertions, deletions, cell edits, whitespace, and cell style highlights', () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('sop');
  const docA = parseDocxBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const docB = parseDocxBuffer(new Uint8Array(newBuffer), meta.revisedName);
  const diff = computeDocumentDiff(docA.blocks, docB.blocks, STRICT_FULL_OPTS);

  const tableRow = diff.rows.find((r) => r.tableDiff);
  assert.ok(tableRow?.tableDiff);
  assert.ok(tableRow.tableDiff.stats.addedRows >= 2);
  assert.ok(tableRow.tableDiff.stats.removedRows >= 1);
  assert.ok(tableRow.tableDiff.stats.modifiedCells >= 3);
  assert.ok(tableRow.tableDiff.stats.styleChangedCells >= 1);
});

test('large preset generates >= 2,000 blocks and computes diff accurately', () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('large');
  const docA = parseDocxBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const docB = parseDocxBuffer(new Uint8Array(newBuffer), meta.revisedName);
  const diff = computeDocumentDiff(docA.blocks, docB.blocks, STRICT_TEXT_OPTS);

  assert.ok(docA.blocks.length >= 2000);
  assert.ok(docB.blocks.length >= 2000);
  assert.ok(diff.stats.addedCount >= 20);
  assert.ok(diff.stats.removedCount >= 20);
  assert.ok(diff.stats.modifiedCount >= 20);
});
