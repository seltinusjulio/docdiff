import assert from 'node:assert/strict';
import { test } from 'vitest';
import { computeDocumentDiff } from '../engine/diffAlgorithm';
import { DEFAULT_DOC_PAGE_LAYOUT } from '../engine/docxPrintMeta';
import type { DocBlock, ParsedDocument } from '../types/diff';
import { buildVisiblePrintItems, paginateDocxForPrint } from './docxPrintPagination';

function makeDoc(blocks: DocBlock[], fileName = 'doc.docx'): ParsedDocument {
  return {
    fileName,
    fileSize: 1024,
    format: 'docx',
    blocks,
    wordCount: blocks.length * 10,
    tableCount: 0,
    imageCount: 0,
    parseTimeMs: 1,
    metadata: {},
    pageLayout: { ...DEFAULT_DOC_PAGE_LAYOUT },
  };
}

test('paginateDocxForPrint honors explicit page breaks and maps changed pages accurately', () => {
  const blocksA: DocBlock[] = [
    { id: 0, kind: 'heading1', text: 'Bab 1 Pendahuluan' },
    { id: 1, kind: 'paragraph', text: 'Paragraf halaman pertama yang identik.' },
    {
      id: 2,
      kind: 'heading1',
      text: 'Bab 2 Ketentuan',
      printLayout: { pageBreakBefore: true },
    },
    { id: 3, kind: 'paragraph', text: 'Nilai kontrak awal Rp 100.000.000.' },
    {
      id: 4,
      kind: 'heading1',
      text: 'Bab 3 Penutup',
      printLayout: { lastRenderedPageBreak: true },
    },
    { id: 5, kind: 'paragraph', text: 'Paragraf penutup identik.' },
  ];

  const blocksB: DocBlock[] = blocksA.map((b) =>
    b.id === 3 ? { ...b, text: 'Nilai kontrak revisi Rp 150.000.000.' } : { ...b },
  );

  const docA = makeDoc(blocksA, 'v1.docx');
  const docB = makeDoc(blocksB, 'v2.docx');
  const diff = computeDocumentDiff(blocksA, blocksB, {
    mode: 'full',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  const plan = paginateDocxForPrint(docA, docB, diff);
  assert.equal(plan.totalPages, 3);
  assert.deepEqual(plan.changedPageNumbers, [2]);
  assert.equal(plan.pagePairs[0].hasChanges, false);
  assert.equal(plan.pagePairs[1].hasChanges, true);
  assert.equal(plan.pagePairs[2].hasChanges, false);

  // Changed-first filter collapses pages 1 and 3 into gap markers, rendering ONLY page 2
  const changesOnly = buildVisiblePrintItems(plan.totalPages, plan.changedPageNumbers, 'changes');
  assert.deepEqual(changesOnly, [
    { kind: 'gap', gapId: '1-1', startPage: 1, endPage: 1, count: 1 },
    { kind: 'page', pageNumber: 2 },
    { kind: 'gap', gapId: '3-3', startPage: 3, endPage: 3, count: 1 },
  ]);

  // Expanding a specific gap reveals its pages without switching out of changes mode
  const expanded = buildVisiblePrintItems(
    plan.totalPages,
    plan.changedPageNumbers,
    'changes',
    new Set(['1-1']),
  );
  assert.equal(expanded[0].kind, 'page');
  assert.equal(expanded[0].kind === 'page' && expanded[0].pageNumber, 1);

  // Switching to 'all' exposes every page sequentially
  const allItems = buildVisiblePrintItems(plan.totalPages, plan.changedPageNumbers, 'all');
  assert.equal(allItems.length, 3);
  assert.ok(allItems.every((it) => it.kind === 'page'));

  // Sidebar row-to-page lookup jumps straight to page 2
  const modifiedRow = diff.rows.find((r) => r.type === 'modify');
  assert.ok(modifiedRow);
  assert.equal(plan.rowIdToPageNumber.get(modifiedRow.id), 2);
});

test('paginateDocxForPrint paginates 2,000-block document quickly and isolates only changed pages', () => {
  const blocksA: DocBlock[] = [];
  for (let i = 0; i < 2000; i++) {
    blocksA.push({
      id: i,
      kind: i % 50 === 0 ? 'heading2' : 'paragraph',
      text: `Paragraf dokumen skala besar nomor ${i + 1} yang berisi ketentuan operasional standar perusahaan secara lengkap.`,
    });
  }
  const blocksB: DocBlock[] = blocksA.map((b) =>
    b.id === 15 || b.id === 1500
      ? { ...b, text: `${b.text} [DIREVISI]` }
      : { ...b },
  );

  const docA = makeDoc(blocksA, 'large-v1.docx');
  const docB = makeDoc(blocksB, 'large-v2.docx');
  const diff = computeDocumentDiff(blocksA, blocksB, {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  const t0 = performance.now();
  const plan = paginateDocxForPrint(docA, docB, diff);
  const elapsedMs = performance.now() - t0;

  assert.ok(plan.totalPages >= 40, `Expected >= 40 A4 pages, got ${plan.totalPages}`);
  assert.equal(plan.changedPageCount, 2, 'Only 2 pages out of dozens should be flagged as changed');
  assert.ok(elapsedMs < 150, `Expected fast pagination (<150ms), took ${elapsedMs.toFixed(1)}ms`);

  const visibleInChangesMode = buildVisiblePrintItems(
    plan.totalPages,
    plan.changedPageNumbers,
    'changes',
  );
  const renderedPages = visibleInChangesMode.filter((it) => it.kind === 'page');
  assert.equal(renderedPages.length, 2);
});
