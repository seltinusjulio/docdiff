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

test('projectDiffSpansOntoRuns preserves per-run formatting on modified paragraphs across A, B, and unified views', async () => {
  const { projectDiffSpansOntoRuns, resolveTabbedLineSegments, resolveBlockSpacingPt } = await import(
    './docxPrintPagination'
  );

  const oldRuns = [
    { text: 'Pasal 1: ', style: { bold: true, color: '#1E293B' } },
    { text: 'Nilai kontrak Rp 100 juta.', style: { fontFamily: 'Times New Roman' } },
  ];
  const newRuns = [
    { text: 'Pasal 1: ', style: { bold: true, color: '#1E293B' } },
    { text: 'Nilai kontrak Rp 150 juta.', style: { fontFamily: 'Times New Roman' } },
  ];
  const unifiedSpans = [
    { type: 'equal' as const, text: 'Pasal 1: Nilai kontrak Rp ' },
    { type: 'delete' as const, text: '100' },
    { type: 'insert' as const, text: '150' },
    { type: 'equal' as const, text: ' juta.' },
  ];

  const projectedUnified = projectDiffSpansOntoRuns(unifiedSpans, 'unified', oldRuns, newRuns);
  assert.equal(projectedUnified[0].text, 'Pasal 1: ');
  assert.equal(projectedUnified[0].style?.bold, true);
  assert.equal(projectedUnified[1].text, 'Nilai kontrak Rp ');
  assert.equal(projectedUnified[1].style?.fontFamily, 'Times New Roman');
  assert.equal(projectedUnified[2].type, 'delete');
  assert.equal(projectedUnified[2].text, '100');
  assert.equal(projectedUnified[2].style?.fontFamily, 'Times New Roman');
  assert.equal(projectedUnified[3].type, 'insert');
  assert.equal(projectedUnified[3].text, '150');
  assert.equal(projectedUnified[3].style?.fontFamily, 'Times New Roman');

  // Right-aligned tab stop with dot leader resolves cleanly
  const segments = resolveTabbedLineSegments(
    [{ type: 'equal', text: 'Bab 1 Pendahuluan\t14' }],
    [{ posPt: 450, align: 'right', leader: 'dot' }],
    36,
    11,
  );
  assert.equal(segments.length, 2);
  assert.equal(segments[1].tabStop?.align, 'right');
  assert.equal(segments[1].tabStop?.leader, 'dot');
  assert.equal(segments[1].spans[0].text, '14');

  // Explicit 0pt spacing and exact lineHeight are never overridden by defaults
  const sp = resolveBlockSpacingPt({
    id: 0,
    kind: 'heading1',
    text: 'Judul Rapat',
    style: { fontSizePt: 14 },
    printLayout: { spaceBeforePt: 0, spaceAfterPt: 0, lineHeightPt: 16, lineHeightRule: 'exact' },
  });
  assert.equal(sp.beforePt, 0);
  assert.equal(sp.afterPt, 0);
  assert.equal(sp.lineHeightPt, 16);
});

test('paginateDocxForPrint applies per-section portrait and landscape layouts cleanly', () => {
  const portraitLayout = { ...DEFAULT_DOC_PAGE_LAYOUT };
  const landscapeLayout = {
    ...DEFAULT_DOC_PAGE_LAYOUT,
    widthPt: 841.9,
    heightPt: 595.3,
    orientation: 'landscape' as const,
  };
  const multiLayout = {
    ...portraitLayout,
    sections: [portraitLayout, landscapeLayout],
  };

  const blocks: DocBlock[] = [
    { id: 0, kind: 'heading1', text: 'Halaman Potret', printLayout: { sectionIndex: 0 } },
    {
      id: 1,
      kind: 'heading1',
      text: 'Lampiran Lanskap',
      printLayout: { sectionIndex: 1, sectionBreakBefore: true },
    },
  ];
  const docA = { ...makeDoc(blocks, 'ms-a.docx'), pageLayout: multiLayout };
  const docB = {
    ...makeDoc(
      blocks.map((b) => (b.id === 1 ? { ...b, text: 'Lampiran Lanskap Revisi' } : b)),
      'ms-b.docx',
    ),
    pageLayout: multiLayout,
  };
  const diff = computeDocumentDiff(docA.blocks, docB.blocks, {
    mode: 'full',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  const plan = paginateDocxForPrint(docA, docB, diff);
  assert.equal(plan.totalPages, 2);
  assert.equal(plan.pagePairs[0].pageB?.layout.orientation, 'portrait');
  assert.equal(plan.pagePairs[0].pageB?.sectionPageNumber, 1);
  assert.equal(plan.pagePairs[1].pageB?.layout.orientation, 'landscape');
  assert.equal(plan.pagePairs[1].pageB?.sectionPageNumber, 1);
  assert.deepEqual(plan.changedPageNumbers, [2]);
});

