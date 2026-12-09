import { DEFAULT_DOC_PAGE_LAYOUT } from '../engine/docxPrintMeta';
import type {
  DiffResult,
  DiffRow,
  DocBlock,
  DocPageLayout,
  ParsedDocument,
} from '../types/diff';

export interface PrintPageBlockItem {
  block: DocBlock;
  diffRow: DiffRow | null;
}

export interface PrintPage {
  pageNumber: number;
  items: PrintPageBlockItem[];
  hasChanges: boolean;
  addedCount: number;
  removedCount: number;
  modifiedCount: number;
  styleOnlyCount: number;
}

export interface PrintPagePair {
  pageNumber: number;
  pageA: PrintPage | null;
  pageB: PrintPage | null;
  hasChanges: boolean;
  changeCount: number;
  changedRowIds: number[];
}

export interface UnifiedPrintPage {
  pageNumber: number;
  rows: DiffRow[];
  hasChanges: boolean;
  changeCount: number;
  changedRowIds: number[];
}

export interface DocxPrintPlan {
  layoutA: DocPageLayout;
  layoutB: DocPageLayout;
  pagePairs: PrintPagePair[];
  unifiedPages: UnifiedPrintPage[];
  totalPages: number;
  changedPageCount: number;
  changedPageNumbers: number[];
  unifiedTotalPages: number;
  unifiedChangedPageCount: number;
  unifiedChangedPageNumbers: number[];
  /** O(1) lookup from DiffRow.id to Side-by-Side print page number */
  rowIdToPageNumber: Map<number, number>;
  /** O(1) lookup from DiffRow.id to Unified Redline print page number */
  rowIdToUnifiedPageNumber: Map<number, number>;
}

export type PrintDisplayItem =
  | { kind: 'page'; pageNumber: number }
  | { kind: 'gap'; gapId: string; startPage: number; endPage: number; count: number };

export function resolveBlockFontSizePt(block: DocBlock): number {
  if (block.style?.fontSizePt && block.style.fontSizePt > 0) {
    return block.style.fontSizePt;
  }
  switch (block.kind) {
    case 'heading1':
      return 16;
    case 'heading2':
      return 13;
    case 'heading3':
      return 11.5;
    case 'table':
      return 9.5;
    default:
      return 11;
  }
}

export function resolveBlockSpacingPt(block: DocBlock): {
  beforePt: number;
  afterPt: number;
  lineHeightPt: number;
} {
  const fontSizePt = resolveBlockFontSizePt(block);
  const pl = block.printLayout;

  const defaultBefore =
    block.kind === 'heading1'
      ? 14
      : block.kind === 'heading2'
        ? 11
        : block.kind === 'heading3'
          ? 8
          : block.kind === 'table' || block.kind === 'image'
            ? 6
            : 0;

  const defaultAfter =
    block.kind === 'heading1'
      ? 6
      : block.kind === 'heading2'
        ? 4
        : block.kind === 'heading3'
          ? 3
          : block.kind === 'list'
            ? 4
            : block.kind === 'table'
              ? 10
              : 8;

  const defaultMult =
    block.kind === 'heading1' || block.kind === 'heading2' || block.kind === 'heading3'
      ? 1.2
      : 1.15;

  const lineHeightPt = pl?.lineHeightPt
    ? Math.max(fontSizePt * 1.05, pl.lineHeightPt)
    : fontSizePt * (pl?.lineHeightMultiple ?? defaultMult);

  return {
    beforePt: pl?.spaceBeforePt ?? defaultBefore,
    afterPt: pl?.spaceAfterPt ?? defaultAfter,
    lineHeightPt,
  };
}

/**
 * Estimates a DocBlock's rendered vertical height in typographic points (pt)
 * inside a Word paper content column of `contentWidthPt`.
 */
export function estimateBlockHeightPt(block: DocBlock, contentWidthPt: number): number {
  const { beforePt, afterPt, lineHeightPt } = resolveBlockSpacingPt(block);
  const fontSizePt = resolveBlockFontSizePt(block);
  const pl = block.printLayout;
  const indentLeft = pl?.indentLeftPt ?? (block.kind === 'list' ? ((pl?.listLevel ?? 0) + 1) * 18 : 0);
  const indentRight = pl?.indentRightPt ?? 0;
  const usableWidth = Math.max(96, contentWidthPt - indentLeft - indentRight);

  if (block.kind === 'image') {
    let imgHeightPt = 170;
    if (block.image?.widthPt && block.image?.heightPt) {
      const scale = block.image.widthPt > usableWidth ? usableWidth / block.image.widthPt : 1;
      imgHeightPt = Math.max(24, block.image.heightPt * scale);
    }
    return beforePt + imgHeightPt + afterPt;
  }

  if (block.kind === 'table' && block.tableRows && block.tableRows.length > 0) {
    const colCount = Math.max(1, ...block.tableRows.map((r) => r.length));
    const colWidths = block.tableLayout?.colWidthsPt;
    const totalGridW = colWidths?.reduce((acc, w) => acc + w, 0) ?? 0;

    let tableHeight = 4;
    for (const row of block.tableRows) {
      let maxCellLines = 1;
      for (let c = 0; c < row.length; c++) {
        const cellText = row[c] ?? '';
        const colRatio =
          colWidths && totalGridW > 0 && colWidths[c]
            ? colWidths[c] / totalGridW
            : 1 / colCount;
        const cellWidthPt = Math.max(36, usableWidth * colRatio - 10);
        const charsPerLine = Math.max(6, Math.floor(cellWidthPt / (fontSizePt * 0.5)));
        const paragraphs = cellText.split('\n');
        let cellLines = 0;
        for (const p of paragraphs) {
          cellLines += Math.max(1, Math.ceil(Math.max(1, p.length) / charsPerLine));
        }
        if (cellLines > maxCellLines) maxCellLines = cellLines;
      }
      tableHeight += maxCellLines * (fontSizePt * 1.25) + 8;
    }
    return beforePt + tableHeight + afterPt;
  }

  const avgCharPt = fontSizePt * (block.kind.startsWith('heading') ? 0.54 : 0.47);
  const charsPerLine = Math.max(12, Math.floor(usableWidth / Math.max(3.5, avgCharPt)));
  const rawLines = (block.text || ' ').split('\n');
  let totalLines = 0;
  for (const line of rawLines) {
    totalLines += Math.max(1, Math.ceil(Math.max(1, line.length) / charsPerLine));
  }

  let inlineImageExtra = 0;
  if (block.image) {
    const scale =
      block.image.widthPt && block.image.widthPt > usableWidth
        ? usableWidth / block.image.widthPt
        : 1;
    inlineImageExtra = block.image.heightPt ? block.image.heightPt * scale + 8 : 130;
  }

  return beforePt + totalLines * lineHeightPt + inlineImageExtra + afterPt;
}

function getEffectiveContentBox(layout: DocPageLayout): {
  contentWidthPt: number;
  contentHeightPt: number;
} {
  const columns = Math.max(1, layout.columns ?? 1);
  const columnGap = columns > 1 ? (layout.columnGapPt ?? 36) : 0;
  const totalInnerW = Math.max(180, layout.widthPt - layout.marginLeftPt - layout.marginRightPt);
  const contentWidthPt = Math.max(120, (totalInnerW - columnGap * (columns - 1)) / columns);
  // Apply a 0.88 vertical headroom factor so browser font metrics and inline redline
  // markers break cleanly before reaching the bottom paper margin / running footer.
  const singleColHeight = Math.max(
    200,
    (layout.heightPt - layout.marginTopPt - layout.marginBottomPt) * 0.88,
  );
  return {
    contentWidthPt,
    contentHeightPt: singleColHeight * columns,
  };
}

function isHeadingOrKeepNext(block: DocBlock): boolean {
  return (
    Boolean(block.printLayout?.keepWithNext) ||
    block.kind === 'heading1' ||
    block.kind === 'heading2' ||
    block.kind === 'heading3'
  );
}

/**
 * Paginates a single document's blocks into Word-accurate Print Pages,
 * honoring `<w:pageBreakBefore/>`, `<w:br w:type="page"/>`, Word's saved
 * `<w:lastRenderedPageBreak/>`, `<w:keepNext/>`, and physical paper height.
 */
export function paginateDocumentBlocks(
  blocks: DocBlock[],
  pageLayout: DocPageLayout,
  diffRowByBlockId: Map<number, DiffRow>,
): PrintPage[] {
  if (blocks.length === 0) {
    return [
      {
        pageNumber: 1,
        items: [],
        hasChanges: false,
        addedCount: 0,
        removedCount: 0,
        modifiedCount: 0,
        styleOnlyCount: 0,
      },
    ];
  }

  const { contentWidthPt, contentHeightPt } = getEffectiveContentBox(pageLayout);
  const hasWordSavedBreaks = blocks.some((b) => Boolean(b.printLayout?.lastRenderedPageBreak));
  // When Word embedded <w:lastRenderedPageBreak/> markers, give a modest overflow cushion so
  // we prefer Word's exact saved break positions instead of breaking 1 line early.
  const overflowLimitPt = hasWordSavedBreaks ? contentHeightPt * 1.18 : contentHeightPt;

  const heights = blocks.map((b) => {
    const base = estimateBlockHeightPt(b, contentWidthPt);
    const row = diffRowByBlockId.get(b.id);
    const badgeExtra = row?.styleChanges && row.styleChanges.length > 0 ? 8 : 0;
    return base + badgeExtra;
  });
  const pages: PrintPage[] = [];

  let currentItems: PrintPageBlockItem[] = [];
  let cursorY = 0;

  const flushPage = () => {
    let addedCount = 0;
    let removedCount = 0;
    let modifiedCount = 0;
    let styleOnlyCount = 0;
    for (const item of currentItems) {
      const r = item.diffRow;
      if (!r || r.type === 'equal') continue;
      if (r.type === 'insert') addedCount++;
      else if (r.type === 'delete') removedCount++;
      else if (r.isStyleOnlyChange) styleOnlyCount++;
      else modifiedCount++;
    }
    pages.push({
      pageNumber: pages.length + 1,
      items: currentItems,
      hasChanges: addedCount + removedCount + modifiedCount + styleOnlyCount > 0,
      addedCount,
      removedCount,
      modifiedCount,
      styleOnlyCount,
    });
    currentItems = [];
    cursorY = 0;
  };

  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i];
    const h = heights[i];
    const pl = block.printLayout;

    const wantsExplicitBreak = Boolean(pl?.pageBreakBefore || pl?.lastRenderedPageBreak);
    if (wantsExplicitBreak && currentItems.length > 0) {
      flushPage();
    }

    // Prevent orphaned headings (`keepWithNext`) at the very bottom of a page
    const nextLookahead =
      isHeadingOrKeepNext(block) && i + 1 < blocks.length
        ? Math.min(heights[i + 1], 48)
        : 0;

    if (currentItems.length > 0 && cursorY + h + nextLookahead > overflowLimitPt) {
      flushPage();
    }

    currentItems.push({
      block,
      diffRow: diffRowByBlockId.get(block.id) ?? null,
    });
    cursorY += h;
  }

  if (currentItems.length > 0) {
    flushPage();
  }

  return pages;
}

/**
 * Paginates unified redline DiffRows onto single-sheet Word pages
 * (like Microsoft Word "Simple/All Markup" Print Layout).
 */
function paginateUnifiedRows(rows: DiffRow[], pageLayout: DocPageLayout): UnifiedPrintPage[] {
  if (rows.length === 0) {
    return [
      {
        pageNumber: 1,
        rows: [],
        hasChanges: false,
        changeCount: 0,
        changedRowIds: [],
      },
    ];
  }

  const { contentWidthPt, contentHeightPt } = getEffectiveContentBox(pageLayout);
  const hasWordSavedBreaks = rows.some((r) =>
    Boolean((r.newBlock ?? r.oldBlock)?.printLayout?.lastRenderedPageBreak),
  );
  const overflowLimitPt = hasWordSavedBreaks ? contentHeightPt * 1.18 : contentHeightPt;

  const heights = rows.map((r) => {
    const primary = r.newBlock ?? r.oldBlock;
    if (!primary) return 18;
    const base = estimateBlockHeightPt(primary, contentWidthPt);
    const badgeExtra = r.styleChanges && r.styleChanges.length > 0 ? 8 : 0;
    // Modified paragraphs with inline deletions + insertions expand slightly (~15%)
    return (r.type === 'modify' && !r.isStyleOnlyChange ? base * 1.15 : base) + badgeExtra;
  });

  const pages: UnifiedPrintPage[] = [];
  let currentRows: DiffRow[] = [];
  let cursorY = 0;

  const flush = () => {
    const changedRowIds: number[] = [];
    for (const r of currentRows) {
      if (r.type !== 'equal') changedRowIds.push(r.id);
    }
    pages.push({
      pageNumber: pages.length + 1,
      rows: currentRows,
      hasChanges: changedRowIds.length > 0,
      changeCount: changedRowIds.length,
      changedRowIds,
    });
    currentRows = [];
    cursorY = 0;
  };

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const primary = row.newBlock ?? row.oldBlock;
    const pl = primary?.printLayout;
    const h = heights[i];

    const wantsBreak = Boolean(pl?.pageBreakBefore || pl?.lastRenderedPageBreak);
    if (wantsBreak && currentRows.length > 0) {
      flush();
    }

    const nextLookahead =
      primary && isHeadingOrKeepNext(primary) && i + 1 < rows.length
        ? Math.min(heights[i + 1], 48)
        : 0;

    if (currentRows.length > 0 && cursorY + h + nextLookahead > overflowLimitPt) {
      flush();
    }

    currentRows.push(row);
    cursorY += h;
  }

  if (currentRows.length > 0) {
    flush();
  }

  return pages;
}

/**
 * Builds the complete Word Print Layout comparison plan for two parsed documents
 * and their computed diff, indexing every DiffRow to its exact print page so
 * changed pages can be rendered first while identical pages are skipped until needed.
 */
export function paginateDocxForPrint(
  docA: ParsedDocument,
  docB: ParsedDocument,
  diff: DiffResult,
): DocxPrintPlan {
  const layoutA = docA.pageLayout ?? DEFAULT_DOC_PAGE_LAYOUT;
  const layoutB = docB.pageLayout ?? DEFAULT_DOC_PAGE_LAYOUT;

  const rowByOldId = new Map<number, DiffRow>();
  const rowByNewId = new Map<number, DiffRow>();
  for (const row of diff.rows) {
    if (row.oldBlock) rowByOldId.set(row.oldBlock.id, row);
    if (row.newBlock) rowByNewId.set(row.newBlock.id, row);
  }

  const pagesA = paginateDocumentBlocks(docA.blocks, layoutA, rowByOldId);
  const pagesB = paginateDocumentBlocks(docB.blocks, layoutB, rowByNewId);
  const totalPages = Math.max(pagesA.length, pagesB.length, 1);

  const pagePairs: PrintPagePair[] = [];
  const changedPageNumbers: number[] = [];
  const rowIdToPageNumber = new Map<number, number>();

  for (let i = 0; i < totalPages; i++) {
    const pageNumber = i + 1;
    const pageA = pagesA[i] ?? null;
    const pageB = pagesB[i] ?? null;

    const changedRowSet = new Set<number>();
    if (pageA) {
      for (const item of pageA.items) {
        if (item.diffRow) {
          if (!rowIdToPageNumber.has(item.diffRow.id)) {
            rowIdToPageNumber.set(item.diffRow.id, pageNumber);
          }
          if (item.diffRow.type !== 'equal') {
            changedRowSet.add(item.diffRow.id);
          }
        }
      }
    }
    if (pageB) {
      for (const item of pageB.items) {
        if (item.diffRow) {
          if (!rowIdToPageNumber.has(item.diffRow.id)) {
            rowIdToPageNumber.set(item.diffRow.id, pageNumber);
          }
          if (item.diffRow.type !== 'equal') {
            changedRowSet.add(item.diffRow.id);
          }
        }
      }
    }

    const isExtraOrRemovedPage = (pageA === null && pageB !== null) || (pageA !== null && pageB === null);
    const hasChanges = changedRowSet.size > 0 || isExtraOrRemovedPage;
    if (hasChanges) {
      changedPageNumbers.push(pageNumber);
    }

    pagePairs.push({
      pageNumber,
      pageA,
      pageB,
      hasChanges,
      changeCount: changedRowSet.size,
      changedRowIds: Array.from(changedRowSet),
    });
  }

  const unifiedPages = paginateUnifiedRows(diff.rows, layoutB);
  const unifiedChangedPageNumbers: number[] = [];
  const rowIdToUnifiedPageNumber = new Map<number, number>();

  for (const up of unifiedPages) {
    if (up.hasChanges) unifiedChangedPageNumbers.push(up.pageNumber);
    for (const r of up.rows) {
      if (!rowIdToUnifiedPageNumber.has(r.id)) {
        rowIdToUnifiedPageNumber.set(r.id, up.pageNumber);
      }
    }
  }

  return {
    layoutA,
    layoutB,
    pagePairs,
    unifiedPages,
    totalPages,
    changedPageCount: changedPageNumbers.length,
    changedPageNumbers,
    unifiedTotalPages: unifiedPages.length,
    unifiedChangedPageCount: unifiedChangedPageNumbers.length,
    unifiedChangedPageNumbers,
    rowIdToPageNumber,
    rowIdToUnifiedPageNumber,
  };
}

/**
 * Builds the visible print-sheet list for either `'changes'` (changed pages first,
 * collapsing unchanged page runs into expandable gap markers) or `'all'` mode.
 */
export function buildVisiblePrintItems(
  totalPages: number,
  changedPageNumbers: ReadonlyArray<number>,
  scope: 'changes' | 'all',
  expandedGapIds: ReadonlySet<string> = new Set(),
): PrintDisplayItem[] {
  if (totalPages <= 0) return [];

  if (scope === 'all') {
    const all: PrintDisplayItem[] = [];
    for (let p = 1; p <= totalPages; p++) {
      all.push({ kind: 'page', pageNumber: p });
    }
    return all;
  }

  if (changedPageNumbers.length === 0) {
    return [];
  }

  const changedSet = new Set(changedPageNumbers);
  const items: PrintDisplayItem[] = [];
  let p = 1;

  while (p <= totalPages) {
    if (changedSet.has(p)) {
      items.push({ kind: 'page', pageNumber: p });
      p++;
    } else {
      const startPage = p;
      while (p <= totalPages && !changedSet.has(p)) {
        p++;
      }
      const endPage = p - 1;
      const gapId = `${startPage}-${endPage}`;
      if (expandedGapIds.has(gapId)) {
        for (let gp = startPage; gp <= endPage; gp++) {
          items.push({ kind: 'page', pageNumber: gp });
        }
      } else {
        items.push({
          kind: 'gap',
          gapId,
          startPage,
          endPage,
          count: endPage - startPage + 1,
        });
      }
    }
  }

  return items;
}
