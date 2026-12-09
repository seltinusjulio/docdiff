import { DEFAULT_DOC_PAGE_LAYOUT, WORD_DEFAULT_CELL_MARGIN_PT } from '../engine/docxPrintMeta';
import type {
  BlockStyle,
  DiffResult,
  DiffRow,
  DocBlock,
  DocPageLayout,
  DocRun,
  ParsedDocument,
  TabStopDef,
  WordSpan,
  WordSpanType,
} from '../types/diff';

/** Word's single-spaced line box (w:line="240" auto) includes font ascent/descent/leading (~1.15× fontSize). */
const WORD_AUTO_LINE_METRIC_RATIO = 1.15;

export interface PrintPageBlockItem {
  block: DocBlock;
  diffRow: DiffRow | null;
}

export interface PrintPage {
  pageNumber: number;
  /** 1-based page number within its Word section (used for <w:titlePg/> first-page headers/footers) */
  sectionPageNumber: number;
  /** Active physical Word section layout (portrait/landscape, margins, headers/footers) for this page */
  layout: DocPageLayout;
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
  sectionPageNumber: number;
  layout: DocPageLayout;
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

export interface StyledWordSpan {
  type: WordSpanType;
  text: string;
  style?: BlockStyle;
}

/**
 * Projects inline diff spans onto a paragraph's authentic OOXML runs (`DocRun[]`)
 * in linear O(N) time so modified paragraphs preserve every run's exact Word font,
 * size, weight, italic, color, superscript/subscript, and caps alongside redline marks.
 */
export function projectDiffSpansOntoRuns(
  spans: ReadonlyArray<WordSpan>,
  side: 'A' | 'B' | 'unified',
  oldRuns?: ReadonlyArray<DocRun>,
  newRuns?: ReadonlyArray<DocRun>,
): StyledWordSpan[] {
  if (spans.length === 0) return [];

  const buildSingleSide = (
    targetSpans: ReadonlyArray<WordSpan>,
    runs: ReadonlyArray<DocRun> | undefined,
  ): StyledWordSpan[] => {
    if (!runs || runs.length === 0) {
      return targetSpans.map((s) => ({ type: s.type, text: s.text }));
    }
    const runConcat = runs.map((r) => r.text).join('');
    const spanConcat = targetSpans.map((s) => s.text).join('');
    if (runConcat !== spanConcat) {
      return targetSpans.map((s) => ({ type: s.type, text: s.text }));
    }

    const out: StyledWordSpan[] = [];
    let rIdx = 0;
    let rOff = 0;

    for (const span of targetSpans) {
      let remaining = span.text.length;
      let sOff = 0;
      while (remaining > 0 && rIdx < runs.length) {
        const run = runs[rIdx];
        const avail = run.text.length - rOff;
        if (avail <= 0) {
          rIdx++;
          rOff = 0;
          continue;
        }
        const take = Math.min(remaining, avail);
        const slice = span.text.slice(sOff, sOff + take);
        if (slice.length > 0) {
          out.push({
            type: span.type,
            text: slice,
            ...(run.style ? { style: run.style } : {}),
          });
        }
        sOff += take;
        rOff += take;
        remaining -= take;
        if (rOff >= run.text.length) {
          rIdx++;
          rOff = 0;
        }
      }
      if (remaining > 0) {
        out.push({ type: span.type, text: span.text.slice(sOff) });
      }
    }
    return out;
  };

  if (side === 'A') {
    return buildSingleSide(
      spans.filter((s) => s.type !== 'insert'),
      oldRuns,
    );
  }
  if (side === 'B') {
    return buildSingleSide(
      spans.filter((s) => s.type !== 'delete'),
      newRuns,
    );
  }

  // Unified mode: dual-cursor sweep matching deleted spans against oldRuns and equal/insert spans against newRuns
  const hasOld = Boolean(oldRuns && oldRuns.length > 0);
  const hasNew = Boolean(newRuns && newRuns.length > 0);
  if (!hasOld && !hasNew) {
    return spans.map((s) => ({ type: s.type, text: s.text }));
  }

  const oldConcat = hasOld ? oldRuns!.map((r) => r.text).join('') : '';
  const newConcat = hasNew ? newRuns!.map((r) => r.text).join('') : '';
  const expectedOld = spans
    .filter((s) => s.type !== 'insert')
    .map((s) => s.text)
    .join('');
  const expectedNew = spans
    .filter((s) => s.type !== 'delete')
    .map((s) => s.text)
    .join('');

  const canUseOld = hasOld && oldConcat === expectedOld;
  const canUseNew = hasNew && newConcat === expectedNew;
  if (!canUseOld && !canUseNew) {
    return spans.map((s) => ({ type: s.type, text: s.text }));
  }

  const makeCursor = (runs: ReadonlyArray<DocRun>) => {
    let idx = 0;
    let off = 0;
    return {
      advance(len: number, type: WordSpanType, emit: boolean): StyledWordSpan[] {
        const res: StyledWordSpan[] = [];
        let rem = len;
        while (rem > 0 && idx < runs.length) {
          const run = runs[idx];
          const avail = run.text.length - off;
          if (avail <= 0) {
            idx++;
            off = 0;
            continue;
          }
          const take = Math.min(rem, avail);
          if (emit) {
            res.push({
              type,
              text: run.text.slice(off, off + take),
              ...(run.style ? { style: run.style } : {}),
            });
          }
          off += take;
          rem -= take;
          if (off >= run.text.length) {
            idx++;
            off = 0;
          }
        }
        return res;
      },
    };
  };

  const oldCursor = canUseOld ? makeCursor(oldRuns!) : null;
  const newCursor = canUseNew ? makeCursor(newRuns!) : null;
  const out: StyledWordSpan[] = [];

  for (const span of spans) {
    const len = span.text.length;
    if (len === 0) continue;
    if (span.type === 'equal') {
      if (newCursor) {
        out.push(...newCursor.advance(len, 'equal', true));
        oldCursor?.advance(len, 'equal', false);
      } else if (oldCursor) {
        out.push(...oldCursor.advance(len, 'equal', true));
      } else {
        out.push({ type: 'equal', text: span.text });
      }
    } else if (span.type === 'delete') {
      if (oldCursor) {
        out.push(...oldCursor.advance(len, 'delete', true));
      } else {
        out.push({ type: 'delete', text: span.text });
      }
    } else {
      // insert
      if (newCursor) {
        out.push(...newCursor.advance(len, 'insert', true));
      } else {
        out.push({ type: 'insert', text: span.text });
      }
    }
  }

  return out;
}

export interface TabbedLineSegment {
  /** Tab stop reached before this segment (undefined for the initial segment before the first \t) */
  tabStop?: TabStopDef;
  /** Styled spans inside this tab segment */
  spans: StyledWordSpan[];
}

/**
 * Splits a single line of `StyledWordSpan[]` at `\t` characters and resolves each
 * tab jump to its matching OOXML `<w:tabs>` stop or next `defaultTabStopPt` grid stop.
 */
export function resolveTabbedLineSegments(
  lineSpans: ReadonlyArray<StyledWordSpan>,
  tabs: ReadonlyArray<TabStopDef> | undefined,
  defaultTabStopPt = 36,
  baseFontSizePt = 11,
  initialCursorPt = 0,
): TabbedLineSegment[] {
  const rawGroups: StyledWordSpan[][] = [[]];
  for (const sp of lineSpans) {
    if (!sp.text.includes('\t')) {
      rawGroups[rawGroups.length - 1].push(sp);
      continue;
    }
    const parts = sp.text.split('\t');
    for (let i = 0; i < parts.length; i++) {
      if (parts[i].length > 0) {
        rawGroups[rawGroups.length - 1].push({
          type: sp.type,
          text: parts[i],
          ...(sp.style ? { style: sp.style } : {}),
        });
      }
      if (i < parts.length - 1) {
        rawGroups.push([]);
      }
    }
  }

  const sortedTabs = tabs ? tabs.toSorted((a, b) => a.posPt - b.posPt) : [];
  const step = Math.max(12, defaultTabStopPt || 36);
  const segments: TabbedLineSegment[] = [];
  let cursorPt = initialCursorPt;

  const estimateSpanWidth = (spans: ReadonlyArray<StyledWordSpan>): number => {
    let w = 0;
    for (const s of spans) {
      const sz = s.style?.fontSizePt ?? baseFontSizePt;
      w += s.text.length * sz * 0.48;
    }
    return w;
  };

  for (let i = 0; i < rawGroups.length; i++) {
    const group = rawGroups[i];
    if (i === 0) {
      segments.push({ spans: group });
      cursorPt += estimateSpanWidth(group);
      continue;
    }

    // Find next explicit tab stop strictly greater than cursorPt, else snap to defaultTabStopPt grid
    const explicit = sortedTabs.find((t) => t.posPt > cursorPt + 1);
    const resolvedStop: TabStopDef = explicit ?? {
      posPt: Math.ceil((cursorPt + 1) / step) * step,
      align: 'left',
    };

    segments.push({ tabStop: resolvedStop, spans: group });
    const segW = estimateSpanWidth(group);
    if (resolvedStop.align === 'right') {
      cursorPt = resolvedStop.posPt;
    } else if (resolvedStop.align === 'center') {
      cursorPt = resolvedStop.posPt + segW / 2;
    } else {
      cursorPt = resolvedStop.posPt + segW;
    }
  }

  return segments;
}

export function resolveSectionLayout(
  docLayout: DocPageLayout,
  sectionIndex?: number,
): DocPageLayout {
  if (
    sectionIndex !== undefined &&
    docLayout.sections &&
    sectionIndex >= 0 &&
    sectionIndex < docLayout.sections.length
  ) {
    return docLayout.sections[sectionIndex];
  }
  return docLayout;
}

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

/**
 * Resolves exact Word paragraph spacing & line height in typographic points (pt).
 * Honors explicit `0pt` spacing from OOXML styles/paragraphs and applies Word's
 * authentic single-line font box ratio (~1.15×) for `lineRule="auto"` while
 * honoring `exact` and `atLeast` rules verbatim.
 */
export function resolveBlockSpacingPt(block: DocBlock): {
  beforePt: number;
  afterPt: number;
  lineHeightPt: number;
} {
  const fontSizePt = resolveBlockFontSizePt(block);
  const pl = block.printLayout;

  const defaultBefore =
    block.kind === 'heading1'
      ? 12
      : block.kind === 'heading2'
        ? 10
        : block.kind === 'heading3'
          ? 6
          : block.kind === 'table' || block.kind === 'image'
            ? 4
            : 0;

  const defaultAfter =
    block.kind === 'heading1'
      ? 4
      : block.kind === 'heading2'
        ? 3
        : block.kind === 'heading3'
          ? 2
          : block.kind === 'list'
            ? 3
            : block.kind === 'table'
              ? 8
              : 6;

  const defaultMult =
    block.kind === 'heading1' || block.kind === 'heading2' || block.kind === 'heading3'
      ? 1.15
      : 1.08;

  let lineHeightPt: number;
  if (pl?.lineHeightPt !== undefined) {
    if (pl.lineHeightRule === 'exact') {
      lineHeightPt = Math.max(fontSizePt * 0.85, pl.lineHeightPt);
    } else {
      lineHeightPt = Math.max(fontSizePt * WORD_AUTO_LINE_METRIC_RATIO, pl.lineHeightPt);
    }
  } else {
    const mult = pl?.lineHeightMultiple ?? defaultMult;
    lineHeightPt = fontSizePt * mult * WORD_AUTO_LINE_METRIC_RATIO;
  }

  return {
    beforePt: pl?.spaceBeforePt !== undefined ? pl.spaceBeforePt : defaultBefore,
    afterPt: pl?.spaceAfterPt !== undefined ? pl.spaceAfterPt : defaultAfter,
    lineHeightPt: Math.round(lineHeightPt * 100) / 100,
  };
}

/**
 * Estimates a DocBlock's rendered content height (excluding outer before/after margins,
 * which collapse between adjacent paragraphs in Word) in typographic points (pt).
 */
export function estimateBlockContentHeightPt(block: DocBlock, contentWidthPt: number): number {
  const { lineHeightPt } = resolveBlockSpacingPt(block);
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
    return imgHeightPt;
  }

  if (block.kind === 'table' && block.tableRows && block.tableRows.length > 0) {
    const colCount = Math.max(1, ...block.tableRows.map((r) => r.length));
    const colWidths = block.tableLayout?.colWidthsPt;
    const totalGridW = colWidths?.reduce((acc, w) => acc + w, 0) ?? 0;
    const cellMar = block.tableLayout?.cellMarginPt ?? WORD_DEFAULT_CELL_MARGIN_PT;
    const padY = cellMar.top + cellMar.bottom + 2;
    const padX = cellMar.left + cellMar.right;

    let tableHeight = 2;
    for (let r = 0; r < block.tableRows.length; r++) {
      const row = block.tableRows[r];
      const explicitRowH = block.tableLayout?.rowHeightsPt?.[r];
      let maxCellHeight = fontSizePt * 1.2 + padY;

      for (let c = 0; c < row.length; c++) {
        // Skip vertically merged continuation cells
        if (block.tableLayout?.cellRowSpans?.[r]?.[c] === 0) continue;

        const colSpan = block.tableLayout?.cellColSpans?.[r]?.[c] ?? 1;
        let colRatio = colSpan / colCount;
        if (colWidths && totalGridW > 0) {
          let spanW = 0;
          for (let s = 0; s < colSpan; s++) {
            spanW += colWidths[c + s] ?? totalGridW / colCount;
          }
          colRatio = spanW / totalGridW;
        }
        const cellWidthPt = Math.max(30, usableWidth * colRatio - padX);
        const cellStyle = block.tableCellStyles?.[r]?.[c];
        const cellFontPt = cellStyle?.fontSizePt ?? fontSizePt;
        const charsPerLine = Math.max(5, Math.floor(cellWidthPt / (cellFontPt * 0.48)));

        const richParas = block.tableLayout?.cellParagraphs?.[r]?.[c];
        let cellContentH = 0;
        if (richParas && richParas.length > 0) {
          for (const p of richParas) {
            const pSz = p.style?.fontSizePt ?? cellFontPt;
            const pLineH = p.lineHeightPt ?? pSz * (p.lineHeightMultiple ?? 1.05) * WORD_AUTO_LINE_METRIC_RATIO;
            const lines = Math.max(1, Math.ceil(Math.max(1, p.text.length) / charsPerLine));
            cellContentH += lines * pLineH + (p.spaceBeforePt ?? 0) + (p.spaceAfterPt ?? 0);
          }
        } else {
          const cellText = row[c] ?? '';
          const paragraphs = cellText.split('\n');
          let cellLines = 0;
          for (const p of paragraphs) {
            cellLines += Math.max(1, Math.ceil(Math.max(1, p.length) / charsPerLine));
          }
          cellContentH = cellLines * (cellFontPt * 1.2);
        }

        const totalCellH = cellContentH + padY;
        if (totalCellH > maxCellHeight) maxCellHeight = totalCellH;
      }

      if (explicitRowH) {
        tableHeight +=
          explicitRowH.rule === 'exact'
            ? explicitRowH.heightPt
            : Math.max(explicitRowH.heightPt, maxCellHeight);
      } else {
        tableHeight += maxCellHeight;
      }
    }
    return tableHeight;
  }

  const avgCharPt = fontSizePt * (block.kind.startsWith('heading') ? 0.52 : 0.46);
  const charsPerLine = Math.max(12, Math.floor(usableWidth / Math.max(3.5, avgCharPt)));
  const rawLines = (block.text || ' ').split('\n');
  let totalLines = 0;
  for (const line of rawLines) {
    // Tabs expand visual line width slightly, but stay on one line unless content wraps
    const effectiveLen = line.replace(/\t/g, '    ').length;
    totalLines += Math.max(1, Math.ceil(Math.max(1, effectiveLen) / charsPerLine));
  }

  let inlineImageExtra = 0;
  if (block.image) {
    const scale =
      block.image.widthPt && block.image.widthPt > usableWidth
        ? usableWidth / block.image.widthPt
        : 1;
    inlineImageExtra = block.image.heightPt ? block.image.heightPt * scale + 6 : 130;
  }

  return totalLines * lineHeightPt + inlineImageExtra;
}

/**
 * Convenience helper returning total estimated block height including before/after spacing.
 */
export function estimateBlockHeightPt(block: DocBlock, contentWidthPt: number): number {
  const { beforePt, afterPt } = resolveBlockSpacingPt(block);
  return beforePt + estimateBlockContentHeightPt(block, contentWidthPt) + afterPt;
}

function getEffectiveContentBox(layout: DocPageLayout): {
  contentWidthPt: number;
  contentHeightPt: number;
} {
  const columns = Math.max(1, layout.columns ?? 1);
  const columnGap = columns > 1 ? (layout.columnGapPt ?? 36) : 0;
  const totalInnerW = Math.max(180, layout.widthPt - layout.marginLeftPt - layout.marginRightPt);
  const contentWidthPt = Math.max(120, (totalInnerW - columnGap * (columns - 1)) / columns);
  // 0.97 hairline guard matches Word's physical printable band instead of shrinking pages by 12%
  const singleColHeight = Math.max(
    200,
    (layout.heightPt - layout.marginTopPt - layout.marginBottomPt) * 0.97,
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
 * honoring multi-section `<w:sectPr>` page layouts, `<w:pageBreakBefore/>`,
 * `<w:br w:type="page"/>`, Word's saved `<w:lastRenderedPageBreak/>`,
 * collapsed vertical margins, and `<w:keepNext/>`.
 */
export function paginateDocumentBlocks(
  blocks: DocBlock[],
  docLayout: DocPageLayout,
  diffRowByBlockId: Map<number, DiffRow>,
): PrintPage[] {
  const firstLayout = resolveSectionLayout(docLayout, 0);
  if (blocks.length === 0) {
    return [
      {
        pageNumber: 1,
        sectionPageNumber: 1,
        layout: firstLayout,
        items: [],
        hasChanges: false,
        addedCount: 0,
        removedCount: 0,
        modifiedCount: 0,
        styleOnlyCount: 0,
      },
    ];
  }

  const hasWordSavedBreaks = blocks.some((b) => Boolean(b.printLayout?.lastRenderedPageBreak));
  const pages: PrintPage[] = [];

  let activeSectionIdx = blocks[0].printLayout?.sectionIndex ?? 0;
  let activeLayout = resolveSectionLayout(docLayout, activeSectionIdx);
  let activeBox = getEffectiveContentBox(activeLayout);
  let sectionPageCounter = 1;

  let currentItems: PrintPageBlockItem[] = [];
  let cursorY = 0;
  let prevAfterPt = 0;

  const flushPage = (nextSectionIdx?: number) => {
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
      sectionPageNumber: sectionPageCounter,
      layout: activeLayout,
      items: currentItems,
      hasChanges: addedCount + removedCount + modifiedCount + styleOnlyCount > 0,
      addedCount,
      removedCount,
      modifiedCount,
      styleOnlyCount,
    });
    currentItems = [];
    cursorY = 0;
    prevAfterPt = 0;

    if (nextSectionIdx !== undefined && nextSectionIdx !== activeSectionIdx) {
      activeSectionIdx = nextSectionIdx;
      activeLayout = resolveSectionLayout(docLayout, activeSectionIdx);
      activeBox = getEffectiveContentBox(activeLayout);
      sectionPageCounter = 1;
    } else {
      sectionPageCounter += 1;
    }
  };

  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i];
    const pl = block.printLayout;
    const blkSectionIdx = pl?.sectionIndex ?? activeSectionIdx;

    const wantsSectionBreak = Boolean(pl?.sectionBreakBefore && blkSectionIdx !== activeSectionIdx);
    const wantsExplicitBreak = Boolean(pl?.pageBreakBefore || pl?.lastRenderedPageBreak);

    if ((wantsSectionBreak || wantsExplicitBreak) && currentItems.length > 0) {
      flushPage(blkSectionIdx);
    } else if (blkSectionIdx !== activeSectionIdx && currentItems.length === 0) {
      activeSectionIdx = blkSectionIdx;
      activeLayout = resolveSectionLayout(docLayout, activeSectionIdx);
      activeBox = getEffectiveContentBox(activeLayout);
      sectionPageCounter = 1;
    }

    const { beforePt, afterPt } = resolveBlockSpacingPt(block);
    const contentH = estimateBlockContentHeightPt(block, activeBox.contentWidthPt);
    const row = diffRowByBlockId.get(block.id);
    const badgeExtra = row?.styleChanges && row.styleChanges.length > 0 ? 6 : 0;
    const collapsedTopGap =
      currentItems.length === 0 ? beforePt : Math.max(prevAfterPt, beforePt);
    const stepH = collapsedTopGap + contentH + badgeExtra;

    // When Word embedded <w:lastRenderedPageBreak/> markers, trust Word's exact page breaks
    // with a generous overflow ceiling so we never split a Word page prematurely.
    const overflowLimitPt = hasWordSavedBreaks
      ? activeBox.contentHeightPt * 1.45
      : activeBox.contentHeightPt;

    // Prevent orphaned headings (`keepWithNext`) at the very bottom of a page
    let nextLookahead = 0;
    if (isHeadingOrKeepNext(block) && i + 1 < blocks.length) {
      const nextH = estimateBlockContentHeightPt(blocks[i + 1], activeBox.contentWidthPt);
      nextLookahead = Math.min(nextH, 42);
    }

    if (currentItems.length > 0 && cursorY + stepH + nextLookahead > overflowLimitPt) {
      flushPage(blkSectionIdx);
    }

    const effectiveTopGap =
      currentItems.length === 0 ? beforePt : Math.max(prevAfterPt, beforePt);
    currentItems.push({
      block,
      diffRow: row ?? null,
    });
    cursorY += effectiveTopGap + contentH + badgeExtra;
    prevAfterPt = afterPt;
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
function paginateUnifiedRows(rows: DiffRow[], docLayout: DocPageLayout): UnifiedPrintPage[] {
  const firstLayout = resolveSectionLayout(docLayout, 0);
  if (rows.length === 0) {
    return [
      {
        pageNumber: 1,
        sectionPageNumber: 1,
        layout: firstLayout,
        rows: [],
        hasChanges: false,
        changeCount: 0,
        changedRowIds: [],
      },
    ];
  }

  const hasWordSavedBreaks = rows.some((r) =>
    Boolean((r.newBlock ?? r.oldBlock)?.printLayout?.lastRenderedPageBreak),
  );

  const pages: UnifiedPrintPage[] = [];
  let activeSectionIdx = (rows[0].newBlock ?? rows[0].oldBlock)?.printLayout?.sectionIndex ?? 0;
  let activeLayout = resolveSectionLayout(docLayout, activeSectionIdx);
  let activeBox = getEffectiveContentBox(activeLayout);
  let sectionPageCounter = 1;

  let currentRows: DiffRow[] = [];
  let cursorY = 0;
  let prevAfterPt = 0;

  const flush = (nextSectionIdx?: number) => {
    const changedRowIds: number[] = [];
    for (const r of currentRows) {
      if (r.type !== 'equal') changedRowIds.push(r.id);
    }
    pages.push({
      pageNumber: pages.length + 1,
      sectionPageNumber: sectionPageCounter,
      layout: activeLayout,
      rows: currentRows,
      hasChanges: changedRowIds.length > 0,
      changeCount: changedRowIds.length,
      changedRowIds,
    });
    currentRows = [];
    cursorY = 0;
    prevAfterPt = 0;

    if (nextSectionIdx !== undefined && nextSectionIdx !== activeSectionIdx) {
      activeSectionIdx = nextSectionIdx;
      activeLayout = resolveSectionLayout(docLayout, activeSectionIdx);
      activeBox = getEffectiveContentBox(activeLayout);
      sectionPageCounter = 1;
    } else {
      sectionPageCounter += 1;
    }
  };

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const primary = row.newBlock ?? row.oldBlock;
    const pl = primary?.printLayout;
    const rowSectionIdx = pl?.sectionIndex ?? activeSectionIdx;

    const wantsSectionBreak = Boolean(pl?.sectionBreakBefore && rowSectionIdx !== activeSectionIdx);
    const wantsBreak = Boolean(pl?.pageBreakBefore || pl?.lastRenderedPageBreak);
    if ((wantsSectionBreak || wantsBreak) && currentRows.length > 0) {
      flush(rowSectionIdx);
    } else if (rowSectionIdx !== activeSectionIdx && currentRows.length === 0) {
      activeSectionIdx = rowSectionIdx;
      activeLayout = resolveSectionLayout(docLayout, activeSectionIdx);
      activeBox = getEffectiveContentBox(activeLayout);
      sectionPageCounter = 1;
    }

    const { beforePt, afterPt } = primary
      ? resolveBlockSpacingPt(primary)
      : { beforePt: 0, afterPt: 6 };
    const baseH = primary ? estimateBlockContentHeightPt(primary, activeBox.contentWidthPt) : 14;
    const badgeExtra = row.styleChanges && row.styleChanges.length > 0 ? 6 : 0;
    const contentH =
      (row.type === 'modify' && !row.isStyleOnlyChange ? baseH * 1.12 : baseH) + badgeExtra;
    const collapsedTopGap =
      currentRows.length === 0 ? beforePt : Math.max(prevAfterPt, beforePt);

    const overflowLimitPt = hasWordSavedBreaks
      ? activeBox.contentHeightPt * 1.45
      : activeBox.contentHeightPt;

    let nextLookahead = 0;
    if (primary && isHeadingOrKeepNext(primary) && i + 1 < rows.length) {
      const nextPrimary = rows[i + 1].newBlock ?? rows[i + 1].oldBlock;
      if (nextPrimary) {
        nextLookahead = Math.min(
          estimateBlockContentHeightPt(nextPrimary, activeBox.contentWidthPt),
          42,
        );
      }
    }

    if (currentRows.length > 0 && cursorY + collapsedTopGap + contentH + nextLookahead > overflowLimitPt) {
      flush(rowSectionIdx);
    }

    const effectiveTopGap =
      currentRows.length === 0 ? beforePt : Math.max(prevAfterPt, beforePt);
    currentRows.push(row);
    cursorY += effectiveTopGap + contentH;
    prevAfterPt = afterPt;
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

    const isExtraOrRemovedPage =
      (pageA === null && pageB !== null) || (pageA !== null && pageB === null);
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
