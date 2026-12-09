import React, {
  forwardRef,
  useCallback,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  useTransition,
} from 'react';
import {
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Columns2,
  Eye,
  EyeOff,
  FileText,
  Maximize2,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type {
  BlockStyle,
  CompareMode,
  DiffResult,
  DiffRow,
  DocBlock,
  DocPageLayout,
  ParsedDocument,
  TableCellDiff,
  WordSpan,
} from '../types/diff';
import {
  buildVisiblePrintItems,
  paginateDocxForPrint,
  resolveBlockFontSizePt,
  resolveBlockSpacingPt,
  type DocxPrintPlan,
  type PrintPage,
  type PrintPagePair,
  type UnifiedPrintPage,
} from '../utils/docxPrintPagination';
import { DEFAULT_DOC_PAGE_LAYOUT } from '../engine/docxPrintMeta';
import { buildDocumentFontStack } from '../utils/fontStyle';

export interface DocxPrintHandle {
  scrollToRow: (rowId: number) => void;
}

type PrintScope = 'changes' | 'all';
type PrintLayoutMode = 'side-by-side' | 'redline';

interface DocxPrintDiffViewportProps {
  docA: ParsedDocument;
  docB: ParsedDocument;
  diff: DiffResult;
  compareMode: CompareMode;
  activeRowId: number | null;
  onSelectRow?: (row: DiffRow) => void;
}

/** Standard CSS print conversion: 96 CSS px per inch / 72 typographic pt per inch */
const PT_TO_PX = 96 / 72;
const ZOOM_PRESETS = [0.55, 0.7, 0.85, 1.0, 1.2] as const;
const DEFAULT_WORD_FONT = '"Calibri", "Segoe UI", "Liberation Sans", var(--font-sans), sans-serif';

function resolveWordFontFamily(family?: string): string {
  return buildDocumentFontStack(family) ?? DEFAULT_WORD_FONT;
}

function resolveTextCss(style?: BlockStyle): React.CSSProperties {
  if (!style) return {};
  const decorations: string[] = [];
  if (style.underline) decorations.push('underline');
  if (style.strike) decorations.push('line-through');

  return {
    fontFamily: style.fontFamily ? resolveWordFontFamily(style.fontFamily) : undefined,
    fontSize: style.fontSizePt ? `${style.fontSizePt}pt` : undefined,
    fontWeight: style.bold ? 700 : undefined,
    fontStyle: style.italic ? 'italic' : undefined,
    textDecoration: decorations.length > 0 ? decorations.join(' ') : undefined,
    color: style.color ?? undefined,
    backgroundColor: style.highlight ?? undefined,
  };
}

function renderInlineWordSpans(
  spans: WordSpan[],
  side: 'A' | 'B' | 'unified',
  showHighlights: boolean,
): React.ReactNode {
  return spans.map((span, idx) => {
    if (span.type === 'equal') {
      return <React.Fragment key={idx}>{span.text}</React.Fragment>;
    }
    if (span.type === 'delete') {
      if (side === 'B') return null;
      if (!showHighlights) {
        return side === 'unified' ? null : <React.Fragment key={idx}>{span.text}</React.Fragment>;
      }
      return (
        <del
          key={idx}
          className="rounded-[2px] bg-rose-100/85 px-[1px] text-rose-900 line-through decoration-rose-600 decoration-[1.25px]"
        >
          {span.text}
        </del>
      );
    }
    // insert
    if (side === 'A') return null;
    if (!showHighlights) {
      return <React.Fragment key={idx}>{span.text}</React.Fragment>;
    }
    return (
      <ins
        key={idx}
        className="rounded-[2px] bg-emerald-100/85 px-[1px] text-emerald-950 underline decoration-emerald-600 decoration-[1.5px] underline-offset-2"
      >
        {span.text}
      </ins>
    );
  });
}

function renderPlainBlockRuns(block: DocBlock): React.ReactNode {
  if (block.runs && block.runs.length > 0) {
    return block.runs.map((run, idx) => (
      <span key={idx} style={resolveTextCss(run.style)}>
        {run.text}
      </span>
    ));
  }
  return block.text;
}

function renderTableCellContent(
  cell: TableCellDiff | undefined,
  fallbackText: string,
  side: 'A' | 'B' | 'unified',
  showHighlights: boolean,
): React.ReactNode {
  if (!cell || !showHighlights) {
    return fallbackText;
  }
  if (side === 'A' && cell.oldSpans && cell.oldSpans.length > 0) {
    return renderInlineWordSpans(cell.oldSpans, 'A', true);
  }
  if (side === 'B' && cell.newSpans && cell.newSpans.length > 0) {
    return renderInlineWordSpans(cell.newSpans, 'B', true);
  }
  if (side === 'unified' && cell.unifiedSpans && cell.unifiedSpans.length > 0) {
    return renderInlineWordSpans(cell.unifiedSpans, 'unified', true);
  }
  if (cell.type === 'delete' && (side === 'A' || side === 'unified')) {
    return (
      <del className="rounded-[2px] bg-rose-100/80 text-rose-900 line-through decoration-rose-600">
        {cell.oldText ?? fallbackText}
      </del>
    );
  }
  if (cell.type === 'insert' && (side === 'B' || side === 'unified')) {
    return (
      <ins className="rounded-[2px] bg-emerald-100/80 text-emerald-950 underline decoration-emerald-600 underline-offset-2">
        {cell.newText ?? fallbackText}
      </ins>
    );
  }
  return fallbackText;
}

interface PrintBlockProps {
  block: DocBlock;
  diffRow: DiffRow | null;
  side: 'A' | 'B' | 'unified';
  compareMode: CompareMode;
  showHighlights: boolean;
  isActive: boolean;
  onSelectRow?: (row: DiffRow) => void;
}

/**
 * Renders a single DocBlock on a physical Word print sheet with authentic OOXML
 * font, spacing, indentation, list numbering, table grid/shading, image dimensions,
 * and optional Microsoft Word Track Changes margin revision bar + inline redlining.
 */
const PrintSheetBlock: React.FC<PrintBlockProps> = React.memo(
  ({ block, diffRow, side, compareMode, showHighlights, isActive, onSelectRow }) => {
    const fontSizePt = resolveBlockFontSizePt(block);
    const { beforePt, afterPt, lineHeightPt } = resolveBlockSpacingPt(block);
    const pl = block.printLayout;
    const isChanged = Boolean(diffRow && diffRow.type !== 'equal');
    const rowType = diffRow?.type ?? 'equal';
    const isStyleOnly = Boolean(diffRow?.isStyleOnlyChange);

    // Word-style left margin revision bar color (positioned in the paper's left margin gutter)
    let marginBarColor: string | null = null;
    if (showHighlights && isChanged) {
      if (rowType === 'insert') marginBarColor = '#10B981';
      else if (rowType === 'delete') marginBarColor = '#E11D48';
      else if (isStyleOnly) marginBarColor = '#F59E0B';
      else marginBarColor = side === 'A' ? '#E11D48' : side === 'B' ? '#10B981' : '#D97706';
    }

    let blockHighlightBg: string | undefined;
    if (showHighlights && isChanged) {
      if (rowType === 'insert' && (side === 'B' || side === 'unified')) {
        blockHighlightBg = 'rgba(16, 185, 129, 0.08)';
      } else if (rowType === 'delete' && (side === 'A' || side === 'unified')) {
        blockHighlightBg = 'rgba(244, 63, 94, 0.08)';
      } else if (isStyleOnly && compareMode === 'full') {
        blockHighlightBg = 'rgba(245, 158, 11, 0.10)';
      }
    }

    const baseTypography: React.CSSProperties = {
      fontFamily: resolveWordFontFamily(block.style?.fontFamily),
      fontSize: `${fontSizePt}pt`,
      lineHeight: `${lineHeightPt}pt`,
      marginTop: `${beforePt}pt`,
      marginBottom: `${afterPt}pt`,
      paddingLeft: pl?.indentLeftPt ? `${pl.indentLeftPt}pt` : undefined,
      paddingRight: pl?.indentRightPt ? `${pl.indentRightPt}pt` : undefined,
      textIndent:
        block.kind !== 'list' && pl?.firstLineIndentPt ? `${pl.firstLineIndentPt}pt` : undefined,
      textAlign: block.style?.align ?? (block.kind === 'paragraph' ? 'left' : undefined),
      color: block.style?.color ?? '#0F172A',
      fontWeight:
        block.style?.bold !== undefined
          ? block.style.bold
            ? 700
            : 400
          : block.kind === 'heading1' || block.kind === 'heading2' || block.kind === 'heading3'
            ? 700
            : 400,
      fontStyle: block.style?.italic ? 'italic' : undefined,
      backgroundColor: blockHighlightBg ?? pl?.shadingColor ?? block.style?.highlight ?? undefined,
      borderBottom: pl?.borderBottomColor ? `1pt solid ${pl.borderBottomColor}` : undefined,
      paddingBottom: pl?.borderBottomColor ? '3pt' : undefined,
    };

    const handleClick =
      diffRow && isChanged && onSelectRow ? () => onSelectRow(diffRow) : undefined;

    const wrapperOutline = isActive
      ? 'ring-2 ring-slate-900/80 ring-offset-2 rounded-[2px]'
      : isChanged && onSelectRow
        ? 'cursor-pointer hover:outline hover:outline-1 hover:outline-slate-400/50 rounded-[2px]'
        : '';

    const marginBarEl = marginBarColor ? (
      <span
        aria-hidden="true"
        style={{
          position: 'absolute',
          left: '-14pt',
          top: '1pt',
          bottom: '1pt',
          width: '2.5pt',
          borderRadius: '1pt',
          backgroundColor: marginBarColor,
        }}
      />
    ) : null;

    // 1. TABLE BLOCK (Authentic Word grid, column ratios, cell shading & inline cell diffs)
    if (block.kind === 'table' && block.tableRows && block.tableRows.length > 0) {
      const tableLayout = block.tableLayout;
      const hasBorders = tableLayout?.hasBorders !== false;
      const borderColor = tableLayout?.borderColor ?? '#94A3B8';
      const colWidths = tableLayout?.colWidthsPt;
      const totalColW = colWidths?.reduce((acc, w) => acc + w, 0) ?? 0;

      // In unified redline mode, render diffRow.tableDiff rows so added & deleted rows appear together
      if (side === 'unified' && showHighlights && diffRow?.tableDiff) {
        const tDiff = diffRow.tableDiff;
        return (
          <div
            data-print-row-id={diffRow?.id}
            onClick={handleClick}
            className={`relative ${wrapperOutline}`}
            style={{ marginTop: `${beforePt}pt`, marginBottom: `${afterPt}pt` }}
          >
            {marginBarEl}
            <table
              className="w-full border-collapse"
              style={{
                fontFamily: resolveWordFontFamily(block.style?.fontFamily),
                fontSize: `${fontSizePt}pt`,
                lineHeight: `${fontSizePt * 1.25}pt`,
                tableLayout: colWidths && totalColW > 0 ? 'fixed' : 'auto',
              }}
            >
              {colWidths && totalColW > 0 && (
                <colgroup>
                  {colWidths.map((w, ci) => (
                    <col key={ci} style={{ width: `${(w / totalColW) * 100}%` }} />
                  ))}
                </colgroup>
              )}
              <tbody>
                {tDiff.rows.map((tr, ri) => {
                  const rowTint =
                    tr.type === 'insert'
                      ? 'rgba(16, 185, 129, 0.14)'
                      : tr.type === 'delete'
                        ? 'rgba(244, 63, 94, 0.14)'
                        : undefined;
                  return (
                    <tr key={ri} style={{ backgroundColor: rowTint }}>
                      {tr.cells.map((cell, ci) => {
                        const cellBg =
                          rowTint ??
                          (cell.type === 'insert'
                            ? 'rgba(16, 185, 129, 0.14)'
                            : cell.type === 'delete'
                              ? 'rgba(244, 63, 94, 0.14)'
                              : cell.type === 'style-only'
                                ? 'rgba(245, 158, 11, 0.16)'
                                : tableLayout?.cellShading?.[tr.newRowIndex ?? tr.oldRowIndex ?? ri]?.[ci]);
                        const styleObj = cell.newStyle ?? cell.oldStyle;
                        return (
                          <td
                            key={ci}
                            className="align-top break-words"
                            style={{
                              border: hasBorders ? `0.6pt solid ${borderColor}` : 'none',
                              padding: '3.5pt 5pt',
                              backgroundColor: cellBg,
                              ...resolveTextCss(styleObj),
                              textAlign: styleObj?.align,
                            }}
                          >
                            {renderTableCellContent(
                              cell,
                              cell.newText ?? cell.oldText ?? '',
                              'unified',
                              showHighlights,
                            )}
                          </td>
                        );
                      })}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        );
      }

      // Side A or Side B (or clean print preview without highlights)
      const diffRowsByOrigIdx = new Map<number, (typeof diffRow extends { tableDiff?: infer TD } ? TD : never) extends { rows: Array<infer TR> } ? TR : never>();
      if (diffRow?.tableDiff && showHighlights) {
        for (const tr of diffRow.tableDiff.rows) {
          const idx = side === 'A' ? tr.oldRowIndex : tr.newRowIndex;
          if (idx !== undefined) {
            diffRowsByOrigIdx.set(idx, tr as never);
          }
        }
      }

      return (
        <div
          data-print-row-id={diffRow?.id}
          onClick={handleClick}
          className={`relative ${wrapperOutline}`}
          style={{ marginTop: `${beforePt}pt`, marginBottom: `${afterPt}pt` }}
        >
          {marginBarEl}
          <table
            className="w-full border-collapse"
            style={{
              fontFamily: resolveWordFontFamily(block.style?.fontFamily),
              fontSize: `${fontSizePt}pt`,
              lineHeight: `${fontSizePt * 1.25}pt`,
              tableLayout: colWidths && totalColW > 0 ? 'fixed' : 'auto',
            }}
          >
            {colWidths && totalColW > 0 && (
              <colgroup>
                {colWidths.map((w, ci) => (
                  <col key={ci} style={{ width: `${(w / totalColW) * 100}%` }} />
                ))}
              </colgroup>
            )}
            <tbody>
              {block.tableRows.map((row, ri) => {
                const matchedDiffTr = diffRowsByOrigIdx.get(ri) as
                  | NonNullable<DiffRow['tableDiff']>['rows'][number]
                  | undefined;
                const wholeTableTint =
                  showHighlights && rowType === 'insert' && side === 'B'
                    ? 'rgba(16, 185, 129, 0.12)'
                    : showHighlights && rowType === 'delete' && side === 'A'
                      ? 'rgba(244, 63, 94, 0.12)'
                      : undefined;
                const rowTint =
                  wholeTableTint ??
                  (showHighlights && matchedDiffTr?.type === 'insert' && side === 'B'
                    ? 'rgba(16, 185, 129, 0.14)'
                    : showHighlights && matchedDiffTr?.type === 'delete' && side === 'A'
                      ? 'rgba(244, 63, 94, 0.14)'
                      : undefined);

                return (
                  <tr key={ri} style={{ backgroundColor: rowTint }}>
                    {row.map((cellText, ci) => {
                      const cellStyle = block.tableCellStyles?.[ri]?.[ci];
                      const cellDiff = matchedDiffTr?.cells[ci];
                      const colSpan = tableLayout?.cellColSpans?.[ri]?.[ci];
                      const shading = tableLayout?.cellShading?.[ri]?.[ci];
                      const cellTint =
                        rowTint ??
                        (showHighlights && cellDiff?.type === 'style-only'
                          ? 'rgba(245, 158, 11, 0.18)'
                          : showHighlights && cellDiff?.type === 'modify'
                            ? side === 'A'
                              ? 'rgba(244, 63, 94, 0.08)'
                              : 'rgba(16, 185, 129, 0.08)'
                            : shading);

                      return (
                        <td
                          key={ci}
                          colSpan={colSpan && colSpan > 1 ? colSpan : undefined}
                          className="align-top break-words"
                          style={{
                            border: hasBorders ? `0.6pt solid ${borderColor}` : 'none',
                            padding: '3.5pt 5pt',
                            backgroundColor: cellTint,
                            ...resolveTextCss(cellStyle),
                            textAlign: cellStyle?.align,
                            fontWeight:
                              cellStyle?.bold !== undefined
                                ? cellStyle.bold
                                  ? 700
                                  : 400
                                : ri === 0 && !shading
                                  ? 600
                                  : undefined,
                          }}
                        >
                          {renderTableCellContent(cellDiff, cellText, side, showHighlights)}
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      );
    }

    // 2. STANDALONE IMAGE BLOCK (Exact Word print dimensions from <wp:extent>)
    if (block.kind === 'image' && block.image) {
      const frameColor =
        showHighlights && isChanged
          ? rowType === 'insert'
            ? 'border-emerald-500 bg-emerald-50/40'
            : rowType === 'delete'
              ? 'border-rose-500 bg-rose-50/40'
              : 'border-amber-500 bg-amber-50/40'
          : 'border-transparent';

      const imgStyle: React.CSSProperties = {
        width: block.image.widthPt ? `${block.image.widthPt}pt` : undefined,
        maxWidth: '100%',
        height: block.image.widthPt && block.image.heightPt ? 'auto' : undefined,
        aspectRatio:
          block.image.widthPt && block.image.heightPt
            ? `${block.image.widthPt} / ${block.image.heightPt}`
            : undefined,
        maxHeight: block.image.heightPt ? `${block.image.heightPt}pt` : '260pt',
      };

      return (
        <figure
          data-print-row-id={diffRow?.id}
          onClick={handleClick}
          className={`relative ${wrapperOutline}`}
          style={{
            marginTop: `${beforePt}pt`,
            marginBottom: `${afterPt}pt`,
            textAlign: block.style?.align ?? 'center',
          }}
        >
          {marginBarEl}
          <div className={`inline-block rounded border p-1 ${frameColor}`}>
            {block.image.dataUrl ? (
              <img
                src={block.image.dataUrl}
                alt={block.image.altText ?? block.image.fileName}
                style={imgStyle}
                className="mx-auto block bg-slate-100/60 object-contain"
                draggable={false}
              />
            ) : (
              <div className="flex h-24 w-56 items-center justify-center rounded border border-dashed border-slate-300 bg-slate-50 px-3 text-[9pt] text-slate-500">
                {block.image.altText ?? block.image.fileName}
              </div>
            )}
          </div>
        </figure>
      );
    }

    // 3. PARAGRAPH, HEADING, OR LIST BLOCK
    let bodyContent: React.ReactNode;
    if (showHighlights && diffRow && rowType === 'modify' && !isStyleOnly) {
      if (side === 'A' && diffRow.oldSpans) {
        bodyContent = renderInlineWordSpans(diffRow.oldSpans, 'A', true);
      } else if (side === 'B' && diffRow.newSpans) {
        bodyContent = renderInlineWordSpans(diffRow.newSpans, 'B', true);
      } else if (side === 'unified' && diffRow.unifiedSpans) {
        bodyContent = renderInlineWordSpans(diffRow.unifiedSpans, 'unified', true);
      } else {
        bodyContent = renderPlainBlockRuns(block);
      }
    } else if (showHighlights && rowType === 'delete' && (side === 'A' || side === 'unified')) {
      bodyContent = (
        <del className="text-rose-900 line-through decoration-rose-600 decoration-[1.25px]">
          {renderPlainBlockRuns(block)}
        </del>
      );
    } else if (showHighlights && rowType === 'insert' && (side === 'B' || side === 'unified')) {
      bodyContent = (
        <ins className="text-emerald-950 underline decoration-emerald-600 decoration-[1.5px] underline-offset-2">
          {renderPlainBlockRuns(block)}
        </ins>
      );
    } else {
      bodyContent = renderPlainBlockRuns(block);
    }

    const styleBadge =
      showHighlights &&
      compareMode === 'full' &&
      diffRow?.styleChanges &&
      diffRow.styleChanges.length > 0 ? (
        <span
          className="ml-1.5 inline-block rounded bg-amber-100/90 px-1 py-0.5 align-middle font-sans text-[7.5pt] font-medium text-amber-900 not-italic no-underline"
          title={diffRow.styleChanges.join(' · ')}
        >
          {diffRow.styleChanges[0]}
          {diffRow.styleChanges.length > 1 ? ` +${diffRow.styleChanges.length - 1}` : ''}
        </span>
      ) : null;

    if (block.kind === 'list') {
      const marker = pl?.listMarker ?? '•';
      const level = pl?.listLevel ?? 0;
      const listLeftPt = pl?.indentLeftPt ?? (level + 1) * 18;
      return (
        <div
          data-print-row-id={diffRow?.id}
          onClick={handleClick}
          className={`relative flex items-start gap-[6pt] whitespace-pre-wrap break-words ${wrapperOutline}`}
          style={{
            ...baseTypography,
            paddingLeft: `${Math.max(12, listLeftPt - 12)}pt`,
          }}
        >
          {marginBarEl}
          <span className="shrink-0 select-none font-normal" style={{ minWidth: '12pt' }}>
            {marker}
          </span>
          <span className="min-w-0 flex-1">
            {bodyContent}
            {styleBadge}
          </span>
        </div>
      );
    }

    return (
      <div
        data-print-row-id={diffRow?.id}
        onClick={handleClick}
        className={`relative whitespace-pre-wrap break-words ${wrapperOutline}`}
        style={baseTypography}
      >
        {marginBarEl}
        {bodyContent}
        {styleBadge}
        {block.image?.dataUrl && (
          <img
            src={block.image.dataUrl}
            alt={block.image.altText ?? block.image.fileName}
            className="mt-2 block max-w-full object-contain"
            style={{
              width: block.image.widthPt ? `${block.image.widthPt}pt` : undefined,
              maxHeight: block.image.heightPt ? `${block.image.heightPt}pt` : '200pt',
            }}
            draggable={false}
          />
        )}
      </div>
    );
  },
);

PrintSheetBlock.displayName = 'PrintSheetBlock';

interface PaperSheetFrameProps {
  layout: DocPageLayout;
  scale: number;
  pageNumber: number;
  totalPages: number;
  headerLabel: string;
  children: React.ReactNode;
}

/**
 * Renders an exact physical Word paper sheet (A4 / Letter / Landscape) scaled cleanly
 * via CSS transform so typography, margins, line wrapping, and headers/footers stay
 * identical to Word's Print Layout & exported PDF at any zoom level.
 */
const PaperSheetFrame: React.FC<PaperSheetFrameProps> = ({
  layout,
  scale,
  pageNumber,
  totalPages,
  headerLabel,
  children,
}) => {
  const paperW = Math.round(layout.widthPt * PT_TO_PX);
  const paperH = Math.round(layout.heightPt * PT_TO_PX);
  const scaledW = Math.round(paperW * scale);
  const scaledH = Math.round(paperH * scale);

  const columnsStyle: React.CSSProperties =
    layout.columns && layout.columns > 1
      ? {
          columnCount: layout.columns,
          columnGap: `${layout.columnGapPt ?? 36}pt`,
        }
      : {};

  return (
    <div
      className="relative shrink-0 overflow-hidden rounded-[2px] bg-white shadow-[0_2px_10px_rgba(15,23,42,0.10),0_0_0_1px_rgba(15,23,42,0.07)]"
      style={{ width: `${scaledW}px`, height: `${scaledH}px` }}
      aria-label={headerLabel}
    >
      <div
        style={{
          position: 'absolute',
          top: 0,
          left: 0,
          width: `${paperW}px`,
          height: `${paperH}px`,
          transform: `scale(${scale})`,
          transformOrigin: 'top left',
          paddingTop: `${layout.marginTopPt}pt`,
          paddingRight: `${layout.marginRightPt}pt`,
          paddingBottom: `${layout.marginBottomPt}pt`,
          paddingLeft: `${layout.marginLeftPt}pt`,
          fontFamily: DEFAULT_WORD_FONT,
          color: '#0F172A',
          boxSizing: 'border-box',
        }}
      >
        {/* Running Word Header inside top margin band */}
        {layout.header && (
          <div
            aria-hidden="true"
            style={{
              position: 'absolute',
              top: `${Math.min(layout.headerDistancePt, Math.max(12, layout.marginTopPt - 20))}pt`,
              left: `${layout.marginLeftPt}pt`,
              right: `${layout.marginRightPt}pt`,
              fontSize: '8.5pt',
              lineHeight: '11pt',
              color: '#64748B',
              textAlign: layout.header.align ?? 'right',
            }}
          >
            {layout.header.lines.join(' · ')}
            {layout.header.hasPageNumber ? ` ${pageNumber}` : ''}
          </div>
        )}

        {/* Main Print Content Area */}
        <div style={columnsStyle}>{children}</div>

        {/* Running Word Footer inside bottom margin band */}
        {layout.footer && (
          <div
            aria-hidden="true"
            style={{
              position: 'absolute',
              bottom: `${Math.min(layout.footerDistancePt, Math.max(12, layout.marginBottomPt - 20))}pt`,
              left: `${layout.marginLeftPt}pt`,
              right: `${layout.marginRightPt}pt`,
              fontSize: '8.5pt',
              lineHeight: '11pt',
              color: '#64748B',
              textAlign: layout.footer.align ?? 'center',
            }}
          >
            {layout.footer.lines.join(' · ')}
            {layout.footer.hasPageNumber
              ? `${layout.footer.lines.length > 0 ? ' ' : ''}${pageNumber} / ${totalPages}`
              : ''}
          </div>
        )}
      </div>
    </div>
  );
};

interface LazyPrintPageCardProps {
  pageNumber: number;
  totalPages: number;
  hasChanges: boolean;
  changeCount: number;
  eager: boolean;
  layoutMode: PrintLayoutMode;
  pair: PrintPagePair | null;
  unifiedPage: UnifiedPrintPage | null;
  layoutA: DocPageLayout;
  layoutB: DocPageLayout;
  docAName: string;
  docBName: string;
  scale: number;
  compareMode: CompareMode;
  showHighlights: boolean;
  activeRowId: number | null;
  onSelectRow?: (row: DiffRow) => void;
  registerNode: (pageNumber: number, el: HTMLDivElement | null) => void;
}

/**
 * Priority-aware Print Page Card:
 * - Changed pages (`eager=true`) mount immediately so diffs appear first with zero delay.
 * - Unchanged pages in "Semua Halaman" mode render lazily only when scrolled near the viewport,
 *   releasing DOM nodes back to a fixed-height paper skeleton when scrolled far offscreen.
 */
const LazyPrintPageCard: React.FC<LazyPrintPageCardProps> = React.memo(
  ({
    pageNumber,
    totalPages,
    hasChanges,
    changeCount,
    eager,
    layoutMode,
    pair,
    unifiedPage,
    layoutA,
    layoutB,
    docAName,
    docBName,
    scale,
    compareMode,
    showHighlights,
    activeRowId,
    onSelectRow,
    registerNode,
  }) => {
    const cardRef = useRef<HTMLDivElement | null>(null);
    const [inViewport, setInViewport] = useState(eager);

    useEffect(() => {
      registerNode(pageNumber, cardRef.current);
      return () => registerNode(pageNumber, null);
    }, [pageNumber, registerNode]);

    useEffect(() => {
      if (eager) return;
      const node = cardRef.current;
      if (!node || typeof IntersectionObserver === 'undefined') {
        return;
      }
      const observer = new IntersectionObserver(
        (entries) => {
          const visible = entries.some((e) => e.isIntersecting);
          setInViewport(visible);
        },
        { rootMargin: '950px 0px' },
      );
      observer.observe(node);
      return () => observer.disconnect();
    }, [eager]);

    const shouldRenderContent = eager || inViewport;
    const sheetWidthA = Math.round(layoutA.widthPt * PT_TO_PX * scale);
    const sheetHeightA = Math.round(layoutA.heightPt * PT_TO_PX * scale);
    const sheetWidthB = Math.round(layoutB.widthPt * PT_TO_PX * scale);
    const sheetHeightB = Math.round(layoutB.heightPt * PT_TO_PX * scale);

    const statusBadge = hasChanges
      ? {
          text: `${changeCount > 0 ? `${changeCount} perubahan` : 'Halaman ditambah / dihapus'}`,
          tone: 'text-amber-700',
        }
      : { text: 'Identik secara cetak', tone: 'text-emerald-700' };

    const renderPaperSkeleton = (widthPx: number, heightPx: number, label: string) => (
      <div
        className="relative flex shrink-0 flex-col justify-between overflow-hidden rounded-[2px] bg-white p-7 shadow-[0_2px_10px_rgba(15,23,42,0.08),0_0_0_1px_rgba(15,23,42,0.06)]"
        style={{ width: `${widthPx}px`, height: `${heightPx}px` }}
        aria-label={label}
      >
        <div className="space-y-3 opacity-60">
          <div className="h-3 w-2/5 rounded bg-slate-200/80" />
          <div className="h-2.5 w-full rounded bg-slate-100" />
          <div className="h-2.5 w-11/12 rounded bg-slate-100" />
          <div className="h-2.5 w-4/5 rounded bg-slate-100" />
          <div className="mt-5 h-2.5 w-full rounded bg-slate-100" />
          <div className="h-2.5 w-5/6 rounded bg-slate-100" />
        </div>
        <div className="flex items-center justify-center gap-2 text-[11px] text-slate-400">
          <span>Halaman cetak {pageNumber} — siap dirender saat digulir</span>
        </div>
        <div className="space-y-2.5 opacity-45">
          <div className="h-2.5 w-full rounded bg-slate-100" />
          <div className="h-2.5 w-3/4 rounded bg-slate-100" />
        </div>
      </div>
    );

    const renderSideSheet = (
      side: 'A' | 'B',
      page: PrintPage | null,
      layout: DocPageLayout,
      fileName: string,
    ) => {
      const paperW = Math.round(layout.widthPt * PT_TO_PX * scale);
      const paperH = Math.round(layout.heightPt * PT_TO_PX * scale);

      return (
        <div className="flex flex-col items-center">
          <div
            className="mb-1.5 flex items-center justify-between px-0.5 text-[11px] text-slate-500"
            style={{ width: `${paperW}px`, maxWidth: '100%' }}
          >
            <span className="truncate font-medium text-slate-700" title={fileName}>
              {side === 'A' ? 'Asli (A)' : 'Revisi (B)'}
            </span>
            <span className="font-mono tabular-nums">
              {page ? `Hal. ${pageNumber}` : 'Tidak ada halaman'}
            </span>
          </div>

          {!page ? (
            <div
              className="flex items-center justify-center rounded-[2px] border border-dashed border-slate-300 bg-slate-50/75 px-6 text-center text-xs text-slate-500"
              style={{ width: `${paperW}px`, height: `${Math.min(paperH, 420)}px` }}
            >
              Halaman {pageNumber} tidak terdapat pada{' '}
              {side === 'A' ? 'Dokumen Asli' : 'Dokumen Revisi'}.
            </div>
          ) : (
            <PaperSheetFrame
              layout={layout}
              scale={scale}
              pageNumber={pageNumber}
              totalPages={totalPages}
              headerLabel={`Halaman cetak ${pageNumber} ${side === 'A' ? 'Dokumen Asli' : 'Dokumen Revisi'}`}
            >
              {page.items.map((item) => (
                <PrintSheetBlock
                  key={`${side}-${item.block.id}`}
                  block={item.block}
                  diffRow={item.diffRow}
                  side={side}
                  compareMode={compareMode}
                  showHighlights={showHighlights}
                  isActive={Boolean(activeRowId !== null && item.diffRow?.id === activeRowId)}
                  onSelectRow={onSelectRow}
                />
              ))}
            </PaperSheetFrame>
          )}
        </div>
      );
    };

    return (
      <section
        ref={cardRef}
        data-testid={`docx-print-page-${pageNumber}`}
        data-has-changes={hasChanges ? 'true' : 'false'}
        aria-label={`Tampilan cetak halaman ${pageNumber}`}
        className="rounded-lg border border-slate-200/90 bg-slate-100/70 p-3.5 sm:p-4"
      >
        <div className="mb-3 flex flex-wrap items-center justify-between gap-2 border-b border-slate-200/80 pb-2">
          <div className="flex items-center gap-2 text-xs">
            <span className="font-display font-semibold text-slate-900 tabular-nums">
              Halaman {pageNumber}
            </span>
            <span className="text-slate-400">dari {totalPages}</span>
          </div>
          <span className={`font-mono text-[11px] font-medium tabular-nums ${statusBadge.tone}`}>
            {statusBadge.text}
          </span>
        </div>

        {!shouldRenderContent ? (
          layoutMode === 'side-by-side' ? (
            <div className="flex flex-col items-center justify-center gap-4 overflow-x-auto @min-[640px]:flex-row @min-[640px]:items-start">
              <div className="flex flex-col items-center">
                <div
                  className="mb-1.5 flex items-center justify-between px-0.5 text-[11px] text-slate-500"
                  style={{ width: `${sheetWidthA}px`, maxWidth: '100%' }}
                >
                  <span className="truncate font-medium text-slate-700">Asli (A)</span>
                  <span className="font-mono tabular-nums">Hal. {pageNumber}</span>
                </div>
                {renderPaperSkeleton(
                  sheetWidthA,
                  sheetHeightA,
                  `Placeholder halaman cetak ${pageNumber} Dokumen Asli`,
                )}
              </div>
              <div className="flex flex-col items-center">
                <div
                  className="mb-1.5 flex items-center justify-between px-0.5 text-[11px] text-slate-500"
                  style={{ width: `${sheetWidthB}px`, maxWidth: '100%' }}
                >
                  <span className="truncate font-medium text-slate-700">Revisi (B)</span>
                  <span className="font-mono tabular-nums">Hal. {pageNumber}</span>
                </div>
                {renderPaperSkeleton(
                  sheetWidthB,
                  sheetHeightB,
                  `Placeholder halaman cetak ${pageNumber} Dokumen Revisi`,
                )}
              </div>
            </div>
          ) : (
            <div className="flex flex-col items-center">
              {renderPaperSkeleton(
                sheetWidthB,
                sheetHeightB,
                `Placeholder halaman cetak redline ${pageNumber}`,
              )}
            </div>
          )
        ) : layoutMode === 'side-by-side' && pair ? (
          <div className="flex flex-col items-center justify-center gap-4 overflow-x-auto @min-[640px]:flex-row @min-[640px]:items-start">
            {renderSideSheet('A', pair.pageA, layoutA, docAName)}
            {renderSideSheet('B', pair.pageB, layoutB, docBName)}
          </div>
        ) : unifiedPage ? (
          <div className="flex flex-col items-center">
            <PaperSheetFrame
              layout={layoutB}
              scale={scale}
              pageNumber={pageNumber}
              totalPages={totalPages}
              headerLabel={`Tampilan cetak redline halaman ${pageNumber}`}
            >
              {unifiedPage.rows.map((row) => {
                const block = row.newBlock ?? row.oldBlock;
                if (!block) return null;
                return (
                  <PrintSheetBlock
                    key={`u-${row.id}`}
                    block={block}
                    diffRow={row}
                    side="unified"
                    compareMode={compareMode}
                    showHighlights={showHighlights}
                    isActive={activeRowId === row.id}
                    onSelectRow={onSelectRow}
                  />
                );
              })}
            </PaperSheetFrame>
          </div>
        ) : null}
      </section>
    );
  },
);

LazyPrintPageCard.displayName = 'LazyPrintPageCard';

export const DocxPrintDiffViewport = forwardRef<DocxPrintHandle, DocxPrintDiffViewportProps>(
  ({ docA, docB, diff, compareMode, activeRowId, onSelectRow }, ref) => {
    const scrollRef = useRef<HTMLDivElement | null>(null);
    const pageNodesRef = useRef<Map<number, HTMLDivElement>>(new Map());

    // Priority-first default: render ONLY changed pages first; render unchanged pages when user clicks "Semua"
    const [scope, setScope] = useState<PrintScope>('changes');
    const [layoutMode, setLayoutMode] = useState<PrintLayoutMode>('side-by-side');
    const [showHighlights, setShowHighlights] = useState(true);
    const [zoomMode, setZoomMode] = useState<'fit' | 'fixed'>('fit');
    const [fixedZoomIdx, setFixedZoomIdx] = useState(2); // 85%
    // Null until measured synchronously in useLayoutEffect so sheets never flash at a wrong initial scale
    const [containerWidth, setContainerWidth] = useState<number | null>(null);
    const [isTransitionPending, startTransition] = useTransition();
    const [expandedGapState, setExpandedGapState] = useState<{
      docKey: string;
      ids: Set<string>;
    }>({ docKey: '', ids: new Set() });
    const [pageCursor, setPageCursor] = useState<{ docKey: string; page: number }>({
      docKey: '',
      page: 1,
    });
    const [forcedPageState, setForcedPageState] = useState<{
      docKey: string;
      page: number | null;
    }>({ docKey: '', page: null });

    const docKey = `${docA.fileName}:${docA.fileSize}:${docB.fileName}:${docB.fileSize}:${diff.stats.totalChanges}`;
    const forcedPage = forcedPageState.docKey === docKey ? forcedPageState.page : null;

    // Defer pagination one animation frame on document change so a calm paper-sheet loading
    // placeholder paints immediately instead of freezing the click on 150+ page documents.
    const [preparedPlanState, setPreparedPlanState] = useState<{
      docKey: string;
      plan: DocxPrintPlan;
    } | null>(null);

    useEffect(() => {
      let cancelled = false;
      const schedule =
        typeof requestAnimationFrame === 'function'
          ? requestAnimationFrame
          : (cb: () => void) => window.setTimeout(cb, 0);
      const cancel =
        typeof cancelAnimationFrame === 'function'
          ? cancelAnimationFrame
          : (id: number) => window.clearTimeout(id);

      const handle = schedule(() => {
        if (cancelled) return;
        const computed = paginateDocxForPrint(docA, docB, diff);
        if (!cancelled) {
          setPreparedPlanState({ docKey, plan: computed });
        }
      });

      return () => {
        cancelled = true;
        cancel(handle);
      };
    }, [docA, docB, diff, docKey]);

    const plan = preparedPlanState?.docKey === docKey ? preparedPlanState.plan : null;
    const previewLayoutA = plan?.layoutA ?? docA.pageLayout ?? DEFAULT_DOC_PAGE_LAYOUT;
    const previewLayoutB = plan?.layoutB ?? docB.pageLayout ?? DEFAULT_DOC_PAGE_LAYOUT;

    const activeTotalPages = plan
      ? layoutMode === 'side-by-side'
        ? plan.totalPages
        : plan.unifiedTotalPages
      : 0;
    const activeChangedPages = useMemo(
      () =>
        plan
          ? layoutMode === 'side-by-side'
            ? plan.changedPageNumbers
            : plan.unifiedChangedPageNumbers
          : [],
      [plan, layoutMode],
    );
    const activeChangedCount = activeChangedPages.length;

    const expandedGapIds = useMemo(
      () => (expandedGapState.docKey === docKey ? expandedGapState.ids : new Set<string>()),
      [expandedGapState, docKey],
    );

    const displayItems = useMemo(
      () => buildVisiblePrintItems(activeTotalPages, activeChangedPages, scope, expandedGapIds),
      [activeTotalPages, activeChangedPages, scope, expandedGapIds],
    );

    // Measure scroll container width synchronously before first paint + debounce resize jitter
    useLayoutEffect(() => {
      const node = scrollRef.current;
      if (!node) return;
      const initialW = node.clientWidth;
      if (initialW > 100) {
        setContainerWidth(initialW);
      }
      if (typeof ResizeObserver === 'undefined') return;

      let rafId: number | null = null;
      const observer = new ResizeObserver(() => {
        if (rafId !== null) cancelAnimationFrame(rafId);
        rafId = requestAnimationFrame(() => {
          rafId = null;
          const nextW = node.clientWidth;
          if (nextW <= 100) return;
          setContainerWidth((prev) => {
            // Ignore tiny <= 5px fluctuations (e.g. scrollbar show/hide) to prevent scale jitter
            if (prev !== null && Math.abs(prev - nextW) <= 5) return prev;
            return nextW;
          });
        });
      });
      observer.observe(node);
      return () => {
        if (rafId !== null) cancelAnimationFrame(rafId);
        observer.disconnect();
      };
    }, []);

    const effectiveScale = useMemo(() => {
      if (zoomMode === 'fixed') {
        return ZOOM_PRESETS[fixedZoomIdx];
      }
      const measuredW = containerWidth ?? 1120;
      const paperPxA = previewLayoutA.widthPt * PT_TO_PX;
      const paperPxB = previewLayoutB.widthPt * PT_TO_PX;
      // Account for scroll padding (px-6), section card padding/borders (p-4 + border), and sheet gap
      const boundedDeskW = Math.min(measuredW, 1440);
      if (layoutMode === 'side-by-side') {
        const usableW = Math.max(320, boundedDeskW - 132);
        const needed = paperPxA + paperPxB + 20;
        return Math.min(0.92, Math.max(0.42, usableW / needed));
      }
      const usableW = Math.max(320, boundedDeskW - 96);
      return Math.min(1.05, Math.max(0.55, usableW / paperPxB));
    }, [
      zoomMode,
      fixedZoomIdx,
      containerWidth,
      layoutMode,
      previewLayoutA.widthPt,
      previewLayoutB.widthPt,
    ]);

    const isDeskReady = Boolean(plan && containerWidth !== null);

    const currentPage =
      pageCursor.docKey === docKey
        ? Math.min(Math.max(pageCursor.page, 1), Math.max(activeTotalPages, 1))
        : (activeChangedPages[0] ?? 1);

    const registerNode = useCallback((pageNumber: number, el: HTMLDivElement | null) => {
      if (el) pageNodesRef.current.set(pageNumber, el);
      else pageNodesRef.current.delete(pageNumber);
    }, []);

    const expandGapForPage = useCallback(
      (targetPage: number) => {
        const gap = displayItems.find(
          (it) => it.kind === 'gap' && targetPage >= it.startPage && targetPage <= it.endPage,
        );
        if (gap && gap.kind === 'gap') {
          setExpandedGapState((prev) => {
            const nextIds = prev.docKey === docKey ? new Set(prev.ids) : new Set<string>();
            nextIds.add(gap.gapId);
            return { docKey, ids: nextIds };
          });
        }
      },
      [displayItems, docKey],
    );

    const scrollToPage = useCallback(
      (targetPage: number) => {
        if (activeTotalPages === 0) return;
        const clamped = Math.min(Math.max(targetPage, 1), activeTotalPages);
        expandGapForPage(clamped);
        setForcedPageState({ docKey, page: clamped });
        setPageCursor({ docKey, page: clamped });

        const doScroll = () => {
          const node = pageNodesRef.current.get(clamped);
          if (node && typeof node.scrollIntoView === 'function') {
            node.scrollIntoView({ behavior: 'smooth', block: 'start' });
          }
        };
        if (pageNodesRef.current.has(clamped)) {
          doScroll();
        } else {
          requestAnimationFrame(doScroll);
        }
      },
      [activeTotalPages, docKey, expandGapForPage],
    );

    useImperativeHandle(
      ref,
      () => ({
        scrollToRow(rowId: number) {
          if (!plan) return;
          const targetPage =
            layoutMode === 'side-by-side'
              ? plan.rowIdToPageNumber.get(rowId)
              : plan.rowIdToUnifiedPageNumber.get(rowId);
          if (!targetPage) return;

          expandGapForPage(targetPage);
          setForcedPageState({ docKey, page: targetPage });
          setPageCursor({ docKey, page: targetPage });

          requestAnimationFrame(() => {
            requestAnimationFrame(() => {
              const container = scrollRef.current;
              const blockEl = container?.querySelector(`[data-print-row-id="${rowId}"]`);
              if (blockEl && typeof blockEl.scrollIntoView === 'function') {
                blockEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
                return;
              }
              const pageEl = pageNodesRef.current.get(targetPage);
              if (pageEl && typeof pageEl.scrollIntoView === 'function') {
                pageEl.scrollIntoView({ behavior: 'smooth', block: 'start' });
              }
            });
          });
        },
      }),
      [layoutMode, plan, docKey, expandGapForPage],
    );

    const stepZoom = useCallback(
      (delta: -1 | 1) => {
        if (zoomMode === 'fit') {
          // Pick nearest zoom preset in the requested direction
          let closestIdx = 0;
          let bestDist = Infinity;
          for (let i = 0; i < ZOOM_PRESETS.length; i++) {
            const d = Math.abs(ZOOM_PRESETS[i] - effectiveScale);
            if (d < bestDist) {
              bestDist = d;
              closestIdx = i;
            }
          }
          const nextIdx = Math.min(Math.max(closestIdx + delta, 0), ZOOM_PRESETS.length - 1);
          setZoomMode('fixed');
          setFixedZoomIdx(nextIdx);
        } else {
          setFixedZoomIdx((idx) => Math.min(Math.max(idx + delta, 0), ZOOM_PRESETS.length - 1));
        }
      },
      [zoomMode, effectiveScale],
    );

    const handleExpandGap = useCallback(
      (gapId: string) => {
        setExpandedGapState((prev) => {
          const nextIds = prev.docKey === docKey ? new Set(prev.ids) : new Set<string>();
          nextIds.add(gapId);
          return { docKey, ids: nextIds };
        });
      },
      [docKey],
    );

    const paperSizeLabel = useMemo(() => {
      const { widthPt, heightPt, orientation } = previewLayoutB;
      const isA4 = Math.abs(Math.min(widthPt, heightPt) - 595.3) < 6;
      const isLetter = Math.abs(Math.min(widthPt, heightPt) - 612) < 6;
      const name = isA4 ? 'A4' : isLetter ? 'Letter' : `${Math.round(widthPt)}×${Math.round(heightPt)}pt`;
      return orientation === 'landscape' ? `${name} Lanskap` : name;
    }, [previewLayoutB]);

    const handleScopeChange = useCallback(
      (nextScope: PrintScope) => {
        if (nextScope === scope) return;
        startTransition(() => setScope(nextScope));
      },
      [scope],
    );

    const handleLayoutModeChange = useCallback(
      (nextMode: PrintLayoutMode) => {
        if (nextMode === layoutMode) return;
        startTransition(() => setLayoutMode(nextMode));
      },
      [layoutMode],
    );

    return (
      <div
        data-testid="docx-print-viewport"
        className="@container flex min-h-0 flex-1 flex-col overflow-hidden bg-slate-200/65"
      >
        {/* Print Layout Sub-Toolbar — single-row container-query adaptive bar */}
        <div
          data-testid="docx-print-toolbar"
          className="flex h-10 shrink-0 items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-3 @min-[720px]:px-4"
        >
          <div className="flex min-w-0 items-center gap-2">
            {/* Priority Scope: Changed Pages First vs All Pages */}
            <div
              role="group"
              aria-label="Cakupan halaman tampilan cetak"
              className="inline-flex h-7 items-center rounded-md bg-slate-200/75 p-0.5 shrink-0"
            >
              <button
                type="button"
                onClick={() => handleScopeChange('changes')}
                aria-pressed={scope === 'changes'}
                className={`inline-flex h-6 items-center gap-1 rounded-sm px-2 @min-[880px]:px-2.5 text-[11px] font-medium transition-colors whitespace-nowrap shrink-0 ${
                  scope === 'changes'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <span className="hidden @min-[760px]:inline">Halaman Berubah</span>
                <span className="@min-[760px]:hidden">Berubah</span>
                <span className="font-mono text-[10px] text-slate-500 tabular-nums">
                  ({plan ? activeChangedCount : '…'})
                </span>
              </button>
              <button
                type="button"
                onClick={() => handleScopeChange('all')}
                aria-pressed={scope === 'all'}
                className={`inline-flex h-6 items-center gap-1 rounded-sm px-2 @min-[880px]:px-2.5 text-[11px] font-medium transition-colors whitespace-nowrap shrink-0 ${
                  scope === 'all'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <span>Semua</span>
                <span className="font-mono text-[10px] text-slate-500 tabular-nums">
                  ({plan ? activeTotalPages : '…'})
                </span>
              </button>
            </div>

            {/* Print Sheet Layout: Side-by-Side Sheets vs Single-Sheet Word Redline */}
            <div
              role="group"
              aria-label="Tata letak lembaran cetak"
              className="inline-flex h-7 items-center rounded-md bg-slate-200/75 p-0.5 shrink-0"
            >
              <button
                type="button"
                onClick={() => handleLayoutModeChange('side-by-side')}
                aria-pressed={layoutMode === 'side-by-side'}
                title="Tampilkan lembar Asli (A) dan Revisi (B) berdampingan"
                className={`inline-flex h-6 items-center gap-1 rounded-sm px-2 text-[11px] font-medium transition-colors whitespace-nowrap shrink-0 ${
                  layoutMode === 'side-by-side'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Columns2 className="h-3 w-3 shrink-0" aria-hidden="true" />
                <span className="hidden @min-[920px]:inline">Berdampingan</span>
              </button>
              <button
                type="button"
                onClick={() => handleLayoutModeChange('redline')}
                aria-pressed={layoutMode === 'redline'}
                title="Tampilkan satu lembar cetak gabungan dengan tanda revisi seperti Microsoft Word"
                className={`inline-flex h-6 items-center gap-1 rounded-sm px-2 text-[11px] font-medium transition-colors whitespace-nowrap shrink-0 ${
                  layoutMode === 'redline'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <FileText className="h-3 w-3 shrink-0" aria-hidden="true" />
                <span className="hidden @min-[920px]:inline">Redline 1-Lembar</span>
                <span className="@min-[920px]:hidden">Redline</span>
              </button>
            </div>

            {/* Markup Toggle */}
            <button
              type="button"
              onClick={() => setShowHighlights((v) => !v)}
              aria-pressed={showHighlights}
              aria-label="Sorot Perubahan Cetak"
              title={
                showHighlights
                  ? 'Tanda revisi aktif — klik untuk pratinjau cetak bersih'
                  : 'Pratinjau cetak bersih — klik untuk menampilkan tanda revisi'
              }
              className={`inline-flex h-7 items-center justify-center gap-1.5 rounded-md border px-2 @min-[1040px]:px-2.5 text-[11px] font-medium transition-colors whitespace-nowrap shrink-0 ${
                showHighlights
                  ? 'border-slate-900 bg-slate-900 text-white hover:bg-slate-800'
                  : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50 hover:text-slate-900'
              }`}
            >
              {showHighlights ? (
                <Eye className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              ) : (
                <EyeOff className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              )}
              <span className="hidden @min-[1040px]:inline">Sorot Perubahan</span>
            </button>
          </div>

          <div className="flex shrink-0 items-center gap-2">
            <span className="hidden @min-[1160px]:inline font-mono text-[11px] text-slate-500 whitespace-nowrap">
              {paperSizeLabel}
            </span>

            {/* Zoom + Fit Controls */}
            <div className="inline-flex h-7 items-center rounded-md border border-slate-200 bg-white shrink-0">
              <button
                type="button"
                onClick={() => stepZoom(-1)}
                disabled={zoomMode === 'fixed' && fixedZoomIdx === 0}
                aria-label="Perkecil tampilan cetak"
                className="flex h-full items-center px-1.5 text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-35"
              >
                <ZoomOut className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
              <button
                type="button"
                onClick={() => setZoomMode('fit')}
                aria-label="Sesuaikan lebar halaman cetak"
                title="Klik untuk menyesuaikan ukuran kertas ke lebar layar"
                className={`flex h-full items-center gap-1 border-x border-slate-200 px-2 font-mono text-[11px] tabular-nums whitespace-nowrap transition-colors ${
                  zoomMode === 'fit'
                    ? 'bg-slate-100 font-semibold text-slate-900'
                    : 'text-slate-700 hover:bg-slate-50'
                }`}
              >
                <Maximize2 className="h-2.5 w-2.5 shrink-0 text-slate-500" aria-hidden="true" />
                {Math.round(effectiveScale * 100)}%
              </button>
              <button
                type="button"
                onClick={() => stepZoom(1)}
                disabled={zoomMode === 'fixed' && fixedZoomIdx === ZOOM_PRESETS.length - 1}
                aria-label="Perbesar tampilan cetak"
                className="flex h-full items-center px-1.5 text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-35"
              >
                <ZoomIn className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            </div>

            {/* Page Stepper */}
            <div className="inline-flex h-7 items-center rounded-md border border-slate-200 bg-white shrink-0">
              <button
                type="button"
                onClick={() => scrollToPage(currentPage - 1)}
                disabled={currentPage <= 1}
                aria-label="Halaman cetak sebelumnya"
                className="flex h-full items-center px-1.5 text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-35"
              >
                <ChevronLeft className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
              <span className="border-x border-slate-200 px-2.5 font-mono text-[11px] text-slate-700 tabular-nums whitespace-nowrap">
                {plan ? `Hal ${currentPage} / ${activeTotalPages}` : 'Menyiapkan…'}
              </span>
              <button
                type="button"
                onClick={() => scrollToPage(currentPage + 1)}
                disabled={!plan || currentPage >= activeTotalPages}
                aria-label="Halaman cetak berikutnya"
                className="flex h-full items-center px-1.5 text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-35"
              >
                <ChevronRight className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            </div>
          </div>
        </div>

        {/* Scrollable Physical Paper Desk */}
        <div ref={scrollRef} className="diff-scroll relative flex-1 overflow-y-auto px-4 py-5 sm:px-6">
          {!isDeskReady || !plan ? (
            <div
              role="status"
              aria-live="polite"
              data-testid="docx-print-loading"
              className="mx-auto max-w-[1440px] space-y-5"
            >
              <div className="flex items-center justify-between px-1 text-xs text-slate-500">
                <span className="inline-flex items-center gap-2 font-medium text-slate-700">
                  <span className="h-3.5 w-3.5 animate-spin rounded-full border-2 border-slate-300 border-t-slate-900" />
                  Menyiapkan tata letak cetak {paperSizeLabel}…
                </span>
                <span>Memprioritaskan halaman yang berubah</span>
              </div>

              <div className="rounded-lg border border-slate-200/90 bg-slate-100/70 p-4">
                <div className="mb-3 flex items-center justify-between border-b border-slate-200/80 pb-2">
                  <div className="h-3.5 w-28 animate-pulse rounded bg-slate-200" />
                  <div className="h-3.5 w-24 animate-pulse rounded bg-slate-200" />
                </div>
                <div className="flex flex-col items-center justify-center gap-4 @min-[640px]:flex-row @min-[640px]:items-start">
                  {(layoutMode === 'side-by-side' ? ['Asli (A)', 'Revisi (B)'] : ['Redline']).map(
                    (label) => {
                      const skW = Math.round(previewLayoutB.widthPt * PT_TO_PX * effectiveScale);
                      const skH = Math.round(previewLayoutB.heightPt * PT_TO_PX * effectiveScale);
                      return (
                        <div key={label} className="flex flex-col items-center">
                          <div
                            className="mb-1.5 flex items-center justify-between px-0.5 text-[11px] text-slate-500"
                            style={{ width: `${skW}px`, maxWidth: '100%' }}
                          >
                            <span className="font-medium text-slate-600">{label}</span>
                            <span className="font-mono text-slate-400">Menyusun…</span>
                          </div>
                          <div
                            className="flex flex-col justify-between rounded-[2px] bg-white p-7 shadow-[0_2px_10px_rgba(15,23,42,0.08),0_0_0_1px_rgba(15,23,42,0.06)]"
                            style={{ width: `${skW}px`, maxWidth: '100%', height: `${skH}px` }}
                          >
                            <div className="space-y-3 animate-pulse">
                              <div className="h-3.5 w-3/5 rounded bg-slate-200" />
                              <div className="h-2.5 w-full rounded bg-slate-100" />
                              <div className="h-2.5 w-11/12 rounded bg-slate-100" />
                              <div className="h-2.5 w-4/5 rounded bg-slate-100" />
                              <div className="mt-6 h-3 w-2/5 rounded bg-slate-200/80" />
                              <div className="h-2.5 w-full rounded bg-slate-100" />
                              <div className="h-2.5 w-5/6 rounded bg-slate-100" />
                            </div>
                            <div className="space-y-2.5 animate-pulse">
                              <div className="h-2.5 w-full rounded bg-slate-100" />
                              <div className="h-2.5 w-2/3 rounded bg-slate-100" />
                            </div>
                          </div>
                        </div>
                      );
                    },
                  )}
                </div>
              </div>
            </div>
          ) : scope === 'changes' && activeChangedCount === 0 ? (
            <div className="mx-auto mt-8 flex max-w-md flex-col items-center rounded-lg border border-emerald-200 bg-white p-8 text-center shadow-2xs">
              <CheckCircle2 className="h-8 w-8 text-emerald-600" aria-hidden="true" />
              <p className="mt-3 font-display text-sm font-semibold text-slate-900">
                Tidak ada halaman yang berubah
              </p>
              <p className="mt-1 text-xs text-slate-600">
                Seluruh {activeTotalPages} halaman cetak pada kedua dokumen identik.
              </p>
              <button
                type="button"
                onClick={() => handleScopeChange('all')}
                className="mt-4 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-50"
              >
                Tampilkan Semua {activeTotalPages} Halaman
              </button>
            </div>
          ) : (
            <div
              className={`mx-auto max-w-[1440px] space-y-5 transition-opacity duration-150 ${
                isTransitionPending ? 'opacity-65' : 'opacity-100'
              }`}
            >
              {/* Compact Print Summary Line */}
              <div className="flex flex-wrap items-center justify-between gap-2 px-1 text-xs text-slate-600 tabular-nums">
                <span>
                  {docA.fileName} vs {docB.fileName} · Estimasi {activeTotalPages} halaman ({paperSizeLabel})
                </span>
                <span className="inline-flex items-center gap-2">
                  {isTransitionPending && (
                    <span className="h-3 w-3 animate-spin rounded-full border-2 border-slate-300 border-t-slate-800" />
                  )}
                  {isTransitionPending
                    ? 'Memperbarui tampilan cetak…'
                    : scope === 'changes'
                      ? activeTotalPages - activeChangedCount === 0
                        ? `Semua ${activeChangedCount} halaman memiliki perubahan`
                        : `Memprioritaskan ${activeChangedCount} halaman berubah · ${activeTotalPages - activeChangedCount} halaman identik ditunda`
                      : `Menampilkan seluruh ${activeTotalPages} halaman (${activeChangedCount} berubah)`}
                </span>
              </div>

              {(() => {
                let visiblePageOrdinal = 0;
                return displayItems.map((item) => {
                  if (item.kind === 'gap') {
                    const pageLabel =
                      item.startPage === item.endPage
                        ? `Hal. ${item.startPage}`
                        : `Hal. ${item.startPage}–${item.endPage}`;
                    return (
                      <div
                        key={`gap-${item.gapId}`}
                        data-testid={`docx-print-gap-${item.gapId}`}
                        className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-dashed border-slate-300 bg-white/85 px-4 py-2.5 text-xs text-slate-600"
                      >
                        <span className="tabular-nums">
                          <strong className="font-semibold text-slate-800">
                            {item.count} halaman identik
                          </strong>{' '}
                          tidak dirender ({pageLabel})
                        </span>
                        <div className="flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => handleExpandGap(item.gapId)}
                            className="rounded-md border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 transition-colors hover:bg-slate-50 hover:text-slate-900"
                          >
                            Render {pageLabel}
                          </button>
                          <button
                            type="button"
                            onClick={() => handleScopeChange('all')}
                            className="rounded-md bg-slate-900 px-2.5 py-1 text-[11px] font-medium text-white transition-colors hover:bg-slate-800"
                          >
                            Mode Semua ({activeTotalPages})
                          </button>
                        </div>
                      </div>
                    );
                  }

                  const pageNumber = item.pageNumber;
                  const pair =
                    layoutMode === 'side-by-side' ? (plan.pagePairs[pageNumber - 1] ?? null) : null;
                  const unifiedPage =
                    layoutMode === 'redline' ? (plan.unifiedPages[pageNumber - 1] ?? null) : null;
                  const hasChanges =
                    layoutMode === 'side-by-side'
                      ? Boolean(pair?.hasChanges)
                      : Boolean(unifiedPage?.hasChanges);
                  const changeCount =
                    layoutMode === 'side-by-side'
                      ? (pair?.changeCount ?? 0)
                      : (unifiedPage?.changeCount ?? 0);

                  // Fast priority rendering:
                  // - Only the first 2 visible pages (plus any explicit jump target) mount synchronously,
                  //   keeping even 100+ page documents instant on first paint.
                  // - Remaining visible pages lazy-mount smoothly via IntersectionObserver as the user scrolls.
                  const eager = visiblePageOrdinal < 2 || forcedPage === pageNumber;
                  visiblePageOrdinal += 1;

                  return (
                    <LazyPrintPageCard
                      key={`${layoutMode}-${pageNumber}`}
                      pageNumber={pageNumber}
                      totalPages={activeTotalPages}
                      hasChanges={hasChanges}
                      changeCount={changeCount}
                      eager={eager}
                      layoutMode={layoutMode}
                      pair={pair}
                      unifiedPage={unifiedPage}
                      layoutA={plan.layoutA}
                      layoutB={plan.layoutB}
                      docAName={docA.fileName}
                      docBName={docB.fileName}
                      scale={effectiveScale}
                      compareMode={compareMode}
                      showHighlights={showHighlights}
                      activeRowId={activeRowId}
                      onSelectRow={onSelectRow}
                      registerNode={registerNode}
                    />
                  );
                });
              })()}
            </div>
          )}
        </div>
      </div>
    );
  },
);

DocxPrintDiffViewport.displayName = 'DocxPrintDiffViewport';
