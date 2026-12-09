import React, {
  forwardRef,
  useCallback,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import { CheckCircle2 } from 'lucide-react';
import type {
  BlockStyle,
  CompareMode,
  DiffRow,
  DocBlock,
  DocImage,
  DocRun,
  TableCellDiff,
  TableDiff,
  ViewMode,
  WordSpan,
} from '../types/diff';
import { buildBlockInlineStyle } from '../utils/fontStyle';
import {
  applyPendingHeightUpdates,
  computeRowLayoutMetrics,
  createHeightFlushController,
  createRowHeightCache,
  measureSingleRowBorderBoxHeight,
  measureSplitRowBorderBoxHeight,
  type HeightFlushController,
  type RowHeightCache,
} from '../utils/rowHeightManager';
import {
  computeSyncedScrollTop,
  computeVisibleSlice,
  createScrollSyncGuard,
  findAnchorRowIndex,
  resolveAnchorRowInList,
  type ScrollPaneSide,
} from '../utils/scrollSync';
import {
  describeWhitespaceDiffNote,
  hasWhitespaceOrTabDiff,
  tokenizeChangedSpanForDisplay,
  tokenizeEqualSpanForDisplay,
} from '../utils/whitespaceDiff';

export interface ViewportScrollAnchor {
  rowId: number;
  changeIndex: number;
  alignTopOffset: number;
}

export interface ScrollToIndexOptions {
  behavior?: ScrollBehavior;
  alignTopOffset?: number;
  pinRowId?: number;
}

export interface VirtualizedDiffHandle {
  scrollToFilteredIndex: (index: number, options?: ScrollToIndexOptions) => void;
  captureVisibleAnchor: (preferredRowId?: number | null) => ViewportScrollAnchor | null;
}

interface VirtualizedDiffViewportProps {
  rows: DiffRow[];
  viewMode: ViewMode;
  compareMode: CompareMode;
  syncScroll: boolean;
  docAName: string;
  docBName: string;
  activeRowId: number | null;
  activeSearchRowId?: number | null;
  searchQuery: string;
  hasNoChanges?: boolean;
  totalDocRows?: number;
  onEnableFullMode?: () => void;
  onSelectRow: (row: DiffRow) => void;
  onResetFilters: () => void;
}

const rowsIdentityMap = new WeakMap<DiffRow[], number>();
let nextRowsIdentity = 1;

function getRowsIdentity(rows: DiffRow[]): number {
  let id = rowsIdentityMap.get(rows);
  if (id === undefined) {
    id = nextRowsIdentity++;
    rowsIdentityMap.set(rows, id);
  }
  return id;
}

function highlightSearch(text: string, query: string): React.ReactNode {
  const trimmed = query.trim();
  if (!trimmed) return text;

  const escaped = trimmed.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const parts = text.split(new RegExp(`(${escaped})`, 'gi'));
  if (parts.length === 1) return text;

  return parts.map((part, idx) =>
    part.toLowerCase() === trimmed.toLowerCase() ? (
      <mark key={idx} className="rounded-xs bg-amber-200 px-0.5 text-slate-900">
        {part}
      </mark>
    ) : (
      <React.Fragment key={idx}>{part}</React.Fragment>
    ),
  );
}

function renderChangedWhitespaceText(
  text: string,
  searchQuery: string,
  variant: 'delete' | 'insert',
): React.ReactNode {
  const tokens = tokenizeChangedSpanForDisplay(text);
  const isDelete = variant === 'delete';
  return tokens.map((tok, tIdx) => {
    if (tok.kind === 'tab') {
      return (
        <span
          key={tIdx}
          data-ws-marker="tab"
          title={isDelete ? 'Tab dihapus' : 'Tab ditambahkan'}
          aria-label="Tab"
          className={`inline-flex items-center rounded-xs border px-1 font-mono text-[11px] leading-tight no-underline select-none align-baseline ${
            isDelete
              ? 'border-rose-400/80 bg-rose-200/90 text-rose-900'
              : 'border-emerald-400/80 bg-emerald-200/90 text-emerald-900'
          }`}
        >
          → Tab
        </span>
      );
    }
    if (tok.kind === 'space') {
      return (
        <span
          key={tIdx}
          data-ws-marker="space"
          title={isDelete ? 'Spasi dihapus' : 'Spasi ditambahkan'}
          aria-label="Spasi"
          className={`inline-block font-mono font-bold no-underline select-none ${
            isDelete ? 'text-rose-700' : 'text-emerald-700'
          }`}
        >
          ·
        </span>
      );
    }
    if (tok.kind === 'newline') {
      return '\n';
    }
    return <React.Fragment key={tIdx}>{highlightSearch(tok.text, searchQuery)}</React.Fragment>;
  });
}

function renderEqualWhitespaceText(
  text: string,
  searchQuery: string,
  highlightTabs: boolean,
): React.ReactNode {
  const tokens = tokenizeEqualSpanForDisplay(text, highlightTabs);
  if (tokens.length === 1 && tokens[0].kind === 'text') {
    return highlightSearch(text, searchQuery);
  }
  return tokens.map((tok, tIdx) => {
    if (tok.kind === 'tab') {
      return (
        <span
          key={tIdx}
          data-ws-marker="tab-equal"
          title="Tab (sama)"
          className="inline-block min-w-[2ch] font-mono text-[11px] text-slate-400 select-none"
        >
          →
        </span>
      );
    }
    return <React.Fragment key={tIdx}>{highlightSearch(tok.text, searchQuery)}</React.Fragment>;
  });
}

function renderSpans(
  spans: WordSpan[],
  searchQuery: string,
  mode: 'old' | 'new' | 'unified',
  highlightEqualTabs = false,
): React.ReactNode {
  return spans.map((span, idx) => {
    if (span.type === 'delete') {
      const isWsOnly = /^[ \t\r\n]+$/.test(span.text);
      return (
        <del
          key={idx}
          className={`rounded-xs bg-rose-200/80 px-0.5 text-rose-950 ${
            isWsOnly
              ? 'inline-block font-mono text-[13px] leading-snug no-underline align-baseline'
              : 'line-through decoration-rose-700/70'
          }`}
        >
          {renderChangedWhitespaceText(span.text, searchQuery, 'delete')}
        </del>
      );
    }
    if (span.type === 'insert') {
      const isWsOnly = /^[ \t\r\n]+$/.test(span.text);
      return (
        <ins
          key={idx}
          className={`rounded-xs bg-emerald-200/80 px-0.5 text-emerald-950 no-underline ${
            isWsOnly ? 'inline-block font-mono text-[13px] leading-snug align-baseline' : ''
          }`}
        >
          {renderChangedWhitespaceText(span.text, searchQuery, 'insert')}
        </ins>
      );
    }
    if (mode === 'old' || mode === 'new' || mode === 'unified') {
      return (
        <React.Fragment key={idx}>
          {renderEqualWhitespaceText(span.text, searchQuery, highlightEqualTabs)}
        </React.Fragment>
      );
    }
    return null;
  });
}

function blockTypographyClass(kind?: DocBlock['kind']): string {
  switch (kind) {
    case 'heading1':
      return 'font-display text-base font-bold text-slate-900 tracking-tight';
    case 'heading2':
      return 'font-display text-[15px] font-semibold text-slate-900';
    case 'heading3':
      return 'font-display text-sm font-semibold text-slate-800';
    case 'list':
      return 'text-sm leading-normal text-slate-800 pl-3';
    default:
      return 'text-sm leading-normal text-slate-800';
  }
}

function renderDocRuns(
  runs: DocRun[],
  searchQuery: string,
  allowColor: boolean,
): React.ReactNode {
  return runs.map((run, idx) => (
    <span
      key={idx}
      className={blockStyleClasses(run.style, true)}
      style={buildBlockInlineStyle(run.style, true, allowColor)}
    >
      {highlightSearch(run.text, searchQuery)}
    </span>
  ));
}

function formatTableDiffSummary(tableDiff: TableDiff, showStyleVisuals: boolean): string | null {
  const parts: string[] = [];
  if (tableDiff.stats.addedRows > 0) parts.push(`${tableDiff.stats.addedRows} baris ditambah`);
  if (tableDiff.stats.removedRows > 0) parts.push(`${tableDiff.stats.removedRows} baris dihapus`);
  if (tableDiff.stats.modifiedCells > 0) parts.push(`${tableDiff.stats.modifiedCells} sel diubah`);
  if (showStyleVisuals && tableDiff.stats.styleChangedCells > 0) {
    parts.push(`${tableDiff.stats.styleChangedCells} sel format berubah`);
  }
  return parts.length > 0 ? parts.join(' · ') : null;
}

function renderTableDiffCellContent(
  cell: TableCellDiff,
  diffMode: 'old' | 'new' | 'unified',
  showStyleVisuals: boolean,
  searchQuery: string,
): {
  tdClass: string;
  inlineStyle: React.CSSProperties | undefined;
  content: React.ReactNode;
  title?: string;
} {
  if (cell.type === 'modify') {
    const activeStyle = diffMode === 'old' ? cell.oldStyle : (cell.newStyle ?? cell.oldStyle);
    const spans =
      diffMode === 'old'
        ? cell.oldSpans
        : diffMode === 'new'
          ? cell.newSpans
          : cell.unifiedSpans;
    const bg =
      diffMode === 'old'
        ? 'bg-rose-50/85'
        : diffMode === 'new'
          ? 'bg-emerald-50/85'
          : 'bg-amber-50/60';
    const cellWsNote =
      diffMode !== 'old' && cell.hasWhitespaceDiff
        ? describeWhitespaceDiffNote(cell.oldSpans, cell.newSpans)
        : null;
    const showCellStyleNote =
      diffMode !== 'old' && showStyleVisuals && cell.styleChanges && cell.styleChanges.length > 0;

    return {
      tdClass: `${bg} ${blockStyleClasses(activeStyle, showStyleVisuals)}`,
      inlineStyle: buildBlockInlineStyle(activeStyle, showStyleVisuals, true),
      title: showCellStyleNote ? `Format berubah: ${cell.styleChanges!.join(', ')}` : undefined,
      content: (
        <>
          <span>
            {spans
              ? renderSpans(spans, searchQuery, diffMode, Boolean(cell.hasWhitespaceDiff))
              : highlightSearch(
                  (diffMode === 'old' ? cell.oldText : cell.newText) ?? '',
                  searchQuery,
                )}
          </span>
          {cellWsNote && (
            <span
              data-testid="table-cell-ws-note"
              className="mt-0.5 block font-sans text-[10px] font-normal leading-snug text-sky-800"
            >
              {cellWsNote}
            </span>
          )}
          {showCellStyleNote && (
            <span
              data-testid="table-cell-style-note"
              className="mt-0.5 block font-sans text-[10px] font-normal leading-snug text-amber-800"
            >
              Format: {cell.styleChanges!.join(', ')}
            </span>
          )}
        </>
      ),
    };
  }

  if (cell.type === 'delete') {
    if (diffMode === 'new') {
      return {
        tdClass: 'bg-slate-50/80 text-slate-300 select-none',
        inlineStyle: undefined,
        content: '—',
      };
    }
    return {
      tdClass: `bg-rose-100/75 text-rose-950 line-through decoration-rose-600/60 ${blockStyleClasses(cell.oldStyle, showStyleVisuals)}`,
      inlineStyle: buildBlockInlineStyle(cell.oldStyle, showStyleVisuals, false),
      content: highlightSearch(cell.oldText ?? '', searchQuery),
    };
  }

  if (cell.type === 'insert') {
    if (diffMode === 'old') {
      return {
        tdClass: 'bg-slate-50/80 text-slate-300 select-none',
        inlineStyle: undefined,
        content: '—',
      };
    }
    return {
      tdClass: `bg-emerald-100/75 text-emerald-950 ${blockStyleClasses(cell.newStyle, showStyleVisuals)}`,
      inlineStyle: buildBlockInlineStyle(cell.newStyle, showStyleVisuals, false),
      content: highlightSearch(cell.newText ?? '', searchQuery),
    };
  }

  if (cell.type === 'style-only') {
    const activeStyle = diffMode === 'old' ? cell.oldStyle : (cell.newStyle ?? cell.oldStyle);
    const text = (diffMode === 'old' ? cell.oldText : cell.newText) ?? '';
    const styleLabel = cell.styleChanges?.join(', ');
    if (!showStyleVisuals) {
      return {
        tdClass: '',
        inlineStyle: undefined,
        content: highlightSearch(text, searchQuery),
      };
    }
    return {
      tdClass: `bg-amber-50/85 ring-1 ring-inset ring-amber-300/80 ${blockStyleClasses(activeStyle, true)}`,
      inlineStyle: buildBlockInlineStyle(activeStyle, true, true),
      title: styleLabel ? `Format berubah: ${styleLabel}` : undefined,
      content: (
        <>
          <span>{highlightSearch(text, searchQuery)}</span>
          {diffMode !== 'old' && styleLabel && (
            <span
              data-testid="table-cell-style-note"
              className="mt-0.5 block font-sans text-[10px] font-normal leading-snug text-amber-800"
            >
              Format: {styleLabel}
            </span>
          )}
        </>
      ),
    };
  }

  // cell.type === 'equal'
  const activeStyle = diffMode === 'old' ? cell.oldStyle : (cell.newStyle ?? cell.oldStyle);
  const text = (diffMode === 'old' ? cell.oldText : cell.newText) ?? '';
  return {
    tdClass: blockStyleClasses(activeStyle, showStyleVisuals),
    inlineStyle: buildBlockInlineStyle(activeStyle, showStyleVisuals, true),
    content: highlightSearch(text, searchQuery),
  };
}

const BlockTable: React.FC<{
  rows: string[][];
  cellStyles?: Array<Array<BlockStyle | undefined>>;
  tableDiff?: TableDiff;
  diffMode?: 'old' | 'new' | 'unified';
  wholeTableType?: 'insert' | 'delete';
  showStyleVisuals: boolean;
  searchQuery: string;
}> = ({
  rows,
  cellStyles,
  tableDiff,
  diffMode,
  wholeTableType,
  showStyleVisuals,
  searchQuery,
}) => {
  if (tableDiff && diffMode) {
    const summary =
      diffMode !== 'old' ? formatTableDiffSummary(tableDiff, showStyleVisuals) : null;

    return (
      <div className="space-y-1">
        <div
          data-testid="diff-table"
          data-table-mode={diffMode}
          className="overflow-x-auto rounded border border-slate-200/90 bg-white/90"
        >
          <table className="w-full border-collapse text-left text-xs">
            <tbody>
              {tableDiff.rows.map((tRow, rIdx) => {
                const isGhostRow =
                  (diffMode === 'old' && tRow.type === 'insert') ||
                  (diffMode === 'new' && tRow.type === 'delete');

                const rowGutter = isGhostRow
                  ? { sym: '', cls: 'text-slate-300', label: '' }
                  : tRow.type === 'delete'
                    ? { sym: '−', cls: 'text-rose-700', label: 'Baris tabel dihapus' }
                    : tRow.type === 'insert'
                      ? { sym: '+', cls: 'text-emerald-700', label: 'Baris tabel ditambahkan' }
                      : tRow.type === 'modify'
                        ? { sym: '~', cls: 'text-amber-700', label: 'Baris tabel diubah' }
                        : { sym: '', cls: 'text-slate-300', label: 'Baris tabel sama' };

                const rowCls = isGhostRow
                  ? 'border-t border-slate-200/80 bg-slate-50/75 text-slate-300 first:border-t-0'
                  : tRow.type === 'delete'
                    ? 'border-t border-rose-200/80 bg-rose-50/90 first:border-t-0'
                    : tRow.type === 'insert'
                      ? 'border-t border-emerald-200/80 bg-emerald-50/90 first:border-t-0'
                      : rIdx === 0
                        ? 'bg-slate-100/90 font-semibold text-slate-900'
                        : 'border-t border-slate-200/80';

                return (
                  <tr
                    key={rIdx}
                    data-table-row-diff={tRow.type}
                    data-table-row-ghost={isGhostRow ? 'true' : undefined}
                    className={rowCls}
                  >
                    <td
                      aria-label={rowGutter.label || undefined}
                      title={rowGutter.label || undefined}
                      className={`w-6 border-r border-slate-200/70 px-1.5 py-1.5 text-center align-top font-mono text-[11px] font-semibold select-none ${rowGutter.cls}`}
                    >
                      {rowGutter.sym}
                    </td>
                    {tRow.cells.map((cell, cIdx) => {
                      if (isGhostRow) {
                        return (
                          <td
                            key={cIdx}
                            data-table-cell-diff={cell.type}
                            className="border-r border-slate-200/70 px-2.5 py-1.5 last:border-r-0 align-top text-slate-300 select-none"
                          >
                            —
                          </td>
                        );
                      }

                      if (tRow.type === 'delete') {
                        return (
                          <td
                            key={cIdx}
                            data-table-cell-diff="delete"
                            className={`border-r border-rose-200/70 px-2.5 py-1.5 last:border-r-0 align-top whitespace-pre-wrap [tab-size:4] text-rose-950 line-through decoration-rose-600/60 ${blockStyleClasses(cell.oldStyle, showStyleVisuals)}`}
                            style={buildBlockInlineStyle(cell.oldStyle, showStyleVisuals, false)}
                          >
                            {highlightSearch(cell.oldText ?? '', searchQuery)}
                          </td>
                        );
                      }

                      if (tRow.type === 'insert') {
                        return (
                          <td
                            key={cIdx}
                            data-table-cell-diff="insert"
                            className={`border-r border-emerald-200/70 px-2.5 py-1.5 last:border-r-0 align-top whitespace-pre-wrap [tab-size:4] text-emerald-950 ${blockStyleClasses(cell.newStyle, showStyleVisuals)}`}
                            style={buildBlockInlineStyle(cell.newStyle, showStyleVisuals, false)}
                          >
                            {highlightSearch(cell.newText ?? '', searchQuery)}
                          </td>
                        );
                      }

                      const rendered = renderTableDiffCellContent(
                        cell,
                        diffMode,
                        showStyleVisuals,
                        searchQuery,
                      );
                      return (
                        <td
                          key={cIdx}
                          data-table-cell-diff={cell.type}
                          title={rendered.title}
                          className={`border-r border-slate-200/70 px-2.5 py-1.5 last:border-r-0 align-top whitespace-pre-wrap [tab-size:4] ${rendered.tdClass}`}
                          style={rendered.inlineStyle}
                        >
                          {rendered.content}
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
        {summary && (
          <p
            data-testid="table-diff-summary"
            className="text-[11px] leading-snug text-slate-600"
          >
            <span className="font-medium text-slate-700">Ringkasan tabel:</span> {summary}
          </p>
        )}
      </div>
    );
  }

  const isWholeDel = wholeTableType === 'delete';
  const isWholeIns = wholeTableType === 'insert';

  return (
    <div
      data-testid="diff-table"
      data-table-whole={wholeTableType}
      className={`overflow-x-auto rounded border ${
        isWholeDel
          ? 'border-rose-200 bg-rose-50/70'
          : isWholeIns
            ? 'border-emerald-200 bg-emerald-50/70'
            : 'border-slate-200/90 bg-white/80'
      }`}
    >
      <table className="w-full border-collapse text-left text-xs">
        <tbody>
          {rows.map((cells, rIdx) => (
            <tr
              key={rIdx}
              data-table-row-diff={wholeTableType ?? 'equal'}
              className={
                isWholeDel
                  ? 'border-t border-rose-200/70 first:border-t-0 text-rose-950'
                  : isWholeIns
                    ? 'border-t border-emerald-200/70 first:border-t-0 text-emerald-950'
                    : rIdx === 0
                      ? 'bg-slate-100/90 font-semibold text-slate-900'
                      : 'border-t border-slate-200/80'
              }
            >
              {(isWholeDel || isWholeIns) && (
                <td
                  aria-hidden="true"
                  className={`w-6 border-r px-1.5 py-1.5 text-center align-top font-mono text-[11px] font-semibold select-none ${
                    isWholeDel
                      ? 'border-rose-200/70 text-rose-700'
                      : 'border-emerald-200/70 text-emerald-700'
                  }`}
                >
                  {isWholeDel ? '−' : '+'}
                </td>
              )}
              {cells.map((cell, cIdx) => {
                const cellStyle = cellStyles?.[rIdx]?.[cIdx];
                return (
                  <td
                    key={cIdx}
                    data-table-cell-diff={wholeTableType ?? 'equal'}
                    className={`border-r px-2.5 py-1.5 last:border-r-0 align-top whitespace-pre-wrap [tab-size:4] ${
                      isWholeDel
                        ? 'border-rose-200/70 line-through decoration-rose-600/60'
                        : isWholeIns
                          ? 'border-emerald-200/70'
                          : 'border-slate-200/70'
                    } ${blockStyleClasses(cellStyle, showStyleVisuals)}`}
                    style={buildBlockInlineStyle(
                      cellStyle,
                      showStyleVisuals,
                      !isWholeDel && !isWholeIns,
                    )}
                  >
                    {highlightSearch(cell, searchQuery)}
                  </td>
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
};

function blockAlignClasses(style: BlockStyle | undefined, enabled: boolean): string {
  if (!enabled || !style) return '';
  if (style.align === 'center') return 'text-center';
  if (style.align === 'right') return 'text-right';
  if (style.align === 'justify') return 'text-justify';
  return '';
}

function blockStyleClasses(style: BlockStyle | undefined, enabled: boolean): string {
  if (!enabled || !style) return '';
  const parts: string[] = [];
  if (style.bold) parts.push('font-semibold');
  if (style.italic) parts.push('italic');
  if (style.underline) parts.push('underline decoration-slate-400 underline-offset-2');
  if (style.strike) parts.push('line-through');
  const alignCls = blockAlignClasses(style, enabled);
  if (alignCls) parts.push(alignCls);
  return parts.join(' ');
}

function formatImageSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

const BlockImage: React.FC<{ image: DocImage; onLoadImage?: () => void }> = ({
  image,
  onLoadImage,
}) => (
  <figure className="space-y-1.5">
    {image.dataUrl ? (
      <div className="overflow-hidden rounded border border-slate-200 bg-white p-2">
        <img
          src={image.dataUrl}
          alt={image.altText || image.fileName}
          onLoad={onLoadImage}
          className="max-h-44 w-full object-contain"
        />
      </div>
    ) : (
      <div className="flex h-24 items-center justify-center rounded border border-dashed border-slate-300 bg-slate-50 px-3 text-center text-xs text-slate-500">
        Pratinjau dilewati untuk gambar berukuran besar ({formatImageSize(image.byteLength)})
      </div>
    )}
    <figcaption className="flex flex-wrap items-center gap-x-2 text-[11px] text-slate-500 tabular-nums">
      <span className="font-medium text-slate-700">{image.altText || image.fileName}</span>
      <span aria-hidden="true">·</span>
      <span>{image.fileName}</span>
      <span aria-hidden="true">·</span>
      <span>{formatImageSize(image.byteLength)}</span>
    </figcaption>
  </figure>
);

const StyleChangeNotes: React.FC<{ notes?: string[] }> = ({ notes }) => {
  if (!notes || notes.length === 0) return null;
  return (
    <p
      data-testid="style-change-notes"
      className="mt-1 text-[11px] leading-snug text-amber-800"
    >
      <span className="font-medium">Format &amp; media:</span> {notes.join(' · ')}
    </p>
  );
};

const WhitespaceChangeNote: React.FC<{ note: string | null }> = ({ note }) => {
  if (!note) return null;
  return (
    <p
      data-testid="whitespace-change-note"
      className="mt-1 text-[11px] leading-snug text-sky-800"
    >
      <span className="font-medium">Spasi &amp; Tab:</span> {note}
    </p>
  );
};

interface SplitPaneRowProps {
  side: ScrollPaneSide;
  row: DiffRow;
  compareMode: CompareMode;
  measureKey: string;
  top: number;
  alignedHeight: number;
  isActive: boolean;
  isActiveSearchMatch: boolean;
  searchQuery: string;
  onMeasureNaturalHeight: (
    scope: string,
    side: ScrollPaneSide,
    id: number,
    height: number,
  ) => void;
  onSelect: (row: DiffRow) => void;
}

/**
 * Renders one side (Left A or Right B) of a split diff row inside its own scrollable panel.
 * Measures the inner content wrapper's natural height so both panes stay perfectly aligned
 * at `max(leftNaturalHeight, rightNaturalHeight)` without height-inflation feedback.
 */
const SplitPaneRow: React.FC<SplitPaneRowProps> = React.memo(
  ({
    side,
    row,
    compareMode,
    measureKey,
    top,
    alignedHeight,
    isActive,
    isActiveSearchMatch,
    searchQuery,
    onMeasureNaturalHeight,
    onSelect,
  }) => {
    const innerRef = useRef<HTMLDivElement>(null);

    const reportHeight = useCallback(() => {
      const node = innerRef.current;
      if (!node) return;
      const h = measureSplitRowBorderBoxHeight(node.getBoundingClientRect().height);
      if (h > 0) onMeasureNaturalHeight(measureKey, side, row.id, h);
    }, [measureKey, side, row.id, onMeasureNaturalHeight]);

    useLayoutEffect(() => {
      reportHeight();
    }, [reportHeight]);

    useEffect(() => {
      const node = innerRef.current;
      if (!node) return;
      reportHeight();
      if (typeof ResizeObserver !== 'undefined') {
        const ro = new ResizeObserver(reportHeight);
        ro.observe(node);
        return () => ro.disconnect();
      }
      return undefined;
    }, [reportHeight]);

    const isLeft = side === 'left';
    const block = isLeft ? row.oldBlock : row.newBlock;
    const lineNum = isLeft ? row.oldNumber : row.newNumber;
    const showStyleVisuals = compareMode === 'full';
    const styleCls = blockStyleClasses(block?.style, showStyleVisuals);
    const hasWsDiff =
      row.type === 'modify' && !row.tableDiff && hasWhitespaceOrTabDiff(row.oldSpans, row.newSpans);
    const wsNote =
      !isLeft && row.type === 'modify' && !row.tableDiff
        ? describeWhitespaceDiffNote(row.oldSpans, row.newSpans)
        : null;

    const bgClass = isLeft
      ? row.type === 'delete'
        ? 'bg-rose-50/75'
        : row.type === 'modify'
          ? row.isStyleOnlyChange
            ? 'bg-amber-50/55'
            : 'bg-rose-50/45'
          : row.type === 'insert'
            ? 'bg-slate-50/70'
            : 'bg-white'
      : row.type === 'insert'
        ? 'bg-emerald-50/75'
        : row.type === 'modify'
          ? row.isStyleOnlyChange
            ? 'bg-amber-50/55'
            : 'bg-emerald-50/45'
          : row.type === 'delete'
            ? 'bg-slate-50/70'
            : 'bg-white';

    const activeRing = isActiveSearchMatch
      ? 'ring-2 ring-inset ring-amber-500/80 z-10'
      : isActive
        ? 'ring-2 ring-inset ring-slate-900/25 z-10'
        : '';

    const marker = isLeft
      ? row.type === 'delete'
        ? { sym: '−', cls: 'text-rose-700' }
        : row.type === 'modify'
          ? { sym: '~', cls: 'text-amber-700' }
          : { sym: '', cls: 'text-slate-300' }
      : row.type === 'insert'
        ? { sym: '+', cls: 'text-emerald-700' }
        : row.type === 'modify'
          ? { sym: '~', cls: 'text-amber-700' }
          : { sym: '', cls: 'text-slate-300' };

    return (
      <div
        data-diff-row={row.id}
        data-diff-side={side}
        data-diff-type={row.type}
        data-search-active={isActiveSearchMatch ? 'true' : undefined}
        style={{ transform: `translateY(${top}px)`, height: `${alignedHeight}px` }}
        onClick={() => onSelect(row)}
        className={`absolute left-0 right-0 top-0 overflow-hidden border-b border-slate-200/80 ${bgClass} ${activeRing}`}
      >
        <div ref={innerRef} className="grid grid-cols-[40px_20px_1fr] items-start gap-2 px-3 py-2 sm:px-4">
          <span className="font-mono text-[11px] text-slate-400 tabular-nums text-right select-none pt-0.5">
            {lineNum ?? ''}
          </span>
          <span
            aria-hidden="true"
            className={`font-mono text-xs font-semibold text-center select-none pt-0.5 ${marker.cls}`}
          >
            {marker.sym}
          </span>
          <div className={`min-w-0 break-words ${blockTypographyClass(block?.kind)}`}>
            {block ? (
              block.kind === 'image' && block.image ? (
                <BlockImage image={block.image} onLoadImage={reportHeight} />
              ) : block.kind === 'table' && block.tableRows ? (
                <BlockTable
                  rows={block.tableRows}
                  cellStyles={block.tableCellStyles}
                  tableDiff={row.type === 'modify' ? row.tableDiff : undefined}
                  diffMode={row.type === 'modify' && row.tableDiff ? (isLeft ? 'old' : 'new') : undefined}
                  wholeTableType={
                    isLeft && row.type === 'delete'
                      ? 'delete'
                      : !isLeft && row.type === 'insert'
                        ? 'insert'
                        : undefined
                  }
                  showStyleVisuals={showStyleVisuals}
                  searchQuery={searchQuery}
                />
              ) : row.type === 'modify' && (isLeft ? row.oldSpans : row.newSpans) ? (
                <p
                  className={`whitespace-pre-wrap [tab-size:4] ${styleCls}`}
                  style={buildBlockInlineStyle(block.style, showStyleVisuals, true)}
                >
                  {block.kind === 'list' && (
                    <span className="mr-1.5 text-slate-400" aria-hidden="true">
                      •
                    </span>
                  )}
                  {renderSpans(
                    (isLeft ? row.oldSpans : row.newSpans)!,
                    searchQuery,
                    isLeft ? 'old' : 'new',
                    hasWsDiff,
                  )}
                </p>
              ) : (
                <p
                  className={`whitespace-pre-wrap [tab-size:4] ${
                    showStyleVisuals && block.runs
                      ? blockAlignClasses(block.style, showStyleVisuals)
                      : styleCls
                  } ${
                    isLeft && row.type === 'delete'
                      ? 'text-rose-950'
                      : !isLeft && row.type === 'insert'
                        ? 'text-emerald-950'
                        : ''
                  }`}
                  style={
                    showStyleVisuals && block.runs
                      ? undefined
                      : buildBlockInlineStyle(
                          block.style,
                          showStyleVisuals,
                          row.type !== 'delete' && row.type !== 'insert',
                        )
                  }
                >
                  {block.kind === 'list' && (
                    <span className="mr-1.5 text-slate-400" aria-hidden="true">
                      •
                    </span>
                  )}
                  {showStyleVisuals && block.runs
                    ? renderDocRuns(
                        block.runs,
                        searchQuery,
                        row.type !== 'delete' && row.type !== 'insert',
                      )
                    : highlightSearch(block.text, searchQuery)}
                </p>
              )
            ) : (
              <span className="text-xs italic text-slate-400 select-none">
                {isLeft ? '(Tidak ada di dokumen asli)' : '(Dihapus pada revisi)'}
              </span>
            )}
            {!isLeft && <WhitespaceChangeNote note={wsNote} />}
            {showStyleVisuals && !isLeft && <StyleChangeNotes notes={row.styleChanges} />}
          </div>
        </div>
      </div>
    );
  },
);

SplitPaneRow.displayName = 'SplitPaneRow';

interface SingleStreamRowProps {
  row: DiffRow;
  top: number;
  viewMode: ViewMode;
  compareMode: CompareMode;
  measureKey: string;
  isActive: boolean;
  isActiveSearchMatch: boolean;
  searchQuery: string;
  onHeight: (scope: string, id: number, height: number) => void;
  onSelect: (row: DiffRow) => void;
}

/**
 * Used for Unified view (desktop & mobile) and Stacked Split view on narrow mobile (< md).
 */
const SingleStreamRow: React.FC<SingleStreamRowProps> = React.memo(
  ({
    row,
    top,
    viewMode,
    compareMode,
    measureKey,
    isActive,
    isActiveSearchMatch,
    searchQuery,
    onHeight,
    onSelect,
  }) => {
    const elRef = useRef<HTMLDivElement>(null);

    const reportHeight = useCallback(() => {
      const node = elRef.current;
      if (!node) return;
      const h = measureSingleRowBorderBoxHeight(node.getBoundingClientRect().height);
      if (h > 0) onHeight(measureKey, row.id, h);
    }, [measureKey, row.id, onHeight]);

    useLayoutEffect(() => {
      reportHeight();
    }, [reportHeight]);

    useEffect(() => {
      const node = elRef.current;
      if (!node) return;
      reportHeight();
      if (typeof ResizeObserver !== 'undefined') {
        const ro = new ResizeObserver(reportHeight);
        ro.observe(node);
        return () => ro.disconnect();
      }
      return undefined;
    }, [reportHeight]);

    const showStyleVisuals = compareMode === 'full';
    const hasWsDiff =
      row.type === 'modify' && !row.tableDiff && hasWhitespaceOrTabDiff(row.oldSpans, row.newSpans);
    const wsNote =
      row.type === 'modify' && !row.tableDiff
        ? describeWhitespaceDiffNote(row.oldSpans, row.newSpans)
        : null;
    const activeRing = isActiveSearchMatch
      ? 'ring-2 ring-inset ring-amber-500/80 z-10'
      : isActive
        ? 'ring-2 ring-inset ring-slate-900/25 z-10'
        : '';

    if (viewMode === 'unified') {
      const bgClass =
        row.type === 'insert'
          ? 'bg-emerald-50/70'
          : row.type === 'delete'
            ? 'bg-rose-50/70'
            : row.type === 'modify'
              ? 'bg-amber-50/60'
              : 'bg-white';

      const marker =
        row.type === 'insert'
          ? { sym: '+', cls: 'text-emerald-700', label: 'Ditambahkan' }
          : row.type === 'delete'
            ? { sym: '−', cls: 'text-rose-700', label: 'Dihapus' }
            : row.type === 'modify'
              ? { sym: '~', cls: 'text-amber-700', label: 'Diubah' }
              : { sym: '=', cls: 'text-slate-300', label: 'Tidak berubah' };

      const primaryBlock = row.newBlock ?? row.oldBlock;

      return (
        <div
          ref={elRef}
          data-diff-row={row.id}
          data-diff-type={row.type}
          data-search-active={isActiveSearchMatch ? 'true' : undefined}
          style={{ transform: `translateY(${top}px)` }}
          onClick={() => onSelect(row)}
          className={`absolute left-0 right-0 top-0 border-b border-slate-200/80 ${bgClass} ${activeRing}`}
        >
          <div className="grid grid-cols-[44px_44px_28px_1fr] items-start gap-2 px-3 py-2 sm:px-5">
            <span className="font-mono text-[11px] text-slate-400 tabular-nums text-right select-none pt-0.5">
              {row.oldNumber ?? '—'}
            </span>
            <span className="font-mono text-[11px] text-slate-400 tabular-nums text-right select-none pt-0.5">
              {row.newNumber ?? '—'}
            </span>
            <span
              title={marker.label}
              aria-label={marker.label}
              className={`font-mono text-xs font-semibold text-center select-none pt-0.5 ${marker.cls}`}
            >
              {marker.sym}
            </span>
            <div className={`min-w-0 break-words ${blockTypographyClass(primaryBlock?.kind)}`}>
              {primaryBlock?.kind === 'image' && primaryBlock.image ? (
                <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
                  {row.oldBlock?.image && (
                    <div>
                      <p className="mb-1 text-[11px] font-medium text-rose-700">Gambar Asli (A):</p>
                      <BlockImage image={row.oldBlock.image} onLoadImage={reportHeight} />
                    </div>
                  )}
                  {row.newBlock?.image && (
                    <div>
                      <p className="mb-1 text-[11px] font-medium text-emerald-700">Gambar Revisi (B):</p>
                      <BlockImage image={row.newBlock.image} onLoadImage={reportHeight} />
                    </div>
                  )}
                </div>
              ) : primaryBlock?.kind === 'table' && primaryBlock.tableRows ? (
                row.type === 'modify' && row.tableDiff ? (
                  <BlockTable
                    rows={primaryBlock.tableRows}
                    cellStyles={primaryBlock.tableCellStyles}
                    tableDiff={row.tableDiff}
                    diffMode="unified"
                    showStyleVisuals={showStyleVisuals}
                    searchQuery={searchQuery}
                  />
                ) : (
                  <BlockTable
                    rows={primaryBlock.tableRows}
                    cellStyles={primaryBlock.tableCellStyles}
                    wholeTableType={
                      row.type === 'delete' ? 'delete' : row.type === 'insert' ? 'insert' : undefined
                    }
                    showStyleVisuals={showStyleVisuals}
                    searchQuery={searchQuery}
                  />
                )
              ) : row.type === 'modify' && row.unifiedSpans ? (
                <p
                  className={`whitespace-pre-wrap [tab-size:4] ${blockStyleClasses(primaryBlock?.style, showStyleVisuals)}`}
                  style={buildBlockInlineStyle(primaryBlock?.style, showStyleVisuals, true)}
                >
                  {primaryBlock?.kind === 'list' && (
                    <span className="mr-1.5 text-slate-400" aria-hidden="true">
                      •
                    </span>
                  )}
                  {renderSpans(row.unifiedSpans, searchQuery, 'unified', hasWsDiff)}
                </p>
              ) : (
                <p
                  className={`whitespace-pre-wrap [tab-size:4] ${
                    showStyleVisuals && primaryBlock?.runs
                      ? blockAlignClasses(primaryBlock.style, showStyleVisuals)
                      : blockStyleClasses(primaryBlock?.style, showStyleVisuals)
                  }`}
                  style={
                    showStyleVisuals && primaryBlock?.runs
                      ? undefined
                      : buildBlockInlineStyle(
                          primaryBlock?.style,
                          showStyleVisuals,
                          row.type !== 'delete' && row.type !== 'insert',
                        )
                  }
                >
                  {primaryBlock?.kind === 'list' && (
                    <span className="mr-1.5 text-slate-400" aria-hidden="true">
                      •
                    </span>
                  )}
                  {showStyleVisuals && primaryBlock?.runs
                    ? renderDocRuns(
                        primaryBlock.runs,
                        searchQuery,
                        row.type !== 'delete' && row.type !== 'insert',
                      )
                    : highlightSearch(primaryBlock?.text ?? '', searchQuery)}
                </p>
              )}
              <WhitespaceChangeNote note={wsNote} />
              {showStyleVisuals && <StyleChangeNotes notes={row.styleChanges} />}
            </div>
          </div>
        </div>
      );
    }

    // Stacked mobile split fallback (< md)
    const leftBg =
      row.type === 'delete'
        ? 'bg-rose-50/75'
        : row.type === 'modify'
          ? row.isStyleOnlyChange
            ? 'bg-amber-50/55'
            : 'bg-rose-50/45'
          : row.type === 'insert'
            ? 'bg-slate-50/70'
            : 'bg-white';
    const rightBg =
      row.type === 'insert'
        ? 'bg-emerald-50/75'
        : row.type === 'modify'
          ? row.isStyleOnlyChange
            ? 'bg-amber-50/55'
            : 'bg-emerald-50/45'
          : row.type === 'delete'
            ? 'bg-slate-50/70'
            : 'bg-white';

    return (
      <div
        ref={elRef}
        data-diff-row={row.id}
        data-diff-type={row.type}
        data-search-active={isActiveSearchMatch ? 'true' : undefined}
        style={{ transform: `translateY(${top}px)` }}
        onClick={() => onSelect(row)}
        className={`absolute left-0 right-0 top-0 grid grid-cols-1 border-b border-slate-200/80 ${activeRing}`}
      >
        <div className={`grid grid-cols-[40px_20px_1fr] items-start gap-2 border-b border-slate-200/60 px-3 py-2 ${leftBg}`}>
          <span className="font-mono text-[11px] text-slate-400 tabular-nums text-right select-none pt-0.5">
            {row.oldNumber ?? ''}
          </span>
          <span aria-hidden="true" className="font-mono text-xs font-semibold text-center select-none pt-0.5 text-rose-700">
            {row.type === 'delete' ? '−' : row.type === 'modify' ? '~' : ''}
          </span>
          <div className={`min-w-0 break-words ${blockTypographyClass(row.oldBlock?.kind)}`}>
            <span className="mb-1 block font-mono text-[10px] font-medium text-slate-400">
              Asli (A)
            </span>
            {row.oldBlock ? (
              row.oldBlock.kind === 'image' && row.oldBlock.image ? (
                <BlockImage image={row.oldBlock.image} onLoadImage={reportHeight} />
              ) : row.oldBlock.kind === 'table' && row.oldBlock.tableRows ? (
                <BlockTable
                  rows={row.oldBlock.tableRows}
                  cellStyles={row.oldBlock.tableCellStyles}
                  tableDiff={row.type === 'modify' ? row.tableDiff : undefined}
                  diffMode={row.type === 'modify' && row.tableDiff ? 'old' : undefined}
                  wholeTableType={row.type === 'delete' ? 'delete' : undefined}
                  showStyleVisuals={showStyleVisuals}
                  searchQuery={searchQuery}
                />
              ) : row.type === 'modify' && row.oldSpans ? (
                <p
                  className={`whitespace-pre-wrap [tab-size:4] ${blockStyleClasses(row.oldBlock.style, showStyleVisuals)}`}
                  style={buildBlockInlineStyle(row.oldBlock.style, showStyleVisuals, true)}
                >
                  {renderSpans(row.oldSpans, searchQuery, 'old', hasWsDiff)}
                </p>
              ) : (
                <p
                  className={`whitespace-pre-wrap [tab-size:4] ${
                    showStyleVisuals && row.oldBlock.runs
                      ? blockAlignClasses(row.oldBlock.style, showStyleVisuals)
                      : blockStyleClasses(row.oldBlock.style, showStyleVisuals)
                  }`}
                  style={
                    showStyleVisuals && row.oldBlock.runs
                      ? undefined
                      : buildBlockInlineStyle(
                          row.oldBlock.style,
                          showStyleVisuals,
                          row.type !== 'delete',
                        )
                  }
                >
                  {showStyleVisuals && row.oldBlock.runs
                    ? renderDocRuns(row.oldBlock.runs, searchQuery, row.type !== 'delete')
                    : highlightSearch(row.oldBlock.text, searchQuery)}
                </p>
              )
            ) : (
              <span className="text-xs italic text-slate-400">(Tidak ada di dokumen asli)</span>
            )}
          </div>
        </div>
        <div className={`grid grid-cols-[40px_20px_1fr] items-start gap-2 px-3 py-2 ${rightBg}`}>
          <span className="font-mono text-[11px] text-slate-400 tabular-nums text-right select-none pt-0.5">
            {row.newNumber ?? ''}
          </span>
          <span aria-hidden="true" className="font-mono text-xs font-semibold text-center select-none pt-0.5 text-emerald-700">
            {row.type === 'insert' ? '+' : row.type === 'modify' ? '~' : ''}
          </span>
          <div className={`min-w-0 break-words ${blockTypographyClass(row.newBlock?.kind)}`}>
            <span className="mb-1 block font-mono text-[10px] font-medium text-slate-400">
              Revisi (B)
            </span>
            {row.newBlock ? (
              row.newBlock.kind === 'image' && row.newBlock.image ? (
                <BlockImage image={row.newBlock.image} onLoadImage={reportHeight} />
              ) : row.newBlock.kind === 'table' && row.newBlock.tableRows ? (
                <BlockTable
                  rows={row.newBlock.tableRows}
                  cellStyles={row.newBlock.tableCellStyles}
                  tableDiff={row.type === 'modify' ? row.tableDiff : undefined}
                  diffMode={row.type === 'modify' && row.tableDiff ? 'new' : undefined}
                  wholeTableType={row.type === 'insert' ? 'insert' : undefined}
                  showStyleVisuals={showStyleVisuals}
                  searchQuery={searchQuery}
                />
              ) : row.type === 'modify' && row.newSpans ? (
                <p
                  className={`whitespace-pre-wrap [tab-size:4] ${blockStyleClasses(row.newBlock.style, showStyleVisuals)}`}
                  style={buildBlockInlineStyle(row.newBlock.style, showStyleVisuals, true)}
                >
                  {renderSpans(row.newSpans, searchQuery, 'new', hasWsDiff)}
                </p>
              ) : (
                <p
                  className={`whitespace-pre-wrap [tab-size:4] ${
                    showStyleVisuals && row.newBlock.runs
                      ? blockAlignClasses(row.newBlock.style, showStyleVisuals)
                      : blockStyleClasses(row.newBlock.style, showStyleVisuals)
                  }`}
                  style={
                    showStyleVisuals && row.newBlock.runs
                      ? undefined
                      : buildBlockInlineStyle(
                          row.newBlock.style,
                          showStyleVisuals,
                          row.type !== 'insert',
                        )
                  }
                >
                  {showStyleVisuals && row.newBlock.runs
                    ? renderDocRuns(row.newBlock.runs, searchQuery, row.type !== 'insert')
                    : highlightSearch(row.newBlock.text, searchQuery)}
                </p>
              )
            ) : (
              <span className="text-xs italic text-slate-400">(Dihapus pada revisi)</span>
            )}
            <WhitespaceChangeNote note={wsNote} />
            {showStyleVisuals && <StyleChangeNotes notes={row.styleChanges} />}
          </div>
        </div>
      </div>
    );
  },
);

SingleStreamRow.displayName = 'SingleStreamRow';

function useIsDesktopSplit(): boolean {
  const [isDesktop, setIsDesktop] = useState(() =>
    typeof window !== 'undefined' ? window.innerWidth >= 768 : true,
  );

  useEffect(() => {
    const mq = window.matchMedia('(min-width: 768px)');
    const onChange = () => setIsDesktop(mq.matches);
    onChange();
    mq.addEventListener('change', onChange);
    return () => mq.removeEventListener('change', onChange);
  }, []);

  return isDesktop;
}

export const VirtualizedDiffViewport = forwardRef<
  VirtualizedDiffHandle,
  VirtualizedDiffViewportProps
>(
  (
    {
      rows,
      viewMode,
      compareMode,
      syncScroll,
      docAName,
      docBName,
      activeRowId,
      activeSearchRowId = null,
      searchQuery,
      hasNoChanges = false,
      totalDocRows = 0,
      onEnableFullMode,
      onSelectRow,
      onResetFilters,
    },
    ref,
  ) => {
    const isDesktop = useIsDesktopSplit();
    const isDualPane = viewMode === 'split' && isDesktop;

    const singleScrollRef = useRef<HTMLDivElement>(null);
    const leftScrollRef = useRef<HTMLDivElement>(null);
    const rightScrollRef = useRef<HTMLDivElement>(null);

    const [fontVersion, setFontVersion] = useState(0);

    // Re-measure rows when embedded or web fonts finish loading (e.g., custom notation fonts)
    useEffect(() => {
      if (typeof document === 'undefined' || !('fonts' in document)) return undefined;
      let active = true;
      const bump = () => {
        if (active) setFontVersion((v) => v + 1);
      };
      void document.fonts.ready.then(bump);
      document.fonts.addEventListener?.('loadingdone', bump);
      return () => {
        active = false;
        document.fonts.removeEventListener?.('loadingdone', bump);
      };
    }, []);

    const rowsIdentity = getRowsIdentity(rows);
    const baseScope = `${viewMode}:${isDesktop ? 1 : 0}:${compareMode}:${rowsIdentity}:${rows.length}`;
    const layoutScope = `${baseScope}:${fontVersion}`;
    const layoutScopeRef = useRef(layoutScope);
    useLayoutEffect(() => {
      layoutScopeRef.current = layoutScope;
    }, [layoutScope]);

    const [heightCache, setHeightCache] = useState<RowHeightCache>(() =>
      createRowHeightCache(layoutScope),
    );
    const [fallbackSettledScope, setFallbackSettledScope] = useState<string | null>(null);

    const hasMeasuredCurrentScope =
      heightCache.scope.startsWith(`${baseScope}:`) &&
      (isDualPane
        ? heightCache.left.size > 0 || heightCache.right.size > 0
        : heightCache.single.size > 0);
    const isInitialMeasureReady =
      rows.length === 0 || hasMeasuredCurrentScope || fallbackSettledScope === baseScope;

    // Safety fallback: ensure rows always reveal promptly even if ResizeObserver is unavailable
    useEffect(() => {
      if (isInitialMeasureReady) return;
      const timer = window.setTimeout(() => {
        setFallbackSettledScope(baseScope);
      }, 180);
      return () => window.clearTimeout(timer);
    }, [isInitialMeasureReady, baseScope]);

    const flushControllerRef = useRef<HeightFlushController | null>(null);
    const getFlushController = useCallback((): HeightFlushController => {
      if (flushControllerRef.current === null) {
        flushControllerRef.current = createHeightFlushController((drained) => {
          const targetScope = layoutScopeRef.current;
          setHeightCache((prev) => applyPendingHeightUpdates(prev, targetScope, drained));
        });
      }
      return flushControllerRef.current;
    }, []);

    const [singleScrollTop, setSingleScrollTop] = useState(0);
    const [leftScrollTop, setLeftScrollTop] = useState(0);
    const [rightScrollTop, setRightScrollTop] = useState(0);
    const [viewportHeight, setViewportHeight] = useState(640);

    const syncGuardRef = useRef(createScrollSyncGuard());
    const releaseTimerRef = useRef<number | null>(null);
    const pinnedAnchorRef = useRef<{
      rowId: number;
      alignTopOffset: number;
      expiresAt: number;
    } | null>(null);

    const clearPinnedAnchor = useCallback(() => {
      pinnedAnchorRef.current = null;
    }, []);

    // When re-enabling syncScroll, immediately align Right Pane to Left Pane's position
    useEffect(() => {
      if (!syncScroll || !isDualPane) return;
      const leftEl = leftScrollRef.current;
      const rightEl = rightScrollRef.current;
      if (!leftEl || !rightEl) return;

      const leftMax = leftEl.scrollHeight - leftEl.clientHeight;
      const rightMax = rightEl.scrollHeight - rightEl.clientHeight;
      const syncedTop = computeSyncedScrollTop(leftEl.scrollTop, leftMax, rightMax);
      if (Math.abs(rightEl.scrollTop - syncedTop) > 1) {
        syncGuardRef.current.shouldPropagate('left');
        rightEl.scrollTop = syncedTop;
        setRightScrollTop(syncedTop);
        if (releaseTimerRef.current !== null) window.clearTimeout(releaseTimerRef.current);
        releaseTimerRef.current = window.setTimeout(() => {
          syncGuardRef.current.release();
        }, 50);
      }
    }, [syncScroll, isDualPane]);

    // Observe scroll container viewport height
    useEffect(() => {
      const container = isDualPane ? leftScrollRef.current : singleScrollRef.current;
      if (!container) return;
      const updateHeight = () => {
        const h = container.clientHeight;
        if (h > 0) setViewportHeight(h);
      };
      updateHeight();
      if (typeof ResizeObserver !== 'undefined') {
        const ro = new ResizeObserver(updateHeight);
        ro.observe(container);
        return () => ro.disconnect();
      }
      return undefined;
    }, [isDualPane]);

    useEffect(() => {
      const controller = getFlushController();
      const syncGuard = syncGuardRef.current;
      controller.resumeIfPending();
      return () => {
        controller.cancel();
        if (releaseTimerRef.current !== null) {
          window.clearTimeout(releaseTimerRef.current);
          releaseTimerRef.current = null;
        }
        syncGuard.release();
      };
    }, [getFlushController]);

    const handleSingleRowHeight = useCallback(
      (scope: string, id: number, height: number) => {
        getFlushController().enqueueSingle(scope, id, height);
      },
      [getFlushController],
    );

    const handleSplitNaturalHeight = useCallback(
      (scope: string, side: ScrollPaneSide, id: number, height: number) => {
        getFlushController().enqueueSplit(scope, side, id, height);
      },
      [getFlushController],
    );

    // Compute aligned row heights & prefix sums from pure React state snapshot
    const { offsets, rowHeights, totalHeight } = useMemo(
      () => computeRowLayoutMetrics(rows, viewMode, isDualPane, heightCache, layoutScope),
      [rows, viewMode, isDualPane, heightCache, layoutScope],
    );

    // Bidirectional synchronized scroll handler for dual panels
    const handlePaneScroll = useCallback(
      (side: ScrollPaneSide) => {
        const sourceEl = side === 'left' ? leftScrollRef.current : rightScrollRef.current;
        const targetEl = side === 'left' ? rightScrollRef.current : leftScrollRef.current;
        if (!sourceEl) return;

        const nextTop = sourceEl.scrollTop;
        if (side === 'left') setLeftScrollTop(nextTop);
        else setRightScrollTop(nextTop);

        if (!syncScroll || !targetEl) return;
        if (!syncGuardRef.current.shouldPropagate(side)) return;

        const sourceMax = sourceEl.scrollHeight - sourceEl.clientHeight;
        const targetMax = targetEl.scrollHeight - targetEl.clientHeight;
        const syncedTop = computeSyncedScrollTop(nextTop, sourceMax, targetMax);

        if (Math.abs(targetEl.scrollTop - syncedTop) > 0.5) {
          targetEl.scrollTop = syncedTop;
          if (side === 'left') setRightScrollTop(syncedTop);
          else setLeftScrollTop(syncedTop);
        }

        if (releaseTimerRef.current !== null) window.clearTimeout(releaseTimerRef.current);
        releaseTimerRef.current = window.setTimeout(() => {
          syncGuardRef.current.release();
        }, 40);
      },
      [syncScroll],
    );

    const applyInstantScrollTop = useCallback(
      (targetTop: number) => {
        if (isDualPane) {
          const leftEl = leftScrollRef.current;
          const rightEl = rightScrollRef.current;
          syncGuardRef.current.shouldPropagate('left');
          if (leftEl) leftEl.scrollTop = targetTop;
          if (rightEl) rightEl.scrollTop = targetTop;
          setLeftScrollTop(targetTop);
          setRightScrollTop(targetTop);
          if (releaseTimerRef.current !== null) window.clearTimeout(releaseTimerRef.current);
          releaseTimerRef.current = window.setTimeout(() => {
            syncGuardRef.current.release();
          }, 50);
        } else {
          const el = singleScrollRef.current;
          if (el) el.scrollTop = targetTop;
          setSingleScrollTop(targetTop);
        }
      },
      [isDualPane],
    );

    // Keep newly-anchored row pinned in place during initial post-jump height measurements
    useLayoutEffect(() => {
      const pinned = pinnedAnchorRef.current;
      if (!pinned) return;
      if (performance.now() > pinned.expiresAt) {
        pinnedAnchorRef.current = null;
        return;
      }
      const idx = resolveAnchorRowInList(rows, pinned.rowId);
      if (idx < 0 || rows[idx]?.id !== pinned.rowId) return;

      const desiredTop = Math.max(0, offsets[idx] - pinned.alignTopOffset);
      const currentTop = isDualPane
        ? (leftScrollRef.current?.scrollTop ?? 0)
        : (singleScrollRef.current?.scrollTop ?? 0);

      if (Math.abs(currentTop - desiredTop) > 1) {
        applyInstantScrollTop(desiredTop);
      }
    }, [offsets, rows, isDualPane, applyInstantScrollTop]);

    useImperativeHandle(
      ref,
      () => ({
        scrollToFilteredIndex(index: number, scrollOptions?: ScrollToIndexOptions) {
          if (index < 0 || index >= rows.length) return;
          const alignTopOffset = scrollOptions?.alignTopOffset ?? 72;
          const behavior = scrollOptions?.behavior ?? 'smooth';
          const targetTop = Math.max(0, offsets[index] - alignTopOffset);

          if (scrollOptions?.pinRowId !== undefined) {
            pinnedAnchorRef.current = {
              rowId: scrollOptions.pinRowId,
              alignTopOffset,
              expiresAt: performance.now() + 350,
            };
          } else {
            pinnedAnchorRef.current = null;
          }

          if (behavior === 'instant' || behavior === 'auto') {
            applyInstantScrollTop(targetTop);
          } else if (isDualPane) {
            leftScrollRef.current?.scrollTo({ top: targetTop, behavior });
            rightScrollRef.current?.scrollTo({ top: targetTop, behavior });
          } else {
            singleScrollRef.current?.scrollTo({ top: targetTop, behavior });
          }
        },
        captureVisibleAnchor(preferredRowId?: number | null): ViewportScrollAnchor | null {
          if (rows.length === 0) return null;
          const currentTop = isDualPane
            ? (leftScrollRef.current?.scrollTop ?? leftScrollTop)
            : (singleScrollRef.current?.scrollTop ?? singleScrollTop);
          const maxOffset = Math.max(72, viewportHeight - 120);

          if (preferredRowId != null) {
            const prefIdx = resolveAnchorRowInList(rows, preferredRowId);
            if (prefIdx >= 0 && rows[prefIdx].id === preferredRowId) {
              const rowTop = offsets[prefIdx];
              const rowBottom = offsets[prefIdx + 1];
              const isInViewport =
                rowBottom > currentTop + 8 && rowTop < currentTop + viewportHeight - 8;
              if (isInViewport) {
                return {
                  rowId: preferredRowId,
                  changeIndex: rows[prefIdx].changeIndex,
                  alignTopOffset: Math.min(Math.max(rowTop - currentTop, 24), maxOffset),
                };
              }
            }
          }

          const anchorIdx = findAnchorRowIndex(offsets, rows.length, currentTop, 48);
          if (anchorIdx < 0) return null;
          const row = rows[anchorIdx];
          return {
            rowId: row.id,
            changeIndex: row.changeIndex,
            alignTopOffset: Math.min(Math.max(offsets[anchorIdx] - currentTop, 24), 96),
          };
        },
      }),
      [
        offsets,
        rows,
        isDualPane,
        leftScrollTop,
        singleScrollTop,
        viewportHeight,
        applyInstantScrollTop,
      ],
    );

    const singleSlice = useMemo(
      () => computeVisibleSlice(offsets, rows.length, singleScrollTop, viewportHeight),
      [offsets, rows.length, singleScrollTop, viewportHeight],
    );
    const leftSlice = useMemo(
      () => computeVisibleSlice(offsets, rows.length, leftScrollTop, viewportHeight),
      [offsets, rows.length, leftScrollTop, viewportHeight],
    );
    const rightSlice = useMemo(
      () => computeVisibleSlice(offsets, rows.length, rightScrollTop, viewportHeight),
      [offsets, rows.length, rightScrollTop, viewportHeight],
    );

    if (rows.length === 0) {
      const showIdenticalEmptyState = hasNoChanges && !searchQuery.trim();
      if (showIdenticalEmptyState) {
        return (
          <div
            role="status"
            data-testid="no-changes-empty-state"
            className="flex flex-1 flex-col items-center justify-center bg-slate-50/50 p-10 text-center"
          >
            <div className="flex h-11 w-11 items-center justify-center rounded-full border border-emerald-200 bg-emerald-50 text-emerald-700">
              <CheckCircle2 className="h-5 w-5" aria-hidden="true" />
            </div>
            <p className="mt-3 font-display text-base font-semibold text-slate-900">
              Tidak ada perubahan yang terdeteksi
            </p>
            <p className="mt-1.5 max-w-md text-sm text-slate-600">
              {compareMode === 'text'
                ? 'Isi teks kedua dokumen identik. Mode Teks Saja tidak memeriksa perubahan gaya/format atau gambar.'
                : 'Kedua dokumen memiliki isi teks, gaya/format, dan gambar yang identik (100% sama).'}
            </p>
            <div className="mt-4 flex flex-wrap items-center justify-center gap-2">
              {compareMode === 'text' && onEnableFullMode && (
                <button
                  type="button"
                  onClick={onEnableFullMode}
                  className="rounded-md bg-slate-900 px-4 py-2 text-xs font-medium text-white transition-colors hover:bg-slate-800"
                >
                  Periksa Gaya &amp; Gambar
                </button>
              )}
              {totalDocRows > 0 && (
                <button
                  type="button"
                  onClick={onResetFilters}
                  className="rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-800 transition-colors hover:bg-slate-50"
                >
                  Lihat Semua Bagian Dokumen
                </button>
              )}
            </div>
          </div>
        );
      }

      return (
        <div className="flex flex-1 flex-col items-center justify-center bg-slate-50/50 p-10 text-center">
          <p className="font-display text-base font-semibold text-slate-900">
            Tidak ada bagian yang cocok dengan filter saat ini
          </p>
          <p className="mt-1.5 max-w-md text-sm text-slate-600">
            Coba ubah kata kunci pencarian atau pilih kategori filter lainnya untuk melihat isi
            dokumen.
          </p>
          <button
            type="button"
            onClick={onResetFilters}
            className="mt-4 rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-800 transition-colors hover:bg-slate-50"
          >
            Atur Ulang Filter
          </button>
        </div>
      );
    }

    if (isDualPane) {
      const leftVisible = rows.slice(leftSlice.startIdx, leftSlice.endIdx);
      const rightVisible = rows.slice(rightSlice.startIdx, rightSlice.endIdx);

      return (
        <div
          data-testid="diff-scroll-container"
          className="relative grid min-h-0 flex-1 grid-cols-2 divide-x divide-slate-200 bg-white"
        >
          {/* Left Panel: Original Document (A) */}
          <div className="flex min-h-0 min-w-0 flex-col">
            <div className="flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-4 py-2 text-xs font-medium text-slate-600">
              <span className="truncate font-semibold text-slate-800" title={docAName}>
                Asli (A): {docAName}
              </span>
              <span className="text-[11px] text-rose-700 whitespace-nowrap shrink-0">
                − Penghapusan
              </span>
            </div>
            <div
              ref={leftScrollRef}
              data-testid="pane-scroll-left"
              aria-label="Panel gulir Dokumen Asli (A)"
              onScroll={() => handlePaneScroll('left')}
              onWheel={clearPinnedAnchor}
              onTouchStart={clearPinnedAnchor}
              onPointerDown={clearPinnedAnchor}
              className={`diff-scroll relative min-h-0 flex-1 overflow-y-auto transition-opacity duration-100 ${
                isInitialMeasureReady ? 'opacity-100' : 'pointer-events-none opacity-0'
              }`}
            >
              <div style={{ height: `${totalHeight}px` }} className="relative w-full">
                {leftVisible.map((row, localIdx) => {
                  const absoluteIdx = leftSlice.startIdx + localIdx;
                  return (
                    <SplitPaneRow
                      key={row.id}
                      side="left"
                      row={row}
                      compareMode={compareMode}
                      measureKey={layoutScope}
                      top={offsets[absoluteIdx]}
                      alignedHeight={rowHeights[absoluteIdx]}
                      isActive={activeRowId === row.id}
                      isActiveSearchMatch={activeSearchRowId === row.id}
                      searchQuery={searchQuery}
                      onMeasureNaturalHeight={handleSplitNaturalHeight}
                      onSelect={onSelectRow}
                    />
                  );
                })}
              </div>
            </div>
          </div>

          {/* Right Panel: Revised Document (B) */}
          <div className="flex min-h-0 min-w-0 flex-col">
            <div className="flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-4 py-2 text-xs font-medium text-slate-600">
              <span className="truncate font-semibold text-slate-800" title={docBName}>
                Revisi (B): {docBName}
              </span>
              <span className="text-[11px] text-emerald-700 whitespace-nowrap shrink-0">
                + Penambahan
              </span>
            </div>
            <div
              ref={rightScrollRef}
              data-testid="pane-scroll-right"
              aria-label="Panel gulir Dokumen Revisi (B)"
              onScroll={() => handlePaneScroll('right')}
              onWheel={clearPinnedAnchor}
              onTouchStart={clearPinnedAnchor}
              onPointerDown={clearPinnedAnchor}
              className={`diff-scroll relative min-h-0 flex-1 overflow-y-auto transition-opacity duration-100 ${
                isInitialMeasureReady ? 'opacity-100' : 'pointer-events-none opacity-0'
              }`}
            >
              <div style={{ height: `${totalHeight}px` }} className="relative w-full">
                {rightVisible.map((row, localIdx) => {
                  const absoluteIdx = rightSlice.startIdx + localIdx;
                  return (
                    <SplitPaneRow
                      key={row.id}
                      side="right"
                      row={row}
                      compareMode={compareMode}
                      measureKey={layoutScope}
                      top={offsets[absoluteIdx]}
                      alignedHeight={rowHeights[absoluteIdx]}
                      isActive={activeRowId === row.id}
                      isActiveSearchMatch={activeSearchRowId === row.id}
                      searchQuery={searchQuery}
                      onMeasureNaturalHeight={handleSplitNaturalHeight}
                      onSelect={onSelectRow}
                    />
                  );
                })}
              </div>
            </div>
          </div>

          {!isInitialMeasureReady && (
            <div
              role="status"
              aria-live="polite"
              data-testid="diff-rows-loading-skeleton"
              className="pointer-events-none absolute inset-x-0 bottom-0 top-[33px] z-20 grid grid-cols-2 divide-x divide-slate-200 bg-white"
            >
              {[0, 1].map((col) => (
                <div key={col} className="space-y-3 p-4 animate-pulse">
                  {Array.from({ length: 8 }).map((_, idx) => (
                    <div key={idx} className="flex items-start gap-3 border-b border-slate-100 pb-3">
                      <div className="h-3 w-7 shrink-0 rounded bg-slate-100" />
                      <div className="flex-1 space-y-2">
                        <div className="h-3 w-11/12 rounded bg-slate-200/80" />
                        <div className="h-3 w-3/4 rounded bg-slate-100" />
                      </div>
                    </div>
                  ))}
                </div>
              ))}
            </div>
          )}
        </div>
      );
    }

    const visibleSlice = rows.slice(singleSlice.startIdx, singleSlice.endIdx);

    return (
      <div className="flex min-h-0 flex-1 flex-col bg-white">
        {viewMode === 'split' ? (
          <div className="grid grid-cols-1 border-b border-slate-200 bg-slate-50 text-xs font-medium text-slate-600">
            <div className="flex items-center justify-between gap-2 border-b border-slate-200/70 px-4 py-2">
              <span className="truncate font-semibold text-slate-800" title={docAName}>
                Asli (A): {docAName}
              </span>
              <span className="text-[11px] text-rose-700 whitespace-nowrap shrink-0">
                − Penghapusan
              </span>
            </div>
            <div className="flex items-center justify-between gap-2 px-4 py-2">
              <span className="truncate font-semibold text-slate-800" title={docBName}>
                Revisi (B): {docBName}
              </span>
              <span className="text-[11px] text-emerald-700 whitespace-nowrap shrink-0">
                + Penambahan
              </span>
            </div>
          </div>
        ) : (
          <div className="flex items-center justify-between gap-4 border-b border-slate-200 bg-slate-50 px-4 py-2 text-xs text-slate-600 sm:px-5">
            <span className="truncate font-medium text-slate-800">
              Tampilan Terpadu: {docAName} → {docBName}
            </span>
            <span className="hidden sm:inline text-[11px] text-slate-500 whitespace-nowrap shrink-0">
              Kolom kiri: No. Asli / No. Revisi
            </span>
          </div>
        )}

        <div className="relative flex min-h-0 flex-1 flex-col overflow-hidden">
          <div
            ref={singleScrollRef}
            data-testid="diff-scroll-container"
            onScroll={(e) => setSingleScrollTop(e.currentTarget.scrollTop)}
            onWheel={clearPinnedAnchor}
            onTouchStart={clearPinnedAnchor}
            onPointerDown={clearPinnedAnchor}
            className={`diff-scroll relative min-h-0 flex-1 overflow-y-auto transition-opacity duration-100 ${
              isInitialMeasureReady ? 'opacity-100' : 'pointer-events-none opacity-0'
            }`}
          >
            <div style={{ height: `${totalHeight}px` }} className="relative w-full">
              {visibleSlice.map((row, localIdx) => {
                const absoluteIdx = singleSlice.startIdx + localIdx;
                return (
                  <SingleStreamRow
                    key={row.id}
                    row={row}
                    top={offsets[absoluteIdx]}
                    viewMode={viewMode}
                    compareMode={compareMode}
                    measureKey={layoutScope}
                    isActive={activeRowId === row.id}
                    isActiveSearchMatch={activeSearchRowId === row.id}
                    searchQuery={searchQuery}
                    onHeight={handleSingleRowHeight}
                    onSelect={onSelectRow}
                  />
                );
              })}
            </div>
          </div>

          {!isInitialMeasureReady && (
            <div
              role="status"
              aria-live="polite"
              data-testid="diff-rows-loading-skeleton"
              className="pointer-events-none absolute inset-0 z-20 space-y-3 bg-white p-4 sm:px-5 animate-pulse"
            >
              {Array.from({ length: 8 }).map((_, idx) => (
                <div key={idx} className="flex items-start gap-3 border-b border-slate-100 pb-3">
                  <div className="h-3 w-12 shrink-0 rounded bg-slate-100" />
                  <div className="flex-1 space-y-2">
                    <div className="h-3 w-11/12 rounded bg-slate-200/80" />
                    <div className="h-3 w-2/3 rounded bg-slate-100" />
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    );
  },
);

VirtualizedDiffViewport.displayName = 'VirtualizedDiffViewport';
