import React, {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  useTransition,
} from 'react';
import {
  AlertCircle,
  ArrowLeftRight,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Filter,
  Link2,
  PanelLeftOpen,
  Search,
  Unlink2,
  X,
} from 'lucide-react';
import type {
  DiffOptions,
  DiffResult,
  DiffRow,
  FilterType,
  ParsedDocument,
  ViewMode,
} from '../types/diff';
import { resolveAnchorRowInList } from '../utils/scrollSync';
import { findSearchMatches, stepSearchMatchIndex } from '../utils/searchHelpers';
import { ChangeSidebar } from './ChangeSidebar';
import { DocxPrintDiffViewport, type DocxPrintHandle } from './DocxPrintDiffViewport';
import { PdfVisualDiffViewport } from './PdfVisualDiffViewport';
import {
  VirtualizedDiffViewport,
  type ViewportScrollAnchor,
  type VirtualizedDiffHandle,
} from './VirtualizedDiffViewport';

interface ComparisonWorkspaceProps {
  docA: ParsedDocument;
  docB: ParsedDocument;
  diff: DiffResult;
  options: DiffOptions;
  recalculating: boolean;
  errorMessage?: string | null;
  onDismissError?: () => void;
  mobileSidebarOpen: boolean;
  onCloseMobileSidebar: () => void;
  onChangeOptions: (next: DiffOptions) => void;
  onSwapDocs: () => void;
}

const FILTER_OPTIONS: Array<{ id: FilterType; label: string }> = [
  { id: 'all', label: 'Semua' },
  { id: 'changes', label: 'Perubahan' },
  { id: 'insert', label: 'Tambah' },
  { id: 'delete', label: 'Hapus' },
  { id: 'modify', label: 'Ubah' },
];

export const ComparisonWorkspace: React.FC<ComparisonWorkspaceProps> = ({
  docA,
  docB,
  diff,
  options,
  recalculating,
  errorMessage = null,
  onDismissError,
  mobileSidebarOpen,
  onCloseMobileSidebar,
  onChangeOptions,
  onSwapDocs,
}) => {
  const isPdfVsPdf = Boolean(
    docA.format === 'pdf' && docB.format === 'pdf' && docA.rawPdfBytes && docB.rawPdfBytes,
  );
  const [viewMode, setViewMode] = useState<ViewMode>(() => (isPdfVsPdf ? 'visual' : 'split'));
  const effectiveViewMode: ViewMode = viewMode;
  const [syncScroll, setSyncScroll] = useState(true);
  const [desktopSidebarCollapsed, setDesktopSidebarCollapsed] = useState(false);
  const [filter, setFilter] = useState<FilterType>('changes');
  const [searchQuery, setSearchQuery] = useState('');
  const [searchOnlyMatches, setSearchOnlyMatches] = useState(false);
  const [searchCursor, setSearchCursor] = useState<{ query: string; index: number }>({
    query: '',
    index: 0,
  });
  const [changeCursor, setChangeCursor] = useState<{ diff: DiffResult; index: number }>({
    diff,
    index: 0,
  });
  const [isViewTransitionPending, startViewTransition] = useTransition();

  const viewportRef = useRef<VirtualizedDiffHandle>(null);
  const printViewportRef = useRef<DocxPrintHandle>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);
  const pendingAnchorRef = useRef<
    (ViewportScrollAnchor & { targetFilter: FilterType; targetViewMode: ViewMode }) | null
  >(null);
  const suppressNextSearchAutoScrollRef = useRef(false);

  const activeChangeIndex =
    diff.changeRowIndices.length === 0
      ? -1
      : changeCursor.diff === diff
        ? Math.min(Math.max(changeCursor.index, 0), diff.changeRowIndices.length - 1)
        : 0;

  // Step 1: Apply structural change-type filter
  const typeFilteredRows = useMemo(() => {
    if (filter === 'all') return diff.rows;
    return diff.rows.filter((row) => {
      if (filter === 'changes') return row.type !== 'equal';
      return row.type === filter;
    });
  }, [diff.rows, filter]);

  // Step 2: Optionally narrow visible rows to search hits when user toggles "Hanya hasil cocok"
  const trimmedQuery = searchQuery.trim();
  const visibleRows = useMemo(() => {
    if (!trimmedQuery || !searchOnlyMatches) return typeFilteredRows;
    const lower = trimmedQuery.toLowerCase();
    return typeFilteredRows.filter((row) => {
      const hayA = row.oldBlock?.text.toLowerCase() ?? '';
      const hayB = row.newBlock?.text.toLowerCase() ?? '';
      return hayA.includes(lower) || hayB.includes(lower);
    });
  }, [typeFilteredRows, trimmedQuery, searchOnlyMatches]);

  // Step 3: Compute search match indices inside visibleRows for instant jump-to-match
  const searchMatches = useMemo(
    () => findSearchMatches(visibleRows, trimmedQuery),
    [visibleRows, trimmedQuery],
  );

  const activeSearchMatchIdx =
    !trimmedQuery || searchMatches.matchingRowIndices.length === 0
      ? -1
      : searchCursor.query === trimmedQuery
        ? Math.min(Math.max(searchCursor.index, 0), searchMatches.matchingRowIndices.length - 1)
        : 0;

  // Restore scroll position to the exact section the user was viewing after filter/view switch
  useLayoutEffect(() => {
    const anchor = pendingAnchorRef.current;
    if (!anchor || anchor.targetFilter !== filter || anchor.targetViewMode !== viewMode) return;
    pendingAnchorRef.current = null;

    const targetIdx = resolveAnchorRowInList(visibleRows, anchor.rowId);
    if (targetIdx !== -1) {
      viewportRef.current?.scrollToFilteredIndex(targetIdx, {
        behavior: 'instant',
        alignTopOffset: anchor.alignTopOffset,
        pinRowId: visibleRows[targetIdx].id,
      });
    }
  }, [visibleRows, filter, viewMode]);

  // Auto-scroll DOM to first match whenever query or match set updates (unless preserving anchor)
  useEffect(() => {
    if (suppressNextSearchAutoScrollRef.current) {
      suppressNextSearchAutoScrollRef.current = false;
      return;
    }
    if (!trimmedQuery || searchMatches.matchingRowIndices.length === 0) return;
    viewportRef.current?.scrollToFilteredIndex(searchMatches.matchingRowIndices[0]);
  }, [trimmedQuery, searchMatches.matchingRowIndices]);

  const jumpToSearchMatch = useCallback(
    (delta: number) => {
      const total = searchMatches.matchingRowIndices.length;
      if (total === 0) return;
      const next = stepSearchMatchIndex(activeSearchMatchIdx, delta, total);
      setSearchCursor({ query: trimmedQuery, index: next });
      const targetRowIdx = searchMatches.matchingRowIndices[next];
      if (targetRowIdx !== undefined) {
        viewportRef.current?.scrollToFilteredIndex(targetRowIdx);
      }
    },
    [activeSearchMatchIdx, searchMatches.matchingRowIndices, trimmedQuery],
  );

  const activeSearchRowId = useMemo(() => {
    if (
      activeSearchMatchIdx < 0 ||
      activeSearchMatchIdx >= searchMatches.matchingRowIndices.length
    ) {
      return null;
    }
    const rowIdx = searchMatches.matchingRowIndices[activeSearchMatchIdx];
    return visibleRows[rowIdx]?.id ?? null;
  }, [activeSearchMatchIdx, searchMatches.matchingRowIndices, visibleRows]);

  const activeRowId = useMemo(() => {
    if (activeChangeIndex < 0 || activeChangeIndex >= diff.changeRowIndices.length) return null;
    const rawRowIdx = diff.changeRowIndices[activeChangeIndex];
    return diff.rows[rawRowIdx]?.id ?? null;
  }, [activeChangeIndex, diff]);

  const captureAnchorBeforeTransition = useCallback(
    (targetFilter: FilterType, targetViewMode: ViewMode) => {
      const anchor = viewportRef.current?.captureVisibleAnchor(activeRowId) ?? null;
      if (!anchor) return;
      pendingAnchorRef.current = { ...anchor, targetFilter, targetViewMode };
      if (anchor.changeIndex >= 0) {
        setChangeCursor({ diff, index: anchor.changeIndex });
      }
      if (trimmedQuery) {
        suppressNextSearchAutoScrollRef.current = true;
      }
    },
    [activeRowId, diff, trimmedQuery],
  );

  const handleFilterChange = useCallback(
    (nextFilter: FilterType) => {
      if (nextFilter === filter) return;
      captureAnchorBeforeTransition(nextFilter, effectiveViewMode);
      startViewTransition(() => {
        setFilter(nextFilter);
      });
    },
    [filter, effectiveViewMode, captureAnchorBeforeTransition],
  );

  const handleViewModeChange = useCallback(
    (nextMode: ViewMode) => {
      if (nextMode === effectiveViewMode) return;
      if (effectiveViewMode !== 'visual' && nextMode !== 'visual') {
        captureAnchorBeforeTransition(filter, nextMode);
      }
      startViewTransition(() => {
        setViewMode(nextMode);
      });
    },
    [filter, effectiveViewMode, captureAnchorBeforeTransition],
  );

  const jumpToChange = useCallback(
    (nextChangeIdx: number) => {
      const total = diff.changeRowIndices.length;
      if (total === 0) return;
      const wrapped = ((nextChangeIdx % total) + total) % total;
      setChangeCursor({ diff, index: wrapped });

      const rawRowIdx = diff.changeRowIndices[wrapped];
      const targetRow = diff.rows[rawRowIdx];
      if (!targetRow) return;

      // In DOCX Print Layout, jump directly to the target change on its physical print sheet
      if (effectiveViewMode === 'visual') {
        if (!isPdfVsPdf) {
          printViewportRef.current?.scrollToRow(targetRow.id);
          return;
        }
        // For PDF vs PDF pixel view, switch to structured text diff view when clicking a text change item
        pendingAnchorRef.current = {
          rowId: targetRow.id,
          changeIndex: wrapped,
          alignTopOffset: 72,
          targetFilter: filter,
          targetViewMode: 'split',
        };
        setViewMode('split');
        return;
      }

      const posInVisible = visibleRows.findIndex((r) => r.id === targetRow.id);
      if (posInVisible !== -1) {
        viewportRef.current?.scrollToFilteredIndex(posInVisible);
      } else {
        pendingAnchorRef.current = {
          rowId: targetRow.id,
          changeIndex: wrapped,
          alignTopOffset: 72,
          targetFilter: 'all',
          targetViewMode: effectiveViewMode,
        };
        if (trimmedQuery) {
          suppressNextSearchAutoScrollRef.current = true;
        }
        setFilter('all');
        setSearchOnlyMatches(false);
      }
    },
    [diff, visibleRows, trimmedQuery, effectiveViewMode, filter, isPdfVsPdf],
  );

  // Keyboard shortcuts: Ctrl/Cmd+F focuses search bar; Alt+Down / Alt+Up steps changes
  useEffect(() => {
    const handleKey = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        searchInputRef.current?.focus();
        searchInputRef.current?.select();
      } else if (e.altKey && e.key === 'ArrowDown') {
        e.preventDefault();
        jumpToChange(activeChangeIndex + 1);
      } else if (e.altKey && e.key === 'ArrowUp') {
        e.preventDefault();
        jumpToChange(activeChangeIndex - 1);
      }
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [activeChangeIndex, jumpToChange]);

  const handleRowSelect = useCallback(
    (row: DiffRow) => {
      if (row.changeIndex >= 0) {
        setChangeCursor({ diff, index: row.changeIndex });
      }
    },
    [diff],
  );

  const clearSearch = useCallback(() => {
    setSearchQuery('');
    setSearchOnlyMatches(false);
    setSearchCursor({ query: '', index: 0 });
  }, []);

  const handleResetFilters = useCallback(() => {
    if (filter !== 'all' || searchOnlyMatches) {
      captureAnchorBeforeTransition('all', viewMode);
    }
    setFilter('all');
    clearSearch();
  }, [filter, viewMode, searchOnlyMatches, captureAnchorBeforeTransition, clearSearch]);

  const totalChanges = diff.changeRowIndices.length;
  const totalMatchRows = searchMatches.matchingRowIndices.length;

  return (
    <div className="flex h-[calc(100vh-3.5rem)] min-h-[540px] w-full overflow-hidden bg-slate-50">
      <ChangeSidebar
        diff={diff}
        activeChangeIndex={activeChangeIndex}
        options={options}
        onChangeOptions={onChangeOptions}
        onSelectChange={jumpToChange}
        desktopCollapsed={desktopSidebarCollapsed}
        onToggleDesktopCollapse={() => setDesktopSidebarCollapsed((v) => !v)}
        mobileOpen={mobileSidebarOpen}
        onCloseMobile={onCloseMobileSidebar}
      />

      <main className="@container flex min-w-0 flex-1 flex-col overflow-hidden">
        {/* Workspace Control Toolbar — single-row container-query adaptive bar aligned with sidebar header (44px) */}
        <div
          data-testid="workspace-toolbar"
          className="flex h-11 shrink-0 items-center justify-between gap-2 border-b border-slate-200 bg-white px-3 @min-[720px]:px-4"
        >
          {/* Left group: Contextual Sidebar Restore + View Mode + Filter Control */}
          <div className="flex shrink-0 items-center gap-2">
            {/* Desktop Sidebar Restore (only visible when sidebar is collapsed — eliminates duplicate collapse icon) */}
            {desktopSidebarCollapsed && (
              <>
                <button
                  type="button"
                  data-testid="toolbar-expand-sidebar"
                  onClick={() => setDesktopSidebarCollapsed(false)}
                  aria-expanded={false}
                  aria-label="Tampilkan panel ringkasan"
                  title="Tampilkan panel ringkasan & statistik"
                  className="hidden lg:inline-flex h-8 items-center justify-center gap-1.5 rounded-md border border-slate-200 bg-white px-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 hover:text-slate-900 focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-slate-900 whitespace-nowrap shrink-0"
                >
                  <PanelLeftOpen className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                  <span className="hidden @min-[920px]:inline">Ringkasan</span>
                </button>
                <span aria-hidden="true" className="hidden lg:block h-4 w-px bg-slate-200 shrink-0" />
              </>
            )}

            {/* View Mode Toggle */}
            <div
              role="group"
              aria-label="Mode tampilan perbandingan"
              className="inline-flex h-8 items-center rounded-md bg-slate-100 p-0.5 shrink-0"
            >
              <button
                type="button"
                onClick={() => handleViewModeChange('visual')}
                aria-pressed={effectiveViewMode === 'visual'}
                className={`inline-flex h-7 items-center rounded-sm px-2.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                  effectiveViewMode === 'visual'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {isPdfVsPdf ? 'Halaman PDF' : 'Tampilan Cetak'}
              </button>
              <button
                type="button"
                onClick={() => handleViewModeChange('split')}
                aria-pressed={effectiveViewMode === 'split'}
                className={`inline-flex h-7 items-center rounded-sm px-2.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                  effectiveViewMode === 'split'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Berdampingan
              </button>
              <button
                type="button"
                onClick={() => handleViewModeChange('unified')}
                aria-pressed={effectiveViewMode === 'unified'}
                className={`inline-flex h-7 items-center rounded-sm px-2.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                  effectiveViewMode === 'unified'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Terpadu
              </button>
            </div>

            {/* Filter Control (Segmented bar on wide containers; compact select dropdown when narrow) */}
            {effectiveViewMode !== 'visual' && (
              <>
                <div
                  role="group"
                  aria-label="Filter jenis perubahan"
                  className="hidden @min-[980px]:inline-flex h-8 items-center rounded-md bg-slate-100 p-0.5 shrink-0"
                >
                  {FILTER_OPTIONS.map((opt) => (
                    <button
                      key={opt.id}
                      type="button"
                      onClick={() => handleFilterChange(opt.id)}
                      aria-pressed={filter === opt.id}
                      className={`inline-flex h-7 items-center rounded-sm px-2.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                        filter === opt.id
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      {opt.label}
                    </button>
                  ))}
                </div>

                <div className="relative inline-flex @min-[980px]:hidden h-8 items-center shrink-0">
                  <Filter
                    className="pointer-events-none absolute left-2 h-3.5 w-3.5 text-slate-500"
                    aria-hidden="true"
                  />
                  <select
                    aria-label="Filter jenis perubahan"
                    value={filter}
                    onChange={(e) => handleFilterChange(e.target.value as FilterType)}
                    className="h-8 appearance-none rounded-md border border-slate-200 bg-slate-50 pl-7 pr-6 text-xs font-medium text-slate-800 transition-colors hover:bg-white focus:border-slate-900 focus:bg-white focus:outline-none"
                  >
                    {FILTER_OPTIONS.map((opt) => (
                      <option key={opt.id} value={opt.id}>
                        {opt.label}
                      </option>
                    ))}
                  </select>
                  <ChevronDown
                    className="pointer-events-none absolute right-1.5 h-3.5 w-3.5 text-slate-500"
                    aria-hidden="true"
                  />
                </div>
              </>
            )}
          </div>

          {/* Right group: Fluid Search + Compact/Adaptive Utility Actions + Change Stepper */}
          <div className="flex min-w-0 flex-1 items-center justify-end gap-1.5 @min-[960px]:gap-2">
            {/* Fluid Search Bar with inline match counter & prev/next controls */}
            {effectiveViewMode !== 'visual' && (
              <div
                className={`flex h-8 min-w-[96px] flex-1 items-center rounded-md border border-slate-200 bg-slate-50 transition-colors focus-within:border-slate-900 focus-within:bg-white ${
                  trimmedQuery ? 'max-w-[300px]' : 'max-w-[232px]'
                }`}
              >
                <Search
                  className="pointer-events-none ml-2 h-3.5 w-3.5 shrink-0 text-slate-400"
                  aria-hidden="true"
                />
                <input
                  ref={searchInputRef}
                  type="text"
                  role="searchbox"
                  aria-label="Cari teks dalam dokumen"
                  placeholder="Cari teks... (Ctrl+F)"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      jumpToSearchMatch(e.shiftKey ? -1 : 1);
                    } else if (e.key === 'Escape') {
                      e.preventDefault();
                      clearSearch();
                    }
                  }}
                  className="h-full min-w-0 flex-1 bg-transparent px-1.5 text-xs text-slate-900 placeholder:text-slate-400 focus:outline-none"
                />

                {trimmedQuery && (
                  <div className="flex h-full shrink-0 items-center border-l border-slate-200 pl-1 pr-0.5">
                    <span
                      data-testid="search-match-counter"
                      className={`px-1 font-mono text-[11px] tabular-nums whitespace-nowrap ${
                        totalMatchRows === 0 ? 'text-rose-600' : 'text-slate-600'
                      }`}
                    >
                      {totalMatchRows > 0
                        ? `${activeSearchMatchIdx + 1}/${totalMatchRows}`
                        : '0/0'}
                    </span>
                    <button
                      type="button"
                      onClick={() => jumpToSearchMatch(-1)}
                      disabled={totalMatchRows === 0}
                      aria-label="Hasil pencarian sebelumnya"
                      title="Hasil sebelumnya (Shift+Enter)"
                      className="flex h-6 w-6 items-center justify-center rounded text-slate-600 transition-colors hover:bg-slate-100 hover:text-slate-900 disabled:opacity-35"
                    >
                      <ChevronUp className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                    <button
                      type="button"
                      onClick={() => jumpToSearchMatch(1)}
                      disabled={totalMatchRows === 0}
                      aria-label="Hasil pencarian berikutnya"
                      title="Hasil berikutnya (Enter)"
                      className="flex h-6 w-6 items-center justify-center rounded text-slate-600 transition-colors hover:bg-slate-100 hover:text-slate-900 disabled:opacity-35"
                    >
                      <ChevronDown className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                    <button
                      type="button"
                      onClick={clearSearch}
                      aria-label="Bersihkan pencarian"
                      title="Bersihkan pencarian (Esc)"
                      className="flex h-6 w-6 items-center justify-center rounded text-slate-400 transition-colors hover:bg-slate-100 hover:text-slate-700"
                    >
                      <X className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                  </div>
                )}
              </div>
            )}

            {/* Sync Scroll Toggle (icon-only below 1080px container, icon+label at >= 1080px) */}
            {effectiveViewMode === 'split' && (
              <button
                type="button"
                onClick={() => setSyncScroll((v) => !v)}
                aria-pressed={syncScroll}
                aria-label="Sinkronisasi gulir panel kiri dan kanan"
                title={
                  syncScroll
                    ? 'Gulir sinkron aktif — klik untuk menggulir panel secara terpisah'
                    : 'Gulir sinkron nonaktif — klik untuk menyinkronkan kedua panel'
                }
                className={`hidden md:inline-flex h-8 items-center justify-center gap-1.5 rounded-md border px-2 @min-[1080px]:px-2.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-slate-900 ${
                  syncScroll
                    ? 'border-slate-900 bg-slate-900 text-white hover:bg-slate-800'
                    : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50 hover:text-slate-900'
                }`}
              >
                {syncScroll ? (
                  <Link2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                ) : (
                  <Unlink2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                )}
                <span className="hidden @min-[1080px]:inline">Sinkron</span>
              </button>
            )}

            {/* Swap A/B (full label in spacious visual mode; icon-only below 1160px in text/split modes) */}
            <button
              type="button"
              onClick={onSwapDocs}
              disabled={recalculating}
              aria-label="Tukar Dokumen A dan B"
              title="Tukar Dokumen A dan B"
              className={`inline-flex h-8 items-center justify-center gap-1.5 rounded-md border border-slate-200 bg-white px-2 ${
                effectiveViewMode === 'visual' ? '@min-[520px]:px-2.5' : '@min-[1160px]:px-2.5'
              } text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-50 whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-slate-900`}
            >
              <ArrowLeftRight className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              <span
                className={
                  effectiveViewMode === 'visual'
                    ? 'hidden @min-[520px]:inline'
                    : 'hidden @min-[1160px]:inline'
                }
              >
                Tukar A/B
              </span>
            </button>

            {/* Change Stepper (visible in text views AND DOCX Print Layout) */}
            {(effectiveViewMode !== 'visual' || !isPdfVsPdf) && (
              <div className="inline-flex h-8 shrink-0 items-center rounded-md border border-slate-200 bg-white">
                <button
                  type="button"
                  onClick={() => jumpToChange(activeChangeIndex - 1)}
                  disabled={totalChanges === 0}
                  aria-label="Perubahan sebelumnya"
                  title="Perubahan sebelumnya (Alt+Atas)"
                  className="flex h-full items-center px-1.5 @min-[960px]:px-2 text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-40"
                >
                  <ChevronUp className="h-3.5 w-3.5" aria-hidden="true" />
                </button>
                <span className="border-x border-slate-200 px-2 @min-[960px]:px-2.5 font-mono text-[11px] text-slate-700 tabular-nums whitespace-nowrap">
                  {totalChanges > 0 ? `${activeChangeIndex + 1} / ${totalChanges}` : '0 / 0'}
                </span>
                <button
                  type="button"
                  onClick={() => jumpToChange(activeChangeIndex + 1)}
                  disabled={totalChanges === 0}
                  aria-label="Perubahan berikutnya"
                  title="Perubahan berikutnya (Alt+Bawah)"
                  className="flex h-full items-center px-1.5 @min-[960px]:px-2 text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-40"
                >
                  <ChevronDown className="h-3.5 w-3.5" aria-hidden="true" />
                </button>
              </div>
            )}
          </div>
        </div>

        {/* Error Feedback Banner */}
        {errorMessage && (
          <div
            role="alert"
            className="flex items-center justify-between gap-3 border-b border-rose-200 bg-rose-50 px-4 py-2 text-xs text-rose-800"
          >
            <div className="flex min-w-0 items-center gap-2">
              <AlertCircle className="h-4 w-4 shrink-0 text-rose-700" aria-hidden="true" />
              <p className="min-w-0 break-words">{errorMessage}</p>
            </div>
            {onDismissError && (
              <button
                type="button"
                onClick={onDismissError}
                aria-label="Tutup pesan kesalahan"
                className="inline-flex h-6 w-6 shrink-0 items-center justify-center rounded text-rose-700 transition-colors hover:bg-rose-100 hover:text-rose-900"
              >
                <X className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            )}
          </div>
        )}

        {/* Explicit No-Changes Banner when documents are identical and rows are visible */}
        {diff.stats.totalChanges === 0 && visibleRows.length > 0 && !recalculating && (
          <div
            role="status"
            data-testid="no-changes-banner"
            className={`flex flex-wrap items-center justify-between gap-2 border-b px-4 py-2 text-xs ${
              options.mode === 'text'
                ? 'border-amber-200 bg-amber-50/90 text-amber-900'
                : 'border-emerald-200 bg-emerald-50/90 text-emerald-900'
            }`}
          >
            <div className="flex min-w-0 items-center gap-2">
              <CheckCircle2
                className={`h-4 w-4 shrink-0 ${
                  options.mode === 'text' ? 'text-amber-700' : 'text-emerald-700'
                }`}
                aria-hidden="true"
              />
              <p className="min-w-0">
                <strong>Tidak ada perubahan yang terdeteksi.</strong>{' '}
                {options.mode === 'text'
                  ? 'Isi teks kedua dokumen identik; mode Teks Saja mengabaikan perubahan gaya/format dan gambar.'
                  : 'Kedua dokumen identik (teks, gaya/format, dan gambar 100% sama).'}
              </p>
            </div>
            {options.mode === 'text' && (
              <button
                type="button"
                onClick={() => onChangeOptions({ ...options, mode: 'full' })}
                className="shrink-0 rounded-md border border-amber-300 bg-white px-2.5 py-1 text-xs font-medium text-amber-900 transition-colors hover:bg-amber-100 whitespace-nowrap"
              >
                Aktifkan Gaya &amp; Gambar
              </button>
            )}
          </div>
        )}

        {/* Filter / Search Status Strip */}
        {effectiveViewMode !== 'visual' && (filter !== 'all' || trimmedQuery !== '' || recalculating) && (
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-slate-50/80 px-4 py-1.5 text-xs text-slate-600">
            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 tabular-nums">
              {recalculating ? (
                <span>Menghitung ulang perbandingan...</span>
              ) : trimmedQuery ? (
                <span>
                  Ditemukan{' '}
                  <strong className="font-semibold text-slate-900">
                    {totalMatchRows.toLocaleString('id-ID')} bagian
                  </strong>{' '}
                  ({searchMatches.totalOccurrences.toLocaleString('id-ID')} kemunculan) untuk &ldquo;
                  {trimmedQuery}&rdquo;
                </span>
              ) : (
                <span>
                  Menampilkan {visibleRows.length.toLocaleString('id-ID')} dari{' '}
                  {diff.rows.length.toLocaleString('id-ID')} bagian
                </span>
              )}
            </div>

            <div className="flex items-center gap-3">
              {trimmedQuery && (
                <label className="inline-flex cursor-pointer items-center gap-1.5 text-xs text-slate-700">
                  <input
                    type="checkbox"
                    checked={searchOnlyMatches}
                    onChange={(e) => setSearchOnlyMatches(e.target.checked)}
                    className="h-3.5 w-3.5 rounded border-slate-300 text-slate-900 focus:ring-slate-900"
                  />
                  <span>Hanya hasil cocok</span>
                </label>
              )}
              {(filter !== 'all' || trimmedQuery !== '') && (
                <button
                  type="button"
                  onClick={handleResetFilters}
                  className="font-medium text-slate-700 underline-offset-2 hover:text-slate-900 hover:underline whitespace-nowrap"
                >
                  Reset
                </button>
              )}
            </div>
          </div>
        )}

        {/* Active Viewport: Rendered PDF Visual Diff, Word Print Layout (DOCX), OR Virtualized Diff */}
        <div className="relative flex min-h-0 flex-1 flex-col overflow-hidden">
          {effectiveViewMode === 'visual' && isPdfVsPdf && docA.rawPdfBytes && docB.rawPdfBytes ? (
            <PdfVisualDiffViewport
              pdfBytesA={docA.rawPdfBytes}
              pdfBytesB={docB.rawPdfBytes}
              docAName={docA.fileName}
              docBName={docB.fileName}
            />
          ) : effectiveViewMode === 'visual' ? (
            <DocxPrintDiffViewport
              ref={printViewportRef}
              docA={docA}
              docB={docB}
              diff={diff}
              compareMode={options.mode}
              activeRowId={activeRowId}
              onSelectRow={handleRowSelect}
            />
          ) : (
            <VirtualizedDiffViewport
              ref={viewportRef}
              rows={visibleRows}
              viewMode={effectiveViewMode === 'unified' ? 'unified' : 'split'}
              compareMode={options.mode}
              syncScroll={syncScroll}
              docAName={docA.fileName}
              docBName={docB.fileName}
              activeRowId={activeRowId}
              activeSearchRowId={activeSearchRowId}
              searchQuery={trimmedQuery}
              hasNoChanges={diff.stats.totalChanges === 0}
              totalDocRows={diff.rows.length}
              onEnableFullMode={
                options.mode === 'text'
                  ? () => onChangeOptions({ ...options, mode: 'full' })
                  : undefined
              }
              onSelectRow={handleRowSelect}
              onResetFilters={handleResetFilters}
            />
          )}

          {(recalculating || isViewTransitionPending) && (
            <div
              role="status"
              aria-live="polite"
              data-testid="workspace-loading-overlay"
              className="absolute inset-0 z-30 flex flex-col items-center justify-center bg-slate-50/88 backdrop-blur-[1px]"
            >
              <div className="flex items-center gap-3 rounded-lg border border-slate-200 bg-white px-4 py-3 shadow-sm">
                <span className="h-4 w-4 animate-spin rounded-full border-2 border-slate-300 border-t-slate-900" />
                <span className="text-xs font-medium text-slate-800">
                  {recalculating
                    ? 'Menghitung ulang perbandingan dokumen…'
                    : 'Menyiapkan tampilan perbandingan…'}
                </span>
              </div>
            </div>
          )}
        </div>
      </main>
    </div>
  );
};
