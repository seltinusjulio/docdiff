import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Eye,
  EyeOff,
  Layers,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type { PDFDocumentProxy } from 'pdfjs-dist/types/src/display/api';
import {
  computePagePixelDiff,
  type PageVisualDiffResult,
  type VisualDiffRegion,
} from '../utils/pdfVisualDiff';

type VisualLayoutMode = 'side-by-side' | 'overlay';

interface PdfVisualDiffViewportProps {
  pdfBytesA: Uint8Array;
  pdfBytesB: Uint8Array;
  docAName: string;
  docBName: string;
}

interface RenderedPageSnapshot {
  width: number;
  height: number;
  dataUrl: string;
  imageData: Uint8ClampedArray;
  analysisWidth: number;
  analysisHeight: number;
}

interface PageComparisonState {
  status: 'idle' | 'rendering' | 'ready' | 'error';
  pageA: RenderedPageSnapshot | null;
  pageB: RenderedPageSnapshot | null;
  diff: PageVisualDiffResult | null;
  overlayDataUrl: string | null;
  error?: string;
}

const ZOOM_STEPS = [0.75, 1, 1.25, 1.5] as const;
const ANALYSIS_SCALE = 1.0;

async function renderPdfPageSnapshot(
  pdfDoc: PDFDocumentProxy,
  pageNumber: number,
  displayScale: number,
): Promise<RenderedPageSnapshot> {
  const page = await pdfDoc.getPage(pageNumber);
  try {
    const dpr = typeof window !== 'undefined' ? Math.min(window.devicePixelRatio || 1, 2) : 1;
    const renderViewport = page.getViewport({ scale: displayScale * dpr });
    const cssViewport = page.getViewport({ scale: displayScale });

    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.floor(renderViewport.width));
    canvas.height = Math.max(1, Math.floor(renderViewport.height));
    const ctx = canvas.getContext('2d', { alpha: false });
    if (!ctx) {
      throw new Error('Konteks Canvas 2D tidak tersedia pada peramban ini.');
    }

    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    await page.render({
      canvas,
      canvasContext: ctx,
      viewport: renderViewport,
    }).promise;

    const dataUrl = canvas.toDataURL('image/png');

    // Render or downsample to fixed analysis resolution for fast, zoom-independent pixel diffing
    const analysisViewport = page.getViewport({ scale: ANALYSIS_SCALE });
    const analysisWidth = Math.max(1, Math.floor(analysisViewport.width));
    const analysisHeight = Math.max(1, Math.floor(analysisViewport.height));

    const analysisCanvas = document.createElement('canvas');
    analysisCanvas.width = analysisWidth;
    analysisCanvas.height = analysisHeight;
    const analysisCtx = analysisCanvas.getContext('2d', { willReadFrequently: true });
    if (!analysisCtx) {
      throw new Error('Gagal menyiapkan kanvas analisis halaman PDF.');
    }
    analysisCtx.fillStyle = '#FFFFFF';
    analysisCtx.fillRect(0, 0, analysisWidth, analysisHeight);
    analysisCtx.drawImage(canvas, 0, 0, analysisWidth, analysisHeight);
    const imageData = analysisCtx.getImageData(0, 0, analysisWidth, analysisHeight).data;

    return {
      width: Math.round(cssViewport.width),
      height: Math.round(cssViewport.height),
      dataUrl,
      imageData,
      analysisWidth,
      analysisHeight,
    };
  } finally {
    page.cleanup();
  }
}

function buildOverlayDataUrl(diff: PageVisualDiffResult): string | null {
  const canvas = document.createElement('canvas');
  canvas.width = diff.width;
  canvas.height = diff.height;
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;
  const img = new ImageData(new Uint8ClampedArray(diff.diffPixels), diff.width, diff.height);
  ctx.putImageData(img, 0, 0);
  return canvas.toDataURL('image/png');
}

function regionOverlayClasses(side: 'A' | 'B', region: VisualDiffRegion): string | null {
  if (region.kind === 'removed') {
    return side === 'A'
      ? 'border-rose-500/80 bg-rose-500/18'
      : 'border-rose-400/60 bg-rose-400/10 border-dashed';
  }
  if (region.kind === 'added') {
    return side === 'B'
      ? 'border-emerald-500/80 bg-emerald-500/18'
      : 'border-emerald-400/60 bg-emerald-400/10 border-dashed';
  }
  return side === 'A'
    ? 'border-rose-500/75 bg-amber-400/20'
    : 'border-emerald-500/75 bg-amber-400/20';
}

interface PdfPageComparisonCardProps {
  pageNumber: number;
  totalPages: number;
  pdfA: PDFDocumentProxy;
  pdfB: PDFDocumentProxy;
  docAName: string;
  docBName: string;
  zoom: number;
  layoutMode: VisualLayoutMode;
  showHighlights: boolean;
  onDiffMeasured: (pageNumber: number, hasDiff: boolean, regionCount: number) => void;
  registerNode: (pageNumber: number, el: HTMLDivElement | null) => void;
}

const PdfPageComparisonCard: React.FC<PdfPageComparisonCardProps> = ({
  pageNumber,
  totalPages,
  pdfA,
  pdfB,
  docAName,
  docBName,
  zoom,
  layoutMode,
  showHighlights,
  onDiffMeasured,
  registerNode,
}) => {
  const cardRef = useRef<HTMLDivElement | null>(null);
  const [inView, setInView] = useState(pageNumber <= 2);
  const [state, setState] = useState<PageComparisonState>({
    status: 'idle',
    pageA: null,
    pageB: null,
    diff: null,
    overlayDataUrl: null,
  });

  const hasA = pageNumber <= pdfA.numPages;
  const hasB = pageNumber <= pdfB.numPages;

  useEffect(() => {
    const node = cardRef.current;
    registerNode(pageNumber, node);
    return () => registerNode(pageNumber, null);
  }, [pageNumber, registerNode]);

  useEffect(() => {
    if (inView) return;
    const node = cardRef.current;
    if (!node || typeof IntersectionObserver === 'undefined') {
      setInView(true);
      return;
    }
    const observer = new IntersectionObserver(
      (entries) => {
        if (entries.some((e) => e.isIntersecting)) {
          setInView(true);
          observer.disconnect();
        }
      },
      { rootMargin: '450px 0px' },
    );
    observer.observe(node);
    return () => observer.disconnect();
  }, [inView]);

  useEffect(() => {
    if (!inView) return;
    let cancelled = false;

    const runRender = async () => {
      setState((prev) => ({ ...prev, status: 'rendering', error: undefined }));
      try {
        const [snapA, snapB] = await Promise.all([
          hasA ? renderPdfPageSnapshot(pdfA, pageNumber, zoom) : Promise.resolve(null),
          hasB ? renderPdfPageSnapshot(pdfB, pageNumber, zoom) : Promise.resolve(null),
        ]);
        if (cancelled) return;

        const diff = computePagePixelDiff(
          snapA?.imageData ?? null,
          snapB?.imageData ?? null,
          snapA?.analysisWidth ?? 0,
          snapA?.analysisHeight ?? 0,
          snapB?.analysisWidth ?? 0,
          snapB?.analysisHeight ?? 0,
        );
        const overlayDataUrl = buildOverlayDataUrl(diff);

        setState({
          status: 'ready',
          pageA: snapA,
          pageB: snapB,
          diff,
          overlayDataUrl,
        });
        onDiffMeasured(pageNumber, !hasA || !hasB || diff.hasDiff, diff.regions.length);
      } catch (err) {
        if (cancelled) return;
        setState({
          status: 'error',
          pageA: null,
          pageB: null,
          diff: null,
          overlayDataUrl: null,
          error: err instanceof Error ? err.message : 'Gagal merender halaman PDF.',
        });
      }
    };

    void runRender();
    return () => {
      cancelled = true;
    };
  }, [inView, pdfA, pdfB, pageNumber, zoom, hasA, hasB, onDiffMeasured]);

  const statusText = useMemo(() => {
    if (!hasA && hasB) {
      return { text: 'Halaman baru (hanya di Revisi)', tone: 'text-emerald-700' };
    }
    if (hasA && !hasB) {
      return { text: 'Halaman dihapus (hanya di Asli)', tone: 'text-rose-700' };
    }
    if (state.status !== 'ready' || !state.diff) {
      return { text: 'Merender halaman...', tone: 'text-slate-500' };
    }
    if (!state.diff.hasDiff) {
      return { text: 'Identik secara visual', tone: 'text-emerald-700' };
    }
    return {
      text: `Berubah · ${state.diff.regions.length} area (${state.diff.changedPercent.toLocaleString('id-ID')}% piksel)`,
      tone: 'text-amber-700',
    };
  }, [hasA, hasB, state.status, state.diff]);

  const renderPageSheet = (side: 'A' | 'B', snap: RenderedPageSnapshot | null, exists: boolean) => {
    const label = side === 'A' ? `Dokumen Asli (A) — ${docAName}` : `Dokumen Revisi (B) — ${docBName}`;
    return (
      <div className="flex min-w-0 flex-1 flex-col items-center">
        <div className="mb-1.5 flex w-full items-center justify-between px-1 text-[11px] text-slate-500">
          <span className="truncate font-medium text-slate-700" title={label}>
            {side === 'A' ? 'Asli (A)' : 'Revisi (B)'}
          </span>
          <span className="font-mono tabular-nums">
            {exists ? `Hal. ${pageNumber}` : 'Tidak ada halaman'}
          </span>
        </div>

        {!exists ? (
          <div className="flex min-h-[360px] w-full max-w-[595px] items-center justify-center rounded-md border border-dashed border-slate-300 bg-slate-50/70 px-6 text-center text-xs text-slate-500">
            Halaman {pageNumber} tidak terdapat pada {side === 'A' ? 'Dokumen Asli' : 'Dokumen Revisi'}.
          </div>
        ) : state.status === 'error' ? (
          <div className="flex min-h-[260px] w-full max-w-[595px] items-center justify-center rounded-md border border-rose-200 bg-rose-50 px-6 text-center text-xs text-rose-700">
            {state.error}
          </div>
        ) : !snap ? (
          <div className="flex min-h-[420px] w-full max-w-[595px] flex-col items-center justify-center rounded-md border border-slate-200 bg-white text-xs text-slate-500 shadow-xs">
            <span className="h-5 w-5 animate-spin rounded-full border-2 border-slate-300 border-t-slate-900" />
            <span className="mt-2.5">Merender halaman {pageNumber}...</span>
          </div>
        ) : (
          <div
            className="relative overflow-hidden rounded border border-slate-200 bg-white shadow-xs"
            style={{ width: `${snap.width}px`, maxWidth: '100%' }}
          >
            <img
              src={snap.dataUrl}
              alt={`Halaman ${pageNumber} ${side === 'A' ? 'Dokumen Asli' : 'Dokumen Revisi'}`}
              className="block h-auto w-full select-none"
              draggable={false}
            />

            {/* Normalized visual change region overlays */}
            {showHighlights &&
              state.diff?.hasDiff &&
              state.diff.regions.map((region, idx) => {
                const cls = regionOverlayClasses(side, region);
                if (!cls) return null;
                return (
                  <div
                    key={`${side}-${pageNumber}-${idx}`}
                    aria-hidden="true"
                    className={`pointer-events-none absolute rounded-[2px] border ${cls}`}
                    style={{
                      left: `${region.x * 100}%`,
                      top: `${region.y * 100}%`,
                      width: `${region.width * 100}%`,
                      height: `${region.height * 100}%`,
                    }}
                  />
                );
              })}
          </div>
        )}
      </div>
    );
  };

  const overlayDisplayWidth = Math.max(state.pageA?.width ?? 0, state.pageB?.width ?? 0, 595);

  return (
    <section
      ref={cardRef}
      data-testid={`pdf-visual-page-${pageNumber}`}
      aria-label={`Perbandingan visual halaman ${pageNumber}`}
      className="rounded-lg border border-slate-200 bg-white/95 p-4 shadow-2xs"
    >
      <div className="mb-3 flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-2.5">
        <div className="flex items-center gap-2 text-xs">
          <span className="font-display font-semibold text-slate-900 tabular-nums">
            Halaman {pageNumber}
          </span>
          <span className="text-slate-400">dari {totalPages}</span>
        </div>
        <span className={`font-mono text-[11px] font-medium tabular-nums ${statusText.tone}`}>
          {statusText.text}
        </span>
      </div>

      {layoutMode === 'side-by-side' ? (
        <div className="grid grid-cols-1 gap-4 xl:grid-cols-2">
          {renderPageSheet('A', state.pageA, hasA)}
          {renderPageSheet('B', state.pageB, hasB)}
        </div>
      ) : (
        <div className="flex flex-col items-center">
          {state.status === 'error' ? (
            <div className="flex min-h-[260px] w-full max-w-[595px] items-center justify-center rounded-md border border-rose-200 bg-rose-50 px-6 text-center text-xs text-rose-700">
              {state.error}
            </div>
          ) : !state.overlayDataUrl ? (
            <div className="flex min-h-[420px] w-full max-w-[595px] flex-col items-center justify-center rounded-md border border-slate-200 bg-white text-xs text-slate-500">
              <span className="h-5 w-5 animate-spin rounded-full border-2 border-slate-300 border-t-slate-900" />
              <span className="mt-2.5">Menyusun overlay visual halaman {pageNumber}...</span>
            </div>
          ) : (
            <div
              className="overflow-hidden rounded border border-slate-200 bg-white shadow-xs"
              style={{ width: `${overlayDisplayWidth}px`, maxWidth: '100%' }}
            >
              <img
                src={state.overlayDataUrl}
                alt={`Overlay perbedaan visual halaman ${pageNumber}`}
                className="block h-auto w-full select-none"
                draggable={false}
              />
            </div>
          )}
        </div>
      )}
    </section>
  );
};

export const PdfVisualDiffViewport: React.FC<PdfVisualDiffViewportProps> = ({
  pdfBytesA,
  pdfBytesB,
  docAName,
  docBName,
}) => {
  const [loadedSession, setLoadedSession] = useState<{
    bytesA: Uint8Array;
    bytesB: Uint8Array;
    pdfA: PDFDocumentProxy | null;
    pdfB: PDFDocumentProxy | null;
    totalPages: number;
    error: string | null;
  } | null>(null);

  const [layoutMode, setLayoutMode] = useState<VisualLayoutMode>('side-by-side');
  const [showHighlights, setShowHighlights] = useState(true);
  const [onlyChangedPages, setOnlyChangedPages] = useState(false);
  const [zoomIdx, setZoomIdx] = useState(1); // 100%
  const [pageCursor, setPageCursor] = useState<{ bytesA: Uint8Array; bytesB: Uint8Array; page: number }>({
    bytesA: pdfBytesA,
    bytesB: pdfBytesB,
    page: 1,
  });
  const [pageDiffState, setPageDiffState] = useState<{
    bytesA: Uint8Array;
    bytesB: Uint8Array;
    map: Record<number, { hasDiff: boolean; regions: number }>;
  }>({
    bytesA: pdfBytesA,
    bytesB: pdfBytesB,
    map: {},
  });

  const pageNodesRef = useRef<Map<number, HTMLDivElement>>(new Map());
  const zoom = ZOOM_STEPS[zoomIdx];

  const activeSession =
    loadedSession &&
    loadedSession.bytesA === pdfBytesA &&
    loadedSession.bytesB === pdfBytesB
      ? loadedSession
      : null;
  const pdfDocs =
    activeSession && activeSession.pdfA && activeSession.pdfB
      ? {
          pdfA: activeSession.pdfA,
          pdfB: activeSession.pdfB,
          totalPages: activeSession.totalPages,
        }
      : null;
  const loadError = activeSession?.error ?? null;
  const currentPage =
    pageCursor.bytesA === pdfBytesA && pageCursor.bytesB === pdfBytesB ? pageCursor.page : 1;
  const pageDiffMap = useMemo(
    () =>
      pageDiffState.bytesA === pdfBytesA && pageDiffState.bytesB === pdfBytesB
        ? pageDiffState.map
        : {},
    [pageDiffState, pdfBytesA, pdfBytesB],
  );

  useEffect(() => {
    let cancelled = false;
    let taskA: { destroy: () => Promise<void> } | null = null;
    let taskB: { destroy: () => Promise<void> } | null = null;

    const loadBoth = async () => {
      try {
        const { openPdfDocument } = await import('../engine/pdfParser');
        if (cancelled) return;
        const loadingA = openPdfDocument(pdfBytesA);
        const loadingB = openPdfDocument(pdfBytesB);
        taskA = loadingA;
        taskB = loadingB;

        const [pdfA, pdfB] = await Promise.all([loadingA.promise, loadingB.promise]);
        if (cancelled) return;
        setLoadedSession({
          bytesA: pdfBytesA,
          bytesB: pdfBytesB,
          pdfA,
          pdfB,
          totalPages: Math.max(pdfA.numPages, pdfB.numPages, 1),
          error: null,
        });
      } catch (err) {
        if (cancelled) return;
        setLoadedSession({
          bytesA: pdfBytesA,
          bytesB: pdfBytesB,
          pdfA: null,
          pdfB: null,
          totalPages: 0,
          error:
            err instanceof Error
              ? err.message
              : 'Gagal memuat dokumen PDF untuk perbandingan visual per halaman.',
        });
      }
    };

    void loadBoth();

    return () => {
      cancelled = true;
      void taskA?.destroy();
      void taskB?.destroy();
    };
  }, [pdfBytesA, pdfBytesB]);

  const registerNode = useCallback((pageNumber: number, el: HTMLDivElement | null) => {
    if (el) pageNodesRef.current.set(pageNumber, el);
    else pageNodesRef.current.delete(pageNumber);
  }, []);

  const handleDiffMeasured = useCallback(
    (pageNumber: number, hasDiff: boolean, regions: number) => {
      setPageDiffState((prev) => {
        const baseMap =
          prev.bytesA === pdfBytesA && prev.bytesB === pdfBytesB ? prev.map : {};
        const existing = baseMap[pageNumber];
        if (existing && existing.hasDiff === hasDiff && existing.regions === regions) {
          return prev;
        }
        return {
          bytesA: pdfBytesA,
          bytesB: pdfBytesB,
          map: { ...baseMap, [pageNumber]: { hasDiff, regions } },
        };
      });
    },
    [pdfBytesA, pdfBytesB],
  );

  const pageNumbers = useMemo(() => {
    const total = pdfDocs?.totalPages ?? 0;
    const list: number[] = [];
    for (let p = 1; p <= total; p++) {
      if (onlyChangedPages) {
        const measured = pageDiffMap[p];
        if (measured && !measured.hasDiff) continue;
      }
      list.push(p);
    }
    return list;
  }, [pdfDocs?.totalPages, onlyChangedPages, pageDiffMap]);

  const changedPagesCount = useMemo(
    () => Object.values(pageDiffMap).filter((v) => v.hasDiff).length,
    [pageDiffMap],
  );
  const measuredPagesCount = Object.keys(pageDiffMap).length;

  const totalPages = pdfDocs?.totalPages ?? 0;

  const scrollToPage = useCallback(
    (targetPage: number) => {
      if (totalPages === 0) return;
      const clamped = Math.min(Math.max(targetPage, 1), totalPages);
      setPageCursor({ bytesA: pdfBytesA, bytesB: pdfBytesB, page: clamped });
      const node = pageNodesRef.current.get(clamped);
      if (node && typeof node.scrollIntoView === 'function') {
        node.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
    },
    [totalPages, pdfBytesA, pdfBytesB],
  );

  return (
    <div
      data-testid="pdf-visual-viewport"
      className="@container flex min-h-0 flex-1 flex-col overflow-hidden bg-slate-100/80"
    >
      {/* Visual Page Comparison Sub-Toolbar — single-row container-query adaptive bar */}
      <div
        data-testid="pdf-visual-toolbar"
        className="flex h-10 shrink-0 items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-3 @min-[720px]:px-4"
      >
        <div className="flex min-w-0 items-center gap-2">
          {/* Sub-mode: Side-by-Side rendered pages vs Pixel Overlay */}
          <div
            role="group"
            aria-label="Tata letak halaman PDF visual"
            className="inline-flex h-7 items-center rounded-md bg-slate-200/70 p-0.5 shrink-0"
          >
            <button
              type="button"
              onClick={() => setLayoutMode('side-by-side')}
              aria-pressed={layoutMode === 'side-by-side'}
              className={`inline-flex h-6 items-center rounded-sm px-2 @min-[860px]:px-2.5 text-[11px] font-medium transition-colors whitespace-nowrap shrink-0 ${
                layoutMode === 'side-by-side'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <span className="hidden @min-[860px]:inline">Halaman Berdampingan</span>
              <span className="@min-[860px]:hidden">Berdampingan</span>
            </button>
            <button
              type="button"
              onClick={() => setLayoutMode('overlay')}
              aria-pressed={layoutMode === 'overlay'}
              className={`inline-flex h-6 items-center gap-1 rounded-sm px-2 @min-[860px]:px-2.5 text-[11px] font-medium transition-colors whitespace-nowrap shrink-0 ${
                layoutMode === 'overlay'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Layers className="h-3 w-3 shrink-0" aria-hidden="true" />
              <span className="hidden @min-[860px]:inline">Overlay Piksel</span>
              <span className="@min-[860px]:hidden">Overlay</span>
            </button>
          </div>

          {layoutMode === 'side-by-side' && (
            <button
              type="button"
              onClick={() => setShowHighlights((v) => !v)}
              aria-pressed={showHighlights}
              aria-label="Sorot Area Berubah"
              title={
                showHighlights
                  ? 'Sorotan area berubah aktif — klik untuk menyembunyikan'
                  : 'Sorotan area berubah nonaktif — klik untuk menampilkan'
              }
              className={`inline-flex h-7 items-center justify-center gap-1.5 rounded-md border px-2 @min-[940px]:px-2.5 text-[11px] font-medium transition-colors whitespace-nowrap shrink-0 ${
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
              <span className="hidden @min-[940px]:inline">Sorot Area Berubah</span>
            </button>
          )}

          <label className="inline-flex cursor-pointer items-center gap-1.5 text-[11px] text-slate-700 whitespace-nowrap shrink-0">
            <input
              type="checkbox"
              checked={onlyChangedPages}
              onChange={(e) => setOnlyChangedPages(e.target.checked)}
              className="h-3.5 w-3.5 rounded border-slate-300 text-slate-900 focus:ring-slate-900"
            />
            <span className="hidden @min-[760px]:inline">Hanya halaman berubah</span>
            <span className="@min-[760px]:hidden">Berubah</span>
          </label>
        </div>

        <div className="flex shrink-0 items-center gap-2">
          {/* Legend */}
          <div className="hidden @min-[1120px]:flex items-center gap-3 text-[11px] text-slate-600 mr-1 whitespace-nowrap">
            <span className="inline-flex items-center gap-1">
              <span className="h-2.5 w-2.5 rounded-xs border border-rose-500 bg-rose-500/25" />
              Hapus
            </span>
            <span className="inline-flex items-center gap-1">
              <span className="h-2.5 w-2.5 rounded-xs border border-emerald-500 bg-emerald-500/25" />
              Tambah
            </span>
            <span className="inline-flex items-center gap-1">
              <span className="h-2.5 w-2.5 rounded-xs border border-amber-500 bg-amber-400/30" />
              Ubah
            </span>
          </div>

          {/* Zoom Controls */}
          <div className="inline-flex h-7 items-center rounded-md border border-slate-200 bg-white shrink-0">
            <button
              type="button"
              onClick={() => setZoomIdx((z) => Math.max(0, z - 1))}
              disabled={zoomIdx === 0}
              aria-label="Perkecil tampilan halaman PDF"
              className="flex h-full items-center px-1.5 text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-35"
            >
              <ZoomOut className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <span className="border-x border-slate-200 px-2 font-mono text-[11px] text-slate-700 tabular-nums whitespace-nowrap">
              {Math.round(zoom * 100)}%
            </span>
            <button
              type="button"
              onClick={() => setZoomIdx((z) => Math.min(ZOOM_STEPS.length - 1, z + 1))}
              disabled={zoomIdx === ZOOM_STEPS.length - 1}
              aria-label="Perbesar tampilan halaman PDF"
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
              disabled={!pdfDocs || currentPage <= 1}
              aria-label="Halaman sebelumnya"
              className="flex h-full items-center px-1.5 text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-35"
            >
              <ChevronLeft className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <span className="border-x border-slate-200 px-2.5 font-mono text-[11px] text-slate-700 tabular-nums whitespace-nowrap">
              {pdfDocs ? `Hal ${currentPage} / ${pdfDocs.totalPages}` : 'Memuat...'}
            </span>
            <button
              type="button"
              onClick={() => scrollToPage(currentPage + 1)}
              disabled={!pdfDocs || currentPage >= pdfDocs.totalPages}
              aria-label="Halaman berikutnya"
              className="flex h-full items-center px-1.5 text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-35"
            >
              <ChevronRight className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
          </div>
        </div>
      </div>

      {/* Scrollable Rendered Pages Canvas Area */}
      <div className="diff-scroll flex-1 overflow-y-auto px-4 py-5 sm:px-6">
        {loadError ? (
          <div className="mx-auto max-w-xl rounded-lg border border-rose-200 bg-rose-50 p-5 text-center text-xs text-rose-800">
            {loadError}
          </div>
        ) : !pdfDocs ? (
          <div className="flex min-h-[320px] flex-col items-center justify-center text-xs text-slate-600">
            <span className="h-6 w-6 animate-spin rounded-full border-2 border-slate-300 border-t-slate-900" />
            <p className="mt-3 font-medium text-slate-800">Memuat halaman PDF secara lokal...</p>
          </div>
        ) : pageNumbers.length === 0 ? (
          <div className="mx-auto flex max-w-md flex-col items-center rounded-lg border border-emerald-200 bg-white p-8 text-center">
            <CheckCircle2 className="h-8 w-8 text-emerald-600" aria-hidden="true" />
            <p className="mt-3 font-display text-sm font-semibold text-slate-900">
              Tidak ada perbedaan visual pada halaman yang diperiksa
            </p>
            <p className="mt-1 text-xs text-slate-600">
              Seluruh {measuredPagesCount} halaman yang dirender identik secara visual.
            </p>
            <button
              type="button"
              onClick={() => setOnlyChangedPages(false)}
              className="mt-4 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-50"
            >
              Tampilkan Semua Halaman
            </button>
          </div>
        ) : (
          <div className="mx-auto max-w-[1360px] space-y-5">
            {measuredPagesCount > 0 && (
              <div className="flex flex-wrap items-center justify-between gap-2 px-1 text-xs text-slate-600 tabular-nums">
                <span>
                  {docAName} ({pdfDocs.pdfA.numPages} hal.) vs {docBName} ({pdfDocs.pdfB.numPages}{' '}
                  hal.)
                </span>
                <span>
                  {changedPagesCount} dari {pdfDocs.totalPages} halaman memiliki perbedaan visual
                </span>
              </div>
            )}

            {pageNumbers.map((pageNumber) => (
              <PdfPageComparisonCard
                key={pageNumber}
                pageNumber={pageNumber}
                totalPages={pdfDocs.totalPages}
                pdfA={pdfDocs.pdfA}
                pdfB={pdfDocs.pdfB}
                docAName={docAName}
                docBName={docBName}
                zoom={zoom}
                layoutMode={layoutMode}
                showHighlights={showHighlights}
                onDiffMeasured={handleDiffMeasured}
                registerNode={registerNode}
              />
            ))}
          </div>
        )}
      </div>
    </div>
  );
};
