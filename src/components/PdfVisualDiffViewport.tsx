import React, {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import {
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Eye,
  EyeOff,
  Layers,
  RotateCw,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type { PDFDocumentProxy, PDFPageProxy } from 'pdfjs-dist/types/src/display/api';
import { computePagePixelDiffAsync } from '../engine/pdfVisualDiffService';
import {
  CancelableRenderQueue,
  computeLockedSheetDimensions,
  LruResourceCache,
  RenderCancelledError,
  RenderTimeoutError,
  SingleFlightCoordinator,
} from '../utils/pdfVisualCache';
import {
  buildPdfNavigablePages,
  getAdjacentNavigablePage,
  resolveActiveNavigablePage,
} from '../utils/pageNavigation';
import type { VisualDiffRegion } from '../utils/pdfVisualDiff';

type VisualLayoutMode = 'side-by-side' | 'overlay';

interface PdfVisualDiffViewportProps {
  pdfBytesA: Uint8Array;
  pdfBytesB: Uint8Array;
  docAName: string;
  docBName: string;
}

interface PageDimensions {
  width: number;
  height: number;
}

interface PageDiffSummary {
  baseWidth: number;
  baseHeight: number;
  hasDiff: boolean;
  changedPercent: number;
  regions: VisualDiffRegion[];
}

interface RenderedBitmapSnapshot {
  /** Logical CSS width at display scale (or scale=1.0 for overlay) */
  width: number;
  height: number;
  pixelWidth: number;
  pixelHeight: number;
  bitmap: ImageBitmap | null;
  fallbackCanvas: HTMLCanvasElement | null;
  /** Ref-count shared by cache + any card retaining this frame during zoom/mode transition */
  refCount: number;
  closed: boolean;
}

interface PdfVisualResourcePool {
  queue: CancelableRenderQueue;
  summaryCache: Map<number, PageDiffSummary>;
  overlayCache: LruResourceCache<number, RenderedBitmapSnapshot>;
  sheetCache: LruResourceCache<string, RenderedBitmapSnapshot>;
  diffFlights: SingleFlightCoordinator<number, PageDiffSummary>;
  withPdfPage: <T>(
    side: 'A' | 'B',
    pdfDoc: PDFDocumentProxy,
    pageNumber: number,
    fn: (page: PDFPageProxy) => Promise<T>,
  ) => Promise<T>;
  startSeek: () => AbortController;
  abortSeek: () => void;
  finishSeek: (controller: AbortController) => boolean;
  dispose: () => void;
}

type CardPhase = 'skeleton' | 'rendering' | 'ready' | 'updating' | 'error';

interface PageCardRenderResult {
  summary: PageDiffSummary | null;
  failedKey: string | null;
  error?: string;
}

const ZOOM_STEPS = [0.75, 1, 1.25, 1.5] as const;
/** Crisp, fast fixed scale used for pixel diffing & overlay rendering (zoom-independent) */
const ANALYSIS_SCALE = 1.2;
const MAX_OVERLAY_CACHE_PAGES = 12;
const MAX_SHEET_CACHE_ENTRIES = 16;
const INITIAL_DIMENSION_PROBE_PAGES = 12;
const RENDER_WATCHDOG_MS = 18_000;

const PRIORITY_VISIBLE = 30;
const PRIORITY_SEEK = 20;
const PRIORITY_BG_SCAN = 1;

function resolveBaseDimensions(
  wA?: number,
  hA?: number,
  wB?: number,
  hB?: number,
): { baseWidth: number; baseHeight: number } {
  const maxW = Math.max(wA ?? 0, wB ?? 0);
  const maxH = Math.max(hA ?? 0, hB ?? 0);
  return {
    baseWidth: maxW > 50 ? maxW : 595,
    baseHeight: maxH > 50 ? maxH : 842,
  };
}

function isSnapshotAlive(snap: RenderedBitmapSnapshot | null | undefined): snap is RenderedBitmapSnapshot {
  return Boolean(snap && !snap.closed && (snap.bitmap || snap.fallbackCanvas));
}

function retainSnapshot(snap: RenderedBitmapSnapshot | null | undefined): RenderedBitmapSnapshot | null {
  if (!isSnapshotAlive(snap)) return null;
  snap.refCount += 1;
  return snap;
}

function releaseSnapshot(snap: RenderedBitmapSnapshot | null | undefined): void {
  if (!snap || snap.closed) return;
  snap.refCount -= 1;
  if (snap.refCount > 0) return;
  snap.closed = true;
  if (snap.bitmap) {
    try {
      snap.bitmap.close();
    } catch {
      // Ignore already-closed bitmap
    }
    snap.bitmap = null;
  }
  if (snap.fallbackCanvas) {
    snap.fallbackCanvas.width = 0;
    snap.fallbackCanvas.height = 0;
    snap.fallbackCanvas = null;
  }
}

function createResourcePool(_bytesA: Uint8Array, _bytesB: Uint8Array): PdfVisualResourcePool {
  void _bytesA;
  void _bytesB;
  const queue = new CancelableRenderQueue(2);
  const summaryCache = new Map<number, PageDiffSummary>();
  const overlayCache = new LruResourceCache<number, RenderedBitmapSnapshot>(
    MAX_OVERLAY_CACHE_PAGES,
    (snap) => releaseSnapshot(snap),
  );
  const sheetCache = new LruResourceCache<string, RenderedBitmapSnapshot>(
    MAX_SHEET_CACHE_ENTRIES,
    (snap) => releaseSnapshot(snap),
  );
  const diffFlights = new SingleFlightCoordinator<number, PageDiffSummary>();

  // Ref-counted pdf.js page access prevents concurrent getPage()/page.cleanup() races
  const activePageUsers = new Map<string, number>();
  const withPdfPage = async <T,>(
    side: 'A' | 'B',
    pdfDoc: PDFDocumentProxy,
    pageNumber: number,
    fn: (page: PDFPageProxy) => Promise<T>,
  ): Promise<T> => {
    const key = `${side}:${pageNumber}`;
    activePageUsers.set(key, (activePageUsers.get(key) ?? 0) + 1);
    let page: PDFPageProxy | null = null;
    try {
      page = await pdfDoc.getPage(pageNumber);
      return await fn(page);
    } finally {
      const remaining = (activePageUsers.get(key) ?? 1) - 1;
      if (remaining <= 0) {
        activePageUsers.delete(key);
        try {
          page?.cleanup();
        } catch {
          // Ignore cleanup errors on destroyed documents
        }
      } else {
        activePageUsers.set(key, remaining);
      }
    }
  };

  let activeSeekController: AbortController | null = null;
  const abortSeek = () => {
    activeSeekController?.abort();
    activeSeekController = null;
  };
  const startSeek = (): AbortController => {
    abortSeek();
    const controller = new AbortController();
    activeSeekController = controller;
    return controller;
  };
  const finishSeek = (controller: AbortController): boolean => {
    if (activeSeekController === controller) {
      activeSeekController = null;
      return true;
    }
    return false;
  };

  return {
    queue,
    summaryCache,
    overlayCache,
    sheetCache,
    diffFlights,
    withPdfPage,
    startSeek,
    abortSeek,
    finishSeek,
    dispose: () => {
      abortSeek();
      diffFlights.abortAll();
      queue.clearPending();
      overlayCache.clear();
      sheetCache.clear();
      summaryCache.clear();
    },
  };
}

async function canvasToSnapshot(
  canvas: HTMLCanvasElement,
  cssWidth: number,
  cssHeight: number,
): Promise<RenderedBitmapSnapshot> {
  const pixelWidth = canvas.width;
  const pixelHeight = canvas.height;
  if (typeof createImageBitmap === 'function') {
    const bitmap = await createImageBitmap(canvas);
    // Immediately release source canvas backing store
    canvas.width = 0;
    canvas.height = 0;
    return {
      width: cssWidth,
      height: cssHeight,
      pixelWidth,
      pixelHeight,
      bitmap,
      fallbackCanvas: null,
      refCount: 1,
      closed: false,
    };
  }
  return {
    width: cssWidth,
    height: cssHeight,
    pixelWidth,
    pixelHeight,
    bitmap: null,
    fallbackCanvas: canvas,
    refCount: 1,
    closed: false,
  };
}

async function imageDataToOverlaySnapshot(
  diffPixels: Uint8ClampedArray,
  pixelWidth: number,
  pixelHeight: number,
  baseWidth: number,
  baseHeight: number,
): Promise<RenderedBitmapSnapshot> {
  const imgData = new ImageData(
    new Uint8ClampedArray(diffPixels.buffer as ArrayBuffer, diffPixels.byteOffset, diffPixels.byteLength),
    pixelWidth,
    pixelHeight,
  );

  if (typeof createImageBitmap === 'function') {
    const bitmap = await createImageBitmap(imgData);
    return {
      width: baseWidth,
      height: baseHeight,
      pixelWidth,
      pixelHeight,
      bitmap,
      fallbackCanvas: null,
      refCount: 1,
      closed: false,
    };
  }

  const canvas = document.createElement('canvas');
  canvas.width = pixelWidth;
  canvas.height = pixelHeight;
  const ctx = canvas.getContext('2d', { alpha: false });
  if (ctx) {
    ctx.putImageData(imgData, 0, 0);
  }
  return {
    width: baseWidth,
    height: baseHeight,
    pixelWidth,
    pixelHeight,
    bitmap: null,
    fallbackCanvas: canvas,
    refCount: 1,
    closed: false,
  };
}

async function renderPdfPageCanvas(
  side: 'A' | 'B',
  pdfDoc: PDFDocumentProxy,
  pool: PdfVisualResourcePool,
  pageNumber: number,
  renderScale: number,
  signal: AbortSignal,
): Promise<{
  canvas: HTMLCanvasElement;
  baseWidth: number;
  baseHeight: number;
}> {
  if (signal.aborted) {
    throw new RenderCancelledError();
  }

  return pool.withPdfPage(side, pdfDoc, pageNumber, async (page) => {
    if (signal.aborted) {
      throw new RenderCancelledError();
    }

    const baseViewport = page.getViewport({ scale: 1.0 });
    const renderViewport = page.getViewport({ scale: renderScale });

    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.floor(renderViewport.width));
    canvas.height = Math.max(1, Math.floor(renderViewport.height));

    const ctx = canvas.getContext('2d', { alpha: false });
    if (!ctx) {
      throw new Error('Tidak dapat membuat konteks kanvas untuk halaman PDF.');
    }

    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    const renderTask = page.render({
      canvasContext: ctx,
      canvas,
      viewport: renderViewport,
    });

    const onAbort = () => {
      try {
        renderTask.cancel();
      } catch {
        // Ignore cancellation errors
      }
    };
    signal.addEventListener('abort', onAbort, { once: true });

    try {
      await renderTask.promise;
    } catch (err) {
      if (signal.aborted) {
        canvas.width = 0;
        canvas.height = 0;
        throw new RenderCancelledError();
      }
      throw err;
    } finally {
      signal.removeEventListener('abort', onAbort);
    }

    if (signal.aborted) {
      canvas.width = 0;
      canvas.height = 0;
      throw new RenderCancelledError();
    }

    return {
      canvas,
      baseWidth: Math.round(baseViewport.width),
      baseHeight: Math.round(baseViewport.height),
    };
  });
}

function extractAnalysisImageData(
  sourceCanvas: HTMLCanvasElement,
  baseWidth: number,
  baseHeight: number,
): { data: Uint8ClampedArray; width: number; height: number } {
  const targetWidth = Math.max(1, Math.floor(baseWidth * ANALYSIS_SCALE));
  const targetHeight = Math.max(1, Math.floor(baseHeight * ANALYSIS_SCALE));

  // If the rendered canvas is already at the exact analysis dimensions (Overlay fast path!),
  // read pixels directly without creating a second canvas or rescaling.
  if (sourceCanvas.width === targetWidth && sourceCanvas.height === targetHeight) {
    const ctx = sourceCanvas.getContext('2d', { willReadFrequently: true });
    if (!ctx) {
      throw new Error('Gagal membaca piksel halaman PDF.');
    }
    const imageData = ctx.getImageData(0, 0, targetWidth, targetHeight);
    return { data: imageData.data, width: targetWidth, height: targetHeight };
  }

  const scratch = document.createElement('canvas');
  scratch.width = targetWidth;
  scratch.height = targetHeight;
  const sCtx = scratch.getContext('2d', { alpha: false, willReadFrequently: true });
  if (!sCtx) {
    throw new Error('Gagal menyiapkan kanvas analisis halaman PDF.');
  }
  sCtx.fillStyle = '#FFFFFF';
  sCtx.fillRect(0, 0, targetWidth, targetHeight);
  sCtx.drawImage(sourceCanvas, 0, 0, targetWidth, targetHeight);
  const imageData = sCtx.getImageData(0, 0, targetWidth, targetHeight);
  scratch.width = 0;
  scratch.height = 0;
  return { data: imageData.data, width: targetWidth, height: targetHeight };
}

/**
 * Lightweight, single-flight single-page visual diff measurement routed through
 * the prioritized queue so off-screen scanning NEVER races visible page renders.
 */
async function measureSinglePageDiff(
  pdfA: PDFDocumentProxy,
  pdfB: PDFDocumentProxy,
  pool: PdfVisualResourcePool,
  pageNumber: number,
  signal: AbortSignal,
  priority: number,
): Promise<{ hasDiff: boolean; regions: number }> {
  const hasA = pageNumber <= pdfA.numPages;
  const hasB = pageNumber <= pdfB.numPages;
  if (!hasA || !hasB) {
    return { hasDiff: true, regions: 1 };
  }

  const cached = pool.summaryCache.get(pageNumber);
  if (cached) {
    return { hasDiff: cached.hasDiff, regions: cached.regions.length };
  }

  if (signal.aborted) {
    throw new RenderCancelledError();
  }

  const flight = pool.diffFlights.run(pageNumber, async (flightSignal) => {
    const queued = pool.queue.enqueue(
      async (qSignal) => {
        const [resA, resB] = await Promise.all([
          renderPdfPageCanvas('A', pdfA, pool, pageNumber, ANALYSIS_SCALE, qSignal),
          renderPdfPageCanvas('B', pdfB, pool, pageNumber, ANALYSIS_SCALE, qSignal),
        ]);

        const { baseWidth, baseHeight } = resolveBaseDimensions(
          resA.baseWidth,
          resA.baseHeight,
          resB.baseWidth,
          resB.baseHeight,
        );

        const imgA = extractAnalysisImageData(resA.canvas, resA.baseWidth, resA.baseHeight);
        const imgB = extractAnalysisImageData(resB.canvas, resB.baseWidth, resB.baseHeight);

        resA.canvas.width = 0;
        resA.canvas.height = 0;
        resB.canvas.width = 0;
        resB.canvas.height = 0;

        if (qSignal.aborted) {
          throw new RenderCancelledError();
        }

        const diff = await computePagePixelDiffAsync(
          imgA.data,
          imgB.data,
          imgA.width,
          imgA.height,
          imgB.width,
          imgB.height,
          { generateOverlayPixels: false },
        );

        if (qSignal.aborted) {
          throw new RenderCancelledError();
        }

        const summary: PageDiffSummary = {
          baseWidth,
          baseHeight,
          hasDiff: diff.hasDiff,
          changedPercent: diff.changedPercent,
          regions: diff.regions,
        };
        pool.summaryCache.set(pageNumber, summary);
        return summary;
      },
      priority,
      RENDER_WATCHDOG_MS,
    );

    const onFlightAbort = () => queued.cancel();
    flightSignal.addEventListener('abort', onFlightAbort, { once: true });
    try {
      return await queued.promise;
    } finally {
      flightSignal.removeEventListener('abort', onFlightAbort);
    }
  });

  const onCallerAbort = () => flight.cancel();
  signal.addEventListener('abort', onCallerAbort, { once: true });
  try {
    const summary = await flight.promise;
    return { hasDiff: summary.hasDiff, regions: summary.regions.length };
  } finally {
    signal.removeEventListener('abort', onCallerAbort);
  }
}

/**
 * Reads physical page dimensions (metadata only, zero canvas rendering) for a page.
 */
async function probePageDimensions(
  pdfA: PDFDocumentProxy,
  pdfB: PDFDocumentProxy,
  pool: PdfVisualResourcePool,
  pageNumber: number,
): Promise<PageDimensions | null> {
  const hasB = pageNumber <= pdfB.numPages;
  const hasA = pageNumber <= pdfA.numPages;
  const targetSide = hasB ? 'B' : hasA ? 'A' : null;
  const targetDoc = hasB ? pdfB : hasA ? pdfA : null;
  if (!targetSide || !targetDoc) return null;

  try {
    return await pool.withPdfPage(targetSide, targetDoc, pageNumber, async (page) => {
      const vp = page.getViewport({ scale: 1.0 });
      if (vp.width > 50 && vp.height > 50) {
        return { width: Math.round(vp.width), height: Math.round(vp.height) };
      }
      return null;
    });
  } catch {
    return null;
  }
}

/**
 * Zero-flash GPU canvas presenter: blits ImageBitmap synchronously in `useLayoutEffect`
 * and never wipes canvas backing stores between snapshot swaps (only on true unmount).
 */
const DirectBitmapCanvas: React.FC<{
  snapshot: RenderedBitmapSnapshot;
  ariaLabel: string;
}> = ({ snapshot, ariaLabel }) => {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas || !isSnapshotAlive(snapshot)) return;
    if (canvas.width !== snapshot.pixelWidth || canvas.height !== snapshot.pixelHeight) {
      canvas.width = snapshot.pixelWidth;
      canvas.height = snapshot.pixelHeight;
    }
    const ctx = canvas.getContext('2d', { alpha: false });
    if (!ctx) return;

    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    if (snapshot.bitmap) {
      try {
        ctx.drawImage(snapshot.bitmap, 0, 0, canvas.width, canvas.height);
      } catch {
        // Ignore if bitmap closed concurrently during unmount
      }
    } else if (snapshot.fallbackCanvas) {
      ctx.drawImage(snapshot.fallbackCanvas, 0, 0, canvas.width, canvas.height);
    }
  }, [snapshot]);

  // Release canvas GPU backing store ONLY when component actually unmounts
  useEffect(() => {
    const canvas = canvasRef.current;
    return () => {
      if (canvas) {
        canvas.width = 0;
        canvas.height = 0;
      }
    };
  }, []);

  return (
    <canvas
      ref={canvasRef}
      role="img"
      aria-label={ariaLabel}
      className="block h-full w-full select-none bg-white"
    />
  );
};

/**
 * Locked-dimension paper skeleton shown on initial PDF open before a page's first render arrives.
 * Preserves exact pixel width & height so cards below never jump when content fills in.
 */
const LockedSheetSkeleton: React.FC<{
  pageNumber: number;
  widthPx: number;
  aspectRatio: string;
  isActive: boolean;
  label: string;
}> = ({ pageNumber, widthPx, aspectRatio, isActive, label }) => (
  <div
    data-testid={`pdf-sheet-skeleton-${pageNumber}`}
    className="relative flex w-full flex-col justify-between overflow-hidden rounded border border-slate-200 bg-white p-6 shadow-xs"
    style={{ width: `${widthPx}px`, maxWidth: '100%', aspectRatio }}
  >
    <div className="space-y-3 opacity-60">
      <div className={`h-3.5 w-3/5 rounded bg-slate-200 ${isActive ? 'animate-pulse' : ''}`} />
      <div className={`h-2.5 w-full rounded bg-slate-100 ${isActive ? 'animate-pulse' : ''}`} />
      <div className={`h-2.5 w-11/12 rounded bg-slate-100 ${isActive ? 'animate-pulse' : ''}`} />
      <div className={`h-2.5 w-4/5 rounded bg-slate-100 ${isActive ? 'animate-pulse' : ''}`} />
      <div className="pt-4 space-y-2.5">
        <div className={`h-3 w-2/5 rounded bg-slate-200/80 ${isActive ? 'animate-pulse' : ''}`} />
        <div className={`h-2.5 w-full rounded bg-slate-100 ${isActive ? 'animate-pulse' : ''}`} />
        <div className={`h-2.5 w-5/6 rounded bg-slate-100 ${isActive ? 'animate-pulse' : ''}`} />
      </div>
    </div>

    <div className="flex items-center justify-center gap-2 pt-4 text-xs text-slate-500">
      {isActive ? (
        <>
          <span className="h-3.5 w-3.5 animate-spin rounded-full border-2 border-slate-300 border-t-slate-800" />
          <span>{label}</span>
        </>
      ) : (
        <span className="text-slate-400">Halaman {pageNumber} — menunggu tampilan</span>
      )}
    </div>
  </div>
);

/**
 * Lightweight translucent overlay rendered over the retained previous image during
 * zoom changes or Side-by-Side <-> Overlay transitions (zero white flash).
 */
const TranslucentUpdateOverlay: React.FC<{ label: string }> = ({ label }) => (
  <div
    data-testid="pdf-sheet-updating-overlay"
    aria-live="polite"
    className="pointer-events-none absolute inset-0 z-10 flex items-center justify-center bg-white/45 backdrop-blur-[1px] transition-opacity duration-150"
  >
    <span className="inline-flex items-center gap-2 rounded-md border border-slate-200/90 bg-white/95 px-2.5 py-1.5 text-[11px] font-medium text-slate-700 shadow-xs">
      <span className="h-3 w-3 animate-spin rounded-full border-2 border-slate-300 border-t-slate-900" />
      <span>{label}</span>
    </span>
  </div>
);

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
  pool: PdfVisualResourcePool;
  docAName: string;
  docBName: string;
  zoom: number;
  knownDimensions?: PageDimensions;
  defaultPageWidth: number;
  defaultPageHeight: number;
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
  pool,
  docAName,
  docBName,
  zoom,
  knownDimensions,
  defaultPageWidth,
  defaultPageHeight,
  layoutMode,
  showHighlights,
  onDiffMeasured,
  registerNode,
}) => {
  const cardRef = useRef<HTMLDivElement | null>(null);
  const [isActive, setIsActive] = useState(pageNumber <= 2);
  const [retryNonce, setRetryNonce] = useState(0);
  const [renderResult, setRenderResult] = useState<PageCardRenderResult>(() => ({
    summary: pool.summaryCache.get(pageNumber) ?? null,
    failedKey: null,
  }));

  // Retained snapshots keep the previous valid image displayed under a light loading overlay
  // during zoom/mode changes. Protected via ref-counting so LRU eviction never closes them in use.
  const [retained, setRetained] = useState<{
    sheetA: RenderedBitmapSnapshot | null;
    sheetB: RenderedBitmapSnapshot | null;
    overlay: RenderedBitmapSnapshot | null;
  }>({ sheetA: null, sheetB: null, overlay: null });

  const retainedRef = useRef(retained);
  useEffect(() => {
    retainedRef.current = retained;
  }, [retained]);

  // Release retained snapshot references cleanly on unmount
  useEffect(() => {
    return () => {
      releaseSnapshot(retainedRef.current.sheetA);
      releaseSnapshot(retainedRef.current.sheetB);
      releaseSnapshot(retainedRef.current.overlay);
    };
  }, []);

  const updateRetainedSnapshots = useCallback(
    (next: {
      sheetA?: RenderedBitmapSnapshot | null;
      sheetB?: RenderedBitmapSnapshot | null;
      overlay?: RenderedBitmapSnapshot | null;
    }) => {
      setRetained((prev) => {
        const nextA = next.sheetA !== undefined ? next.sheetA : prev.sheetA;
        const nextB = next.sheetB !== undefined ? next.sheetB : prev.sheetB;
        const nextO = next.overlay !== undefined ? next.overlay : prev.overlay;

        if (nextA === prev.sheetA && nextB === prev.sheetB && nextO === prev.overlay) {
          return prev;
        }

        const retainedA = nextA !== prev.sheetA ? retainSnapshot(nextA) : prev.sheetA;
        const retainedB = nextB !== prev.sheetB ? retainSnapshot(nextB) : prev.sheetB;
        const retainedO = nextO !== prev.overlay ? retainSnapshot(nextO) : prev.overlay;

        if (nextA !== prev.sheetA) releaseSnapshot(prev.sheetA);
        if (nextB !== prev.sheetB) releaseSnapshot(prev.sheetB);
        if (nextO !== prev.overlay) releaseSnapshot(prev.overlay);

        return { sheetA: retainedA, sheetB: retainedB, overlay: retainedO };
      });
    },
    [],
  );

  const hasA = pageNumber <= pdfA.numPages;
  const hasB = pageNumber <= pdfB.numPages;

  useEffect(() => {
    const node = cardRef.current;
    registerNode(pageNumber, node);
    return () => registerNode(pageNumber, null);
  }, [pageNumber, registerNode]);

  // Two-band visibility hysteresis:
  // - Enter eagerly within 650px of viewport
  // - Only deactivate after leaving a wide 1500px margin for 180ms (prevents edge flip-flop)
  useEffect(() => {
    const node = cardRef.current;
    if (!node || typeof IntersectionObserver === 'undefined') {
      setIsActive(true);
      return;
    }

    let exitTimer: number | null = null;
    const clearExitTimer = () => {
      if (exitTimer !== null) {
        window.clearTimeout(exitTimer);
        exitTimer = null;
      }
    };

    const enterObserver = new IntersectionObserver(
      (entries) => {
        if (entries.some((e) => e.isIntersecting)) {
          clearExitTimer();
          setIsActive(true);
        }
      },
      { rootMargin: '650px 0px' },
    );

    const exitObserver = new IntersectionObserver(
      (entries) => {
        const insideWideBand = entries.some((e) => e.isIntersecting);
        if (insideWideBand) {
          clearExitTimer();
        } else if (exitTimer === null) {
          exitTimer = window.setTimeout(() => {
            exitTimer = null;
            setIsActive(false);
          }, 180);
        }
      },
      { rootMargin: '1500px 0px' },
    );

    enterObserver.observe(node);
    exitObserver.observe(node);

    return () => {
      clearExitTimer();
      enterObserver.disconnect();
      exitObserver.disconnect();
    };
  }, []);

  const sheetKeyA = `A:${pageNumber}:${zoom}`;
  const sheetKeyB = `B:${pageNumber}:${zoom}`;

  // Pin active cache keys while card is in the active hysteresis band so LRU NEVER evicts visible sheets
  useEffect(() => {
    if (!isActive) return;
    if (hasA) pool.sheetCache.pin(sheetKeyA);
    if (hasB) pool.sheetCache.pin(sheetKeyB);
    pool.overlayCache.pin(pageNumber);

    return () => {
      if (hasA) pool.sheetCache.unpin(sheetKeyA);
      if (hasB) pool.sheetCache.unpin(sheetKeyB);
      pool.overlayCache.unpin(pageNumber);
    };
  }, [isActive, pool, pageNumber, hasA, hasB, sheetKeyA, sheetKeyB]);

  // Pure render-time reads from cache and derived visual phase (zero synchronous setState in effects)
  const cachedSummary = pool.summaryCache.get(pageNumber) ?? renderResult.summary;
  const exactOverlay = pool.overlayCache.peek(pageNumber) ?? null;
  const exactSheetA = hasA ? (pool.sheetCache.peek(sheetKeyA) ?? null) : null;
  const exactSheetB = hasB ? (pool.sheetCache.peek(sheetKeyB) ?? null) : null;

  const liveOverlay = isSnapshotAlive(exactOverlay) ? exactOverlay : null;
  const liveSheetA = isSnapshotAlive(exactSheetA) ? exactSheetA : null;
  const liveSheetB = isSnapshotAlive(exactSheetB) ? exactSheetB : null;

  const hasExactLiveOverlay = Boolean(liveOverlay && cachedSummary);
  const hasExactLiveSheets = Boolean(
    (!hasA || liveSheetA) && (!hasB || liveSheetB) && cachedSummary,
  );
  const hasExactTarget = layoutMode === 'overlay' ? hasExactLiveOverlay : hasExactLiveSheets;

  const renderTargetKey = `${layoutMode}:${zoom}:${retryNonce}`;
  const isErrorForTarget = renderResult.failedKey === renderTargetKey;

  const fallbackOverlayFrame = isSnapshotAlive(retained.overlay)
    ? retained.overlay
    : isSnapshotAlive(retained.sheetB)
      ? retained.sheetB
      : isSnapshotAlive(retained.sheetA)
        ? retained.sheetA
        : null;
  const displayOverlay = liveOverlay ?? fallbackOverlayFrame;

  const hasDisplayFrame =
    layoutMode === 'overlay'
      ? Boolean(displayOverlay)
      : Boolean(
          (liveSheetA ?? (isSnapshotAlive(retained.sheetA) ? retained.sheetA : null)) ||
            (liveSheetB ?? (isSnapshotAlive(retained.sheetB) ? retained.sheetB : null)),
        );

  const cardPhase: CardPhase = isErrorForTarget
    ? 'error'
    : hasExactTarget
      ? 'ready'
      : !isActive
        ? 'skeleton'
        : hasDisplayFrame
          ? 'updating'
          : 'rendering';

  // Main render coordinator effect: runs asynchronously whenever active and missing exact target
  useEffect(() => {
    if (!isActive || isErrorForTarget) return;

    const existingSummary = pool.summaryCache.get(pageNumber) ?? null;

    if (hasExactTarget) {
      // Refresh LRU recency & notify parent diff index without triggering local state churn
      if (layoutMode === 'overlay') {
        pool.overlayCache.get(pageNumber);
      } else {
        if (hasA) pool.sheetCache.get(sheetKeyA);
        if (hasB) pool.sheetCache.get(sheetKeyB);
      }
      if (existingSummary) {
        onDiffMeasured(
          pageNumber,
          !hasA || !hasB || existingSummary.hasDiff,
          existingSummary.regions.length,
        );
      }
      return;
    }

    let disposed = false;

    const { promise, cancel } = pool.queue.enqueue(
      async (signal) => {
        if (layoutMode === 'overlay') {
          const [resA, resB] = await Promise.all([
            hasA
              ? renderPdfPageCanvas('A', pdfA, pool, pageNumber, ANALYSIS_SCALE, signal)
              : Promise.resolve(null),
            hasB
              ? renderPdfPageCanvas('B', pdfB, pool, pageNumber, ANALYSIS_SCALE, signal)
              : Promise.resolve(null),
          ]);

          const { baseWidth, baseHeight } = resolveBaseDimensions(
            resA?.baseWidth,
            resA?.baseHeight,
            resB?.baseWidth,
            resB?.baseHeight,
          );

          const imgA = resA
            ? extractAnalysisImageData(resA.canvas, resA.baseWidth, resA.baseHeight)
            : null;
          const imgB = resB
            ? extractAnalysisImageData(resB.canvas, resB.baseWidth, resB.baseHeight)
            : null;

          if (resA) {
            resA.canvas.width = 0;
            resA.canvas.height = 0;
          }
          if (resB) {
            resB.canvas.width = 0;
            resB.canvas.height = 0;
          }

          if (signal.aborted) {
            throw new RenderCancelledError();
          }

          const diff = await computePagePixelDiffAsync(
            imgA?.data ?? null,
            imgB?.data ?? null,
            imgA?.width ?? 0,
            imgA?.height ?? 0,
            imgB?.width ?? 0,
            imgB?.height ?? 0,
            { generateOverlayPixels: true },
          );

          if (signal.aborted) {
            throw new RenderCancelledError();
          }

          const summary: PageDiffSummary = {
            baseWidth,
            baseHeight,
            hasDiff: diff.hasDiff,
            changedPercent: diff.changedPercent,
            regions: diff.regions,
          };
          pool.summaryCache.set(pageNumber, summary);

          const overlaySnap = await imageDataToOverlaySnapshot(
            diff.diffPixels,
            diff.width,
            diff.height,
            baseWidth,
            baseHeight,
          );
          if (signal.aborted) {
            releaseSnapshot(overlaySnap);
            throw new RenderCancelledError();
          }
          pool.overlayCache.set(pageNumber, overlaySnap);

          return {
            sheetA: null as RenderedBitmapSnapshot | null,
            sheetB: null as RenderedBitmapSnapshot | null,
            overlay: overlaySnap,
            summary,
          };
        }

        // SIDE-BY-SIDE PATH: cap DPR at 1.75 for crisp text without excessive GPU memory
        const dpr = typeof window !== 'undefined' ? Math.min(window.devicePixelRatio || 1, 1.75) : 1;
        const renderScale = zoom * dpr;

        const existingA = hasA ? (pool.sheetCache.get(sheetKeyA) ?? null) : null;
        const existingB = hasB ? (pool.sheetCache.get(sheetKeyB) ?? null) : null;
        const liveA = isSnapshotAlive(existingA) ? existingA : null;
        const liveB = isSnapshotAlive(existingB) ? existingB : null;
        const needDiff = !pool.summaryCache.has(pageNumber);

        const [rawA, rawB] = await Promise.all([
          hasA && (!liveA || needDiff)
            ? renderPdfPageCanvas('A', pdfA, pool, pageNumber, renderScale, signal)
            : Promise.resolve(null),
          hasB && (!liveB || needDiff)
            ? renderPdfPageCanvas('B', pdfB, pool, pageNumber, renderScale, signal)
            : Promise.resolve(null),
        ]);

        let summary = pool.summaryCache.get(pageNumber) ?? null;

        if (!summary) {
          const { baseWidth, baseHeight } = resolveBaseDimensions(
            rawA?.baseWidth,
            rawA?.baseHeight,
            rawB?.baseWidth,
            rawB?.baseHeight,
          );

          const imgA = rawA
            ? extractAnalysisImageData(rawA.canvas, rawA.baseWidth, rawA.baseHeight)
            : null;
          const imgB = rawB
            ? extractAnalysisImageData(rawB.canvas, rawB.baseWidth, rawB.baseHeight)
            : null;

          const diff = await computePagePixelDiffAsync(
            imgA?.data ?? null,
            imgB?.data ?? null,
            imgA?.width ?? 0,
            imgA?.height ?? 0,
            imgB?.width ?? 0,
            imgB?.height ?? 0,
            { generateOverlayPixels: false },
          );

          if (signal.aborted) {
            if (rawA) {
              rawA.canvas.width = 0;
              rawA.canvas.height = 0;
            }
            if (rawB) {
              rawB.canvas.width = 0;
              rawB.canvas.height = 0;
            }
            throw new RenderCancelledError();
          }

          summary = {
            baseWidth,
            baseHeight,
            hasDiff: diff.hasDiff,
            changedPercent: diff.changedPercent,
            regions: diff.regions,
          };
          pool.summaryCache.set(pageNumber, summary);
        }

        let finalSheetA = liveA;
        if (!finalSheetA && rawA) {
          const lockedA = computeLockedSheetDimensions(rawA.baseWidth, rawA.baseHeight, zoom);
          finalSheetA = await canvasToSnapshot(rawA.canvas, lockedA.widthPx, lockedA.heightPx);
          if (signal.aborted) {
            releaseSnapshot(finalSheetA);
            throw new RenderCancelledError();
          }
          pool.sheetCache.set(sheetKeyA, finalSheetA);
        } else if (rawA) {
          rawA.canvas.width = 0;
          rawA.canvas.height = 0;
        }

        let finalSheetB = liveB;
        if (!finalSheetB && rawB) {
          const lockedB = computeLockedSheetDimensions(rawB.baseWidth, rawB.baseHeight, zoom);
          finalSheetB = await canvasToSnapshot(rawB.canvas, lockedB.widthPx, lockedB.heightPx);
          if (signal.aborted) {
            releaseSnapshot(finalSheetB);
            throw new RenderCancelledError();
          }
          pool.sheetCache.set(sheetKeyB, finalSheetB);
        } else if (rawB) {
          rawB.canvas.width = 0;
          rawB.canvas.height = 0;
        }

        return {
          sheetA: finalSheetA,
          sheetB: finalSheetB,
          overlay: null as RenderedBitmapSnapshot | null,
          summary,
        };
      },
      PRIORITY_VISIBLE,
      RENDER_WATCHDOG_MS,
    );

    promise.then(
      (res) => {
        if (disposed) return;
        if (layoutMode === 'overlay') {
          updateRetainedSnapshots({ overlay: res.overlay });
        } else {
          updateRetainedSnapshots({ sheetA: res.sheetA, sheetB: res.sheetB });
        }
        setRenderResult({
          summary: res.summary,
          failedKey: null,
        });
        onDiffMeasured(pageNumber, !hasA || !hasB || res.summary.hasDiff, res.summary.regions.length);
      },
      (err) => {
        if (disposed || err instanceof RenderCancelledError) return;
        setRenderResult((prev) => ({
          summary: prev.summary,
          failedKey: renderTargetKey,
          error:
            err instanceof RenderTimeoutError
              ? 'Render halaman melewati batas waktu.'
              : err instanceof Error
                ? err.message
                : 'Gagal merender halaman PDF.',
        }));
      },
    );

    return () => {
      disposed = true;
      cancel();
    };
  }, [
    isActive,
    isErrorForTarget,
    hasExactTarget,
    renderTargetKey,
    pdfA,
    pdfB,
    pool,
    pageNumber,
    zoom,
    layoutMode,
    hasA,
    hasB,
    sheetKeyA,
    sheetKeyB,
    onDiffMeasured,
    updateRetainedSnapshots,
  ]);

  const statusText = useMemo(() => {
    if (cardPhase === 'error') {
      return { text: 'Gagal merender', tone: 'text-rose-700' };
    }
    if (!hasA && hasB) {
      return { text: 'Halaman baru (hanya di Revisi)', tone: 'text-emerald-700' };
    }
    if (hasA && !hasB) {
      return { text: 'Halaman dihapus (hanya di Asli)', tone: 'text-rose-700' };
    }
    if (!cachedSummary) {
      return { text: isActive ? 'Merender halaman…' : 'Menunggu gulir', tone: 'text-slate-500' };
    }
    if (!cachedSummary.hasDiff) {
      return { text: 'Identik secara visual', tone: 'text-emerald-700' };
    }
    return {
      text: `Berubah · ${cachedSummary.regions.length} area (${cachedSummary.changedPercent.toLocaleString('id-ID')}% piksel)`,
      tone: 'text-amber-700',
    };
  }, [cardPhase, hasA, hasB, cachedSummary, isActive]);

  // Single-truth locked pixel dimensions shared across skeleton, retained frame, and crisp sheet
  const pageBaseWidth = cachedSummary?.baseWidth ?? knownDimensions?.width ?? defaultPageWidth;
  const pageBaseHeight = cachedSummary?.baseHeight ?? knownDimensions?.height ?? defaultPageHeight;
  const lockedDims = computeLockedSheetDimensions(pageBaseWidth, pageBaseHeight, zoom);

  const handleRetry = useCallback(() => {
    setRenderResult((prev) => ({ summary: prev.summary, failedKey: null }));
    setRetryNonce((n) => n + 1);
  }, []);

  const renderErrorBox = () => (
    <div
      className="flex w-full flex-col items-center justify-center rounded border border-rose-200 bg-rose-50/90 px-6 text-center text-xs text-rose-800"
      style={{ width: `${lockedDims.widthPx}px`, maxWidth: '100%', aspectRatio: lockedDims.aspectRatio }}
    >
      <p className="font-medium">{renderResult.error ?? 'Gagal merender halaman PDF.'}</p>
      <button
        type="button"
        onClick={handleRetry}
        className="mt-3 inline-flex items-center gap-1.5 rounded-md border border-rose-300 bg-white px-3 py-1.5 text-xs font-medium text-rose-800 transition-colors hover:bg-rose-50"
      >
        <RotateCw className="h-3.5 w-3.5" aria-hidden="true" />
        <span>Muat Ulang Halaman</span>
      </button>
    </div>
  );

  const renderPageSheet = (
    side: 'A' | 'B',
    exactSnap: RenderedBitmapSnapshot | null,
    retainedSnap: RenderedBitmapSnapshot | null,
    exists: boolean,
  ) => {
    const label = side === 'A' ? `Dokumen Asli (A) — ${docAName}` : `Dokumen Revisi (B) — ${docBName}`;
    const liveExact = isSnapshotAlive(exactSnap) ? exactSnap : null;
    const displaySnap = liveExact ?? (isSnapshotAlive(retainedSnap) ? retainedSnap : null);
    const isUpdatingWithOldFrame = Boolean(displaySnap && !liveExact && isActive);

    return (
      <div className="flex min-w-0 flex-1 flex-col items-center">
        <div
          className="mb-1.5 flex w-full items-center justify-between px-1 text-[11px] text-slate-500"
          style={{ maxWidth: `${lockedDims.widthPx}px` }}
        >
          <span className="truncate font-medium text-slate-700" title={label}>
            {side === 'A' ? 'Asli (A)' : 'Revisi (B)'}
          </span>
          <span className="font-mono tabular-nums">
            {exists ? `Hal. ${pageNumber}` : 'Tidak ada halaman'}
          </span>
        </div>

        {!exists ? (
          <div
            className="flex w-full items-center justify-center rounded-md border border-dashed border-slate-300 bg-slate-50/70 px-6 text-center text-xs text-slate-500"
            style={{
              width: `${lockedDims.widthPx}px`,
              maxWidth: '100%',
              aspectRatio: lockedDims.aspectRatio,
            }}
          >
            Halaman {pageNumber} tidak terdapat pada {side === 'A' ? 'Dokumen Asli' : 'Dokumen Revisi'}.
          </div>
        ) : cardPhase === 'error' ? (
          renderErrorBox()
        ) : !isActive || !displaySnap ? (
          <LockedSheetSkeleton
            pageNumber={pageNumber}
            widthPx={lockedDims.widthPx}
            aspectRatio={lockedDims.aspectRatio}
            isActive={isActive}
            label={`Merender halaman ${pageNumber}…`}
          />
        ) : (
          <div
            className="relative overflow-hidden rounded border border-slate-200 bg-white shadow-xs"
            style={{
              width: `${lockedDims.widthPx}px`,
              maxWidth: '100%',
              aspectRatio: lockedDims.aspectRatio,
            }}
          >
            <DirectBitmapCanvas
              snapshot={displaySnap}
              ariaLabel={`Halaman ${pageNumber} ${side === 'A' ? 'Dokumen Asli' : 'Dokumen Revisi'}`}
            />

            {/* Normalized visual change region overlays */}
            {showHighlights &&
              cachedSummary?.hasDiff &&
              cachedSummary.regions.map((region, idx) => {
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

            {isUpdatingWithOldFrame && (
              <TranslucentUpdateOverlay label={`Memperbarui ${Math.round(zoom * 100)}%…`} />
            )}
          </div>
        )}
      </div>
    );
  };

  const isUpdatingOverlay = Boolean(displayOverlay && !liveOverlay && isActive);

  return (
    <section
      ref={cardRef}
      data-testid={`pdf-visual-page-${pageNumber}`}
      data-card-phase={cardPhase}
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
          {renderPageSheet('A', exactSheetA, retained.sheetA, hasA)}
          {renderPageSheet('B', exactSheetB, retained.sheetB, hasB)}
        </div>
      ) : (
        <div className="flex flex-col items-center">
          {cardPhase === 'error' ? (
            renderErrorBox()
          ) : !isActive || !displayOverlay ? (
            <LockedSheetSkeleton
              pageNumber={pageNumber}
              widthPx={lockedDims.widthPx}
              aspectRatio={lockedDims.aspectRatio}
              isActive={isActive}
              label={`Menyusun overlay halaman ${pageNumber}…`}
            />
          ) : (
            <div
              className="relative overflow-hidden rounded border border-slate-200 bg-white shadow-xs"
              style={{
                width: `${lockedDims.widthPx}px`,
                maxWidth: '100%',
                aspectRatio: lockedDims.aspectRatio,
              }}
            >
              <DirectBitmapCanvas
                snapshot={displayOverlay}
                ariaLabel={`Overlay perbedaan visual halaman ${pageNumber}`}
              />
              {isUpdatingOverlay && (
                <TranslucentUpdateOverlay label={`Menyusun overlay hal. ${pageNumber}…`} />
              )}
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
    defaultPageWidth: number;
    defaultPageHeight: number;
    pageDimensions: Record<number, PageDimensions>;
    error: string | null;
  } | null>(null);

  const [layoutMode, setLayoutMode] = useState<VisualLayoutMode>('side-by-side');
  const [showHighlights, setShowHighlights] = useState(true);
  const [onlyChangedPages, setOnlyChangedPages] = useState(false);
  const [zoomIdx, setZoomIdx] = useState(1); // 100%
  const [pageCursor, setPageCursor] = useState<{
    bytesA: Uint8Array;
    bytesB: Uint8Array;
    page: number;
  }>({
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

  // Per-document-pair resource pool (pin-aware LRU cache + single-flight + prioritized queue)
  const pool = useMemo(() => createResourcePool(pdfBytesA, pdfBytesB), [pdfBytesA, pdfBytesB]);

  useEffect(() => {
    return () => {
      pool.dispose();
    };
  }, [pool]);

  const [isSeekingChangedPage, setIsSeekingChangedPage] = useState(false);
  const scrollContainerRef = useRef<HTMLDivElement | null>(null);
  const pageNodesRef = useRef<Map<number, HTMLDivElement>>(new Map());
  const scrollAnchorRef = useRef<{ pageNumber: number; offsetTop: number } | null>(null);
  const zoom = ZOOM_STEPS[zoomIdx];

  const activeSession =
    loadedSession &&
    loadedSession.bytesA === pdfBytesA &&
    loadedSession.bytesB === pdfBytesB
      ? loadedSession
      : null;

  const pdfDocs = useMemo(
    () =>
      activeSession && activeSession.pdfA && activeSession.pdfB
        ? {
            pdfA: activeSession.pdfA,
            pdfB: activeSession.pdfB,
            totalPages: activeSession.totalPages,
            defaultPageWidth: activeSession.defaultPageWidth,
            defaultPageHeight: activeSession.defaultPageHeight,
            pageDimensions: activeSession.pageDimensions,
          }
        : null,
    [activeSession],
  );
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

  // Open both PDFs and eagerly probe initial page dimensions (pure metadata, ~3-6ms)
  // so every locked skeleton frame opens at its exact physical aspect ratio with zero shift.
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

        const totalPages = Math.max(pdfA.numPages, pdfB.numPages, 1);
        const probeCount = Math.min(totalPages, INITIAL_DIMENSION_PROBE_PAGES);
        const initialDimensions: Record<number, PageDimensions> = {};

        const probed = await Promise.all(
          Array.from({ length: probeCount }, (_, idx) =>
            probePageDimensions(pdfA, pdfB, pool, idx + 1).then((dims) => ({
              page: idx + 1,
              dims,
            })),
          ),
        );
        if (cancelled) return;

        for (const item of probed) {
          if (item.dims) {
            initialDimensions[item.page] = item.dims;
          }
        }

        const firstDims = initialDimensions[1];
        const defaultPageWidth = firstDims?.width ?? 595;
        const defaultPageHeight = firstDims?.height ?? 842;

        setLoadedSession({
          bytesA: pdfBytesA,
          bytesB: pdfBytesB,
          pdfA,
          pdfB,
          totalPages,
          defaultPageWidth,
          defaultPageHeight,
          pageDimensions: initialDimensions,
          error: null,
        });

        // Background metadata probe for remaining pages (>12) so deep landscape/mixed pages
        // also lock to exact dimensions before scrolling reaches them
        if (totalPages > probeCount) {
          const extraDims: Record<number, PageDimensions> = {};
          for (let p = probeCount + 1; p <= totalPages; p++) {
            if (cancelled) return;
            const dims = await probePageDimensions(pdfA, pdfB, pool, p);
            if (dims && (dims.width !== defaultPageWidth || dims.height !== defaultPageHeight)) {
              extraDims[p] = dims;
            }
            if (p % 10 === 0) {
              await new Promise<void>((r) => window.setTimeout(r, 0));
            }
          }
          if (!cancelled && Object.keys(extraDims).length > 0) {
            setLoadedSession((prev) => {
              if (!prev || prev.bytesA !== pdfBytesA || prev.bytesB !== pdfBytesB) return prev;
              return {
                ...prev,
                pageDimensions: { ...prev.pageDimensions, ...extraDims },
              };
            });
          }
        }
      } catch (err) {
        if (cancelled) return;
        setLoadedSession({
          bytesA: pdfBytesA,
          bytesB: pdfBytesB,
          pdfA: null,
          pdfB: null,
          totalPages: 0,
          defaultPageWidth: 595,
          defaultPageHeight: 842,
          pageDimensions: {},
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
  }, [pdfBytesA, pdfBytesB, pool]);

  const registerNode = useCallback((pageNumber: number, el: HTMLDivElement | null) => {
    if (el) pageNodesRef.current.set(pageNumber, el);
    else pageNodesRef.current.delete(pageNumber);
  }, []);

  // Capture topmost visible card as a scroll anchor so pruning identical pages above the viewport
  // never causes the user's current reading position to jump vertically.
  const captureScrollAnchor = useCallback(() => {
    const container = scrollContainerRef.current;
    if (!container) return;
    const containerTop = container.getBoundingClientRect().top;
    let bestPage = -1;
    let bestOffset = Number.POSITIVE_INFINITY;

    for (const [pageNum, node] of pageNodesRef.current.entries()) {
      const rect = node.getBoundingClientRect();
      // Pick first card whose bottom is visible inside container
      if (rect.bottom > containerTop + 20) {
        const dist = Math.abs(rect.top - containerTop);
        if (dist < bestOffset) {
          bestOffset = dist;
          bestPage = pageNum;
        }
      }
    }

    if (bestPage > 0) {
      const anchorNode = pageNodesRef.current.get(bestPage);
      if (anchorNode) {
        scrollAnchorRef.current = {
          pageNumber: bestPage,
          offsetTop: anchorNode.getBoundingClientRect().top - containerTop,
        };
      }
    }
  }, []);

  const handleDiffMeasured = useCallback(
    (pageNumber: number, hasDiff: boolean, regions: number) => {
      captureScrollAnchor();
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
    [pdfBytesA, pdfBytesB, captureScrollAnchor],
  );

  const pageNumbers = useMemo(
    () => buildPdfNavigablePages(pdfDocs?.totalPages ?? 0, onlyChangedPages, pageDiffMap),
    [pdfDocs?.totalPages, onlyChangedPages, pageDiffMap],
  );

  // Compensate scrollTop synchronously before paint if cards above the anchor changed size
  // (from zoom/layout mode transitions) or were pruned by "Hanya halaman berubah".
  useLayoutEffect(() => {
    const container = scrollContainerRef.current;
    const anchor = scrollAnchorRef.current;
    if (!container || !anchor || zoom <= 0 || !layoutMode) return;
    if (!pageNumbers.includes(anchor.pageNumber)) {
      scrollAnchorRef.current = null;
      return;
    }
    const node = pageNodesRef.current.get(anchor.pageNumber);
    if (!node) {
      scrollAnchorRef.current = null;
      return;
    }
    const currentOffsetTop = node.getBoundingClientRect().top - container.getBoundingClientRect().top;
    const delta = currentOffsetTop - anchor.offsetTop;
    if (Math.abs(delta) > 2) {
      container.scrollTop += delta;
    }
    scrollAnchorRef.current = null;
  }, [pageNumbers, zoom, layoutMode]);

  // Keep page stepper synchronized with user's vertical scroll position (rAF-throttled)
  useEffect(() => {
    const container = scrollContainerRef.current;
    if (!container) return;
    let rafId: number | null = null;

    const syncVisiblePage = () => {
      rafId = null;
      const containerTop = container.getBoundingClientRect().top;
      let bestPage = -1;
      let bestDist = Number.POSITIVE_INFINITY;

      for (const [pageNum, node] of pageNodesRef.current.entries()) {
        const rect = node.getBoundingClientRect();
        if (rect.bottom > containerTop + 40) {
          const dist = Math.abs(rect.top - containerTop);
          if (dist < bestDist) {
            bestDist = dist;
            bestPage = pageNum;
          }
        }
      }

      if (bestPage > 0) {
        setPageCursor((prev) =>
          prev.bytesA === pdfBytesA && prev.bytesB === pdfBytesB && prev.page === bestPage
            ? prev
            : { bytesA: pdfBytesA, bytesB: pdfBytesB, page: bestPage },
        );
      }
    };

    const onScroll = () => {
      if (rafId === null) {
        rafId = window.requestAnimationFrame(syncVisiblePage);
      }
    };

    container.addEventListener('scroll', onScroll, { passive: true });
    return () => {
      container.removeEventListener('scroll', onScroll);
      if (rafId !== null) {
        window.cancelAnimationFrame(rafId);
      }
    };
  }, [pdfBytesA, pdfBytesB]);

  const changedPagesCount = useMemo(
    () => Object.values(pageDiffMap).filter((v) => v.hasDiff).length,
    [pageDiffMap],
  );
  const measuredPagesCount = Object.keys(pageDiffMap).length;
  const totalPages = pdfDocs?.totalPages ?? 0;

  const effectiveCurrentPage = useMemo(
    () => resolveActiveNavigablePage(currentPage, pageNumbers),
    [currentPage, pageNumbers],
  );
  const prevTargetPage = useMemo(
    () => getAdjacentNavigablePage(effectiveCurrentPage, pageNumbers, -1),
    [effectiveCurrentPage, pageNumbers],
  );
  const nextTargetPage = useMemo(
    () => getAdjacentNavigablePage(effectiveCurrentPage, pageNumbers, 1),
    [effectiveCurrentPage, pageNumbers],
  );

  // When "Hanya halaman berubah" is active, quietly scan unmeasured pages at LOW priority
  // so visible page rendering always wins and identical off-screen pages are pruned cleanly.
  useEffect(() => {
    if (!onlyChangedPages || !pdfDocs) return;

    const controller = new AbortController();
    const { pdfA, pdfB, totalPages: total } = pdfDocs;

    const scanRemaining = async () => {
      for (let p = 1; p <= total; p++) {
        if (controller.signal.aborted) return;
        if (pool.summaryCache.has(p)) {
          const cached = pool.summaryCache.get(p)!;
          const hasA = p <= pdfA.numPages;
          const hasB = p <= pdfB.numPages;
          handleDiffMeasured(p, !hasA || !hasB || cached.hasDiff, cached.regions.length);
          continue;
        }
        try {
          const res = await measureSinglePageDiff(
            pdfA,
            pdfB,
            pool,
            p,
            controller.signal,
            PRIORITY_BG_SCAN,
          );
          if (controller.signal.aborted) return;
          handleDiffMeasured(p, res.hasDiff, res.regions);
          await new Promise<void>((resolve) => {
            window.setTimeout(resolve, 12);
          });
        } catch (err) {
          if (controller.signal.aborted || err instanceof RenderCancelledError) return;
          // Ignore transient per-page errors and keep scanning
        }
      }
    };

    void scanRemaining();

    return () => {
      controller.abort();
    };
  }, [onlyChangedPages, pdfDocs, pool, handleDiffMeasured]);

  const scrollToPage = useCallback(
    (targetPage: number) => {
      if (totalPages === 0) return;
      const clamped = Math.min(Math.max(targetPage, 1), totalPages);
      scrollAnchorRef.current = null;
      setPageCursor({ bytesA: pdfBytesA, bytesB: pdfBytesB, page: clamped });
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
    [totalPages, pdfBytesA, pdfBytesB],
  );

  const handleStepPage = useCallback(
    async (direction: -1 | 1) => {
      if (!pdfDocs) return;
      const fallbackTarget = direction === 1 ? nextTargetPage : prevTargetPage;
      if (fallbackTarget === null) return;

      if (!onlyChangedPages) {
        scrollToPage(fallbackTarget);
        return;
      }

      const controller = pool.startSeek();
      setIsSeekingChangedPage(true);

      try {
        const startPage = effectiveCurrentPage > 0 ? effectiveCurrentPage : currentPage;
        for (let p = startPage + direction; p >= 1 && p <= pdfDocs.totalPages; p += direction) {
          if (controller.signal.aborted) return;
          const known = pageDiffMap[p];
          if (known) {
            if (known.hasDiff) {
              scrollToPage(p);
              return;
            }
            continue;
          }

          const res = await measureSinglePageDiff(
            pdfDocs.pdfA,
            pdfDocs.pdfB,
            pool,
            p,
            controller.signal,
            PRIORITY_SEEK,
          );
          if (controller.signal.aborted) return;
          handleDiffMeasured(p, res.hasDiff, res.regions);
          if (res.hasDiff) {
            scrollToPage(p);
            return;
          }
        }
      } catch (err) {
        if (!(err instanceof RenderCancelledError) && !controller.signal.aborted) {
          scrollToPage(fallbackTarget);
        }
      } finally {
        if (pool.finishSeek(controller)) {
          setIsSeekingChangedPage(false);
        }
      }
    },
    [
      pdfDocs,
      onlyChangedPages,
      nextTargetPage,
      prevTargetPage,
      effectiveCurrentPage,
      currentPage,
      pageDiffMap,
      pool,
      handleDiffMeasured,
      scrollToPage,
    ],
  );

  const handleLayoutModeChange = useCallback(
    (nextMode: VisualLayoutMode) => {
      if (nextMode === layoutMode) return;
      captureScrollAnchor();
      setLayoutMode(nextMode);
    },
    [layoutMode, captureScrollAnchor],
  );

  const handleZoomStep = useCallback(
    (delta: -1 | 1) => {
      captureScrollAnchor();
      setZoomIdx((z) => Math.min(ZOOM_STEPS.length - 1, Math.max(0, z + delta)));
    },
    [captureScrollAnchor],
  );

  const handleToggleOnlyChangedPages = useCallback(
    (checked: boolean) => {
      pool.abortSeek();
      setIsSeekingChangedPage(false);
      captureScrollAnchor();
      setOnlyChangedPages(checked);
      if (checked && pdfDocs) {
        const nextNavigable = buildPdfNavigablePages(pdfDocs.totalPages, true, pageDiffMap);
        const snapped = resolveActiveNavigablePage(currentPage, nextNavigable);
        if (snapped > 0 && snapped !== currentPage) {
          scrollToPage(snapped);
        }
      }
    },
    [pool, pdfDocs, pageDiffMap, currentPage, scrollToPage, captureScrollAnchor],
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
              onClick={() => handleLayoutModeChange('side-by-side')}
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
              onClick={() => handleLayoutModeChange('overlay')}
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
              onChange={(e) => handleToggleOnlyChangedPages(e.target.checked)}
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
              onClick={() => handleZoomStep(-1)}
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
              onClick={() => handleZoomStep(1)}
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
              onClick={() => void handleStepPage(-1)}
              disabled={!pdfDocs || prevTargetPage === null || isSeekingChangedPage}
              aria-label={onlyChangedPages ? 'Halaman berubah sebelumnya' : 'Halaman sebelumnya'}
              title={
                prevTargetPage !== null
                  ? onlyChangedPages
                    ? `Halaman berubah sebelumnya (Hal. ${prevTargetPage})`
                    : `Halaman sebelumnya (Hal. ${prevTargetPage})`
                  : undefined
              }
              className="flex h-full items-center px-1.5 text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-35"
            >
              <ChevronLeft className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <span className="border-x border-slate-200 px-2.5 font-mono text-[11px] text-slate-700 tabular-nums whitespace-nowrap">
              {pdfDocs
                ? effectiveCurrentPage > 0
                  ? `Hal ${effectiveCurrentPage} / ${pdfDocs.totalPages}`
                  : `0 / ${pdfDocs.totalPages}`
                : 'Memuat...'}
            </span>
            <button
              type="button"
              onClick={() => void handleStepPage(1)}
              disabled={!pdfDocs || nextTargetPage === null || isSeekingChangedPage}
              aria-label={onlyChangedPages ? 'Halaman berubah berikutnya' : 'Halaman berikutnya'}
              title={
                nextTargetPage !== null
                  ? onlyChangedPages
                    ? `Halaman berubah berikutnya (Hal. ${nextTargetPage})`
                    : `Halaman berikutnya (Hal. ${nextTargetPage})`
                  : undefined
              }
              className="flex h-full items-center px-1.5 text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-35"
            >
              <ChevronRight className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
          </div>
        </div>
      </div>

      {/* Scrollable Rendered Pages Canvas Area */}
      <div
        ref={scrollContainerRef}
        className="diff-scroll flex-1 overflow-y-auto px-4 py-5 sm:px-6"
        style={{ overflowAnchor: 'none' }}
      >
        {loadError ? (
          <div className="mx-auto max-w-xl rounded-lg border border-rose-200 bg-rose-50 p-5 text-center text-xs text-rose-800">
            {loadError}
          </div>
        ) : !pdfDocs ? (
          <div className="mx-auto max-w-[1360px] space-y-5">
            <div className="flex items-center justify-between px-1 text-xs text-slate-500">
              <span className="inline-flex items-center gap-2 font-medium text-slate-700">
                <span className="h-3.5 w-3.5 animate-spin rounded-full border-2 border-slate-300 border-t-slate-900" />
                Membaca dimensi dan struktur halaman PDF…
              </span>
              <span className="font-mono text-[11px] text-slate-400">Menyiapkan kerangka</span>
            </div>
            <div className="rounded-lg border border-slate-200 bg-white/95 p-4 shadow-2xs">
              <div className="mb-3 flex items-center justify-between border-b border-slate-100 pb-2.5">
                <div className="h-3.5 w-28 animate-pulse rounded bg-slate-200" />
                <div className="h-3 w-36 animate-pulse rounded bg-slate-100" />
              </div>
              <div className="grid grid-cols-1 gap-4 xl:grid-cols-2">
                {[0, 1].map((idx) => (
                  <div key={idx} className="flex flex-col items-center">
                    <LockedSheetSkeleton
                      pageNumber={1}
                      widthPx={Math.round(595 * zoom)}
                      aspectRatio="595 / 842"
                      isActive={true}
                      label="Membuka dokumen PDF…"
                    />
                  </div>
                ))}
              </div>
            </div>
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
              onClick={() => handleToggleOnlyChangedPages(false)}
              className="mt-4 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-50"
            >
              Tampilkan Semua Halaman
            </button>
          </div>
        ) : (
          <div className="mx-auto max-w-[1360px] space-y-5">
            {/* Persistent summary bar — never pops in late or shifts page cards downward */}
            <div className="flex flex-wrap items-center justify-between gap-2 px-1 text-xs text-slate-600 tabular-nums">
              <span>
                {docAName} ({pdfDocs.pdfA.numPages} hal.) vs {docBName} ({pdfDocs.pdfB.numPages}{' '}
                hal.)
              </span>
              <span className="inline-flex items-center gap-2">
                {(measuredPagesCount === 0 || isSeekingChangedPage) && (
                  <span className="h-3 w-3 animate-spin rounded-full border-2 border-slate-300 border-t-slate-800" />
                )}
                {measuredPagesCount > 0
                  ? `${changedPagesCount} dari ${pdfDocs.totalPages} halaman memiliki perbedaan visual`
                  : 'Menganalisis perbedaan visual halaman…'}
              </span>
            </div>

            {pageNumbers.map((pageNumber) => (
              <PdfPageComparisonCard
                key={pageNumber}
                pageNumber={pageNumber}
                totalPages={pdfDocs.totalPages}
                pdfA={pdfDocs.pdfA}
                pdfB={pdfDocs.pdfB}
                pool={pool}
                docAName={docAName}
                docBName={docBName}
                zoom={zoom}
                knownDimensions={pdfDocs.pageDimensions[pageNumber]}
                defaultPageWidth={pdfDocs.defaultPageWidth}
                defaultPageHeight={pdfDocs.defaultPageHeight}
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
