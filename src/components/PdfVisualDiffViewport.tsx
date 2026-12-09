import React, { useCallback, useEffect, useMemo, useRef, useState, useTransition } from 'react';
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
import { computePagePixelDiffAsync } from '../engine/pdfVisualDiffService';
import {
  CancelableRenderQueue,
  LruResourceCache,
  RenderCancelledError,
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

interface PageDiffSummary {
  baseWidth: number;
  baseHeight: number;
  hasDiff: boolean;
  changedPercent: number;
  regions: VisualDiffRegion[];
}

interface RenderedBitmapSnapshot {
  /** Logical CSS width at scale=1.0 (or display scale for sheets) */
  width: number;
  height: number;
  pixelWidth: number;
  pixelHeight: number;
  bitmap: ImageBitmap | null;
  fallbackCanvas: HTMLCanvasElement | null;
}

interface PdfVisualResourcePool {
  queue: CancelableRenderQueue;
  summaryCache: Map<number, PageDiffSummary>;
  overlayCache: LruResourceCache<number, RenderedBitmapSnapshot>;
  sheetCache: LruResourceCache<string, RenderedBitmapSnapshot>;
  startSeek: () => AbortController;
  abortSeek: () => void;
  finishSeek: (controller: AbortController) => boolean;
  dispose: () => void;
}

interface PageCardVisualState {
  status: 'idle' | 'rendering' | 'ready' | 'error';
  sheetA: RenderedBitmapSnapshot | null;
  sheetB: RenderedBitmapSnapshot | null;
  overlay: RenderedBitmapSnapshot | null;
  summary: PageDiffSummary | null;
  error?: string;
}

const ZOOM_STEPS = [0.75, 1, 1.25, 1.5] as const;
/** Crisp, fast fixed scale used for pixel diffing & overlay rendering (zoom-independent) */
const ANALYSIS_SCALE = 1.2;
const MAX_OVERLAY_CACHE_PAGES = 10;
const MAX_SHEET_CACHE_ENTRIES = 12;

function closeSnapshot(snap: RenderedBitmapSnapshot): void {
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
    closeSnapshot,
  );
  const sheetCache = new LruResourceCache<string, RenderedBitmapSnapshot>(
    MAX_SHEET_CACHE_ENTRIES,
    closeSnapshot,
  );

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
    startSeek,
    abortSeek,
    finishSeek,
    dispose: () => {
      abortSeek();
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
    };
  }
  return {
    width: cssWidth,
    height: cssHeight,
    pixelWidth,
    pixelHeight,
    bitmap: null,
    fallbackCanvas: canvas,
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
  };
}

async function renderPdfPageCanvas(
  pdfDoc: PDFDocumentProxy,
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

  const page = await pdfDoc.getPage(pageNumber);
  try {
    if (signal.aborted) {
      throw new RenderCancelledError();
    }

    const baseViewport = page.getViewport({ scale: 1.0 });
    const renderViewport = page.getViewport({ scale: renderScale });

    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.floor(renderViewport.width));
    canvas.height = Math.max(1, Math.floor(renderViewport.height));
    const ctx = canvas.getContext('2d', { alpha: false, willReadFrequently: true });
    if (!ctx) {
      throw new Error('Konteks Canvas 2D tidak tersedia pada peramban ini.');
    }

    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    const renderTask = page.render({
      canvas,
      canvasContext: ctx,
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
  } finally {
    page.cleanup();
  }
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
 * Lightweight, cancelable single-page visual diff measurement used when
 * "Hanya halaman berubah" is active so off-screen pages are classified accurately
 * and page stepper buttons always jump directly to the next/previous changed page.
 */
async function measureSinglePageDiff(
  pdfA: PDFDocumentProxy,
  pdfB: PDFDocumentProxy,
  pool: PdfVisualResourcePool,
  pageNumber: number,
  signal: AbortSignal,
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

  const [resA, resB] = await Promise.all([
    renderPdfPageCanvas(pdfA, pageNumber, ANALYSIS_SCALE, signal),
    renderPdfPageCanvas(pdfB, pageNumber, ANALYSIS_SCALE, signal),
  ]);

  const baseWidth = Math.max(resA.baseWidth, resB.baseWidth, 595);
  const baseHeight = Math.max(resA.baseHeight, resB.baseHeight, 842);

  const imgA = extractAnalysisImageData(resA.canvas, resA.baseWidth, resA.baseHeight);
  const imgB = extractAnalysisImageData(resB.canvas, resB.baseWidth, resB.baseHeight);

  resA.canvas.width = 0;
  resA.canvas.height = 0;
  resB.canvas.width = 0;
  resB.canvas.height = 0;

  if (signal.aborted) {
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

  return { hasDiff: summary.hasDiff, regions: summary.regions.length };
}

/**
 * Zero-PNG-encoding canvas presenter: blits GPU-backed ImageBitmap directly onto
 * the visible `<canvas>` element in < 0.3 ms without main-thread toDataURL() stalls.
 */
const DirectBitmapCanvas: React.FC<{
  snapshot: RenderedBitmapSnapshot;
  ariaLabel: string;
}> = ({ snapshot, ariaLabel }) => {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);

  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    canvas.width = snapshot.pixelWidth;
    canvas.height = snapshot.pixelHeight;
    const ctx = canvas.getContext('2d', { alpha: false });
    if (!ctx) return;

    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    if (snapshot.bitmap) {
      try {
        ctx.drawImage(snapshot.bitmap, 0, 0, canvas.width, canvas.height);
      } catch {
        // Bitmap may have been evicted while component was unmounting
      }
    } else if (snapshot.fallbackCanvas) {
      ctx.drawImage(snapshot.fallbackCanvas, 0, 0, canvas.width, canvas.height);
    }

    return () => {
      canvas.width = 0;
      canvas.height = 0;
    };
  }, [snapshot]);

  return (
    <canvas
      ref={canvasRef}
      role="img"
      aria-label={ariaLabel}
      style={{ aspectRatio: `${snapshot.width} / ${snapshot.height}` }}
      className="block h-auto w-full select-none bg-white"
    />
  );
};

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
  defaultPageWidth,
  defaultPageHeight,
  layoutMode,
  showHighlights,
  onDiffMeasured,
  registerNode,
}) => {
  const cardRef = useRef<HTMLDivElement | null>(null);
  const [isNearViewport, setIsNearViewport] = useState(pageNumber <= 2);
  const [state, setState] = useState<PageCardVisualState>(() => ({
    status: 'idle',
    sheetA: null,
    sheetB: null,
    overlay: null,
    summary: pool.summaryCache.get(pageNumber) ?? null,
  }));

  const hasA = pageNumber <= pdfA.numPages;
  const hasB = pageNumber <= pdfB.numPages;

  useEffect(() => {
    const node = cardRef.current;
    registerNode(pageNumber, node);
    return () => registerNode(pageNumber, null);
  }, [pageNumber, registerNode]);

  // Track BOTH entering and leaving viewport so far-offscreen pages release canvas backing stores
  useEffect(() => {
    const node = cardRef.current;
    if (!node || typeof IntersectionObserver === 'undefined') {
      setIsNearViewport(true);
      return;
    }
    const observer = new IntersectionObserver(
      (entries) => {
        const intersecting = entries.some((e) => e.isIntersecting);
        setIsNearViewport(intersecting);
      },
      { rootMargin: '650px 0px' },
    );
    observer.observe(node);
    return () => observer.disconnect();
  }, []);

  const sheetKeyA = `A:${pageNumber}:${zoom}`;
  const sheetKeyB = `B:${pageNumber}:${zoom}`;

  // Pure render-time reads from cache avoid extra render cascades when switching modes or zooming
  const cachedSummary = pool.summaryCache.get(pageNumber) ?? state.summary;
  const cachedOverlay = pool.overlayCache.peek(pageNumber) ?? state.overlay;
  const cachedSheetA = hasA ? (pool.sheetCache.peek(sheetKeyA) ?? null) : null;
  const cachedSheetB = hasB ? (pool.sheetCache.peek(sheetKeyB) ?? null) : null;

  useEffect(() => {
    if (!isNearViewport) return;

    const existingSummary = pool.summaryCache.get(pageNumber) ?? null;

    // Fast path 1: Overlay mode with cached overlay & summary -> ZERO work, instant paint!
    // Changing zoom in Overlay mode hits this branch immediately (0 ms).
    if (layoutMode === 'overlay') {
      const existingOverlay = pool.overlayCache.get(pageNumber) ?? null;
      if (existingOverlay && existingSummary) {
        onDiffMeasured(
          pageNumber,
          !hasA || !hasB || existingSummary.hasDiff,
          existingSummary.regions.length,
        );
        return;
      }
    }

    // Fast path 2: Side-by-side mode with cached zoomed sheets & summary -> instant paint!
    if (layoutMode === 'side-by-side') {
      const existingA = hasA ? (pool.sheetCache.get(sheetKeyA) ?? null) : null;
      const existingB = hasB ? (pool.sheetCache.get(sheetKeyB) ?? null) : null;
      if ((!hasA || existingA) && (!hasB || existingB) && existingSummary) {
        onDiffMeasured(
          pageNumber,
          !hasA || !hasB || existingSummary.hasDiff,
          existingSummary.regions.length,
        );
        return;
      }
    }

    let disposed = false;

    const { promise, cancel } = pool.queue.enqueue(async (signal) => {
      if (layoutMode === 'overlay') {
        // OVERLAY FAST PATH:
        // Render directly at fixed ANALYSIS_SCALE (never high-DPR 3x!) and skip
        // allocating side-by-side sheet snapshots entirely.
        const [resA, resB] = await Promise.all([
          hasA ? renderPdfPageCanvas(pdfA, pageNumber, ANALYSIS_SCALE, signal) : Promise.resolve(null),
          hasB ? renderPdfPageCanvas(pdfB, pageNumber, ANALYSIS_SCALE, signal) : Promise.resolve(null),
        ]);

        const baseWidth = Math.max(resA?.baseWidth ?? 0, resB?.baseWidth ?? 0, 595);
        const baseHeight = Math.max(resA?.baseHeight ?? 0, resB?.baseHeight ?? 0, 842);

        const imgA = resA
          ? extractAnalysisImageData(resA.canvas, resA.baseWidth, resA.baseHeight)
          : null;
        const imgB = resB
          ? extractAnalysisImageData(resB.canvas, resB.baseWidth, resB.baseHeight)
          : null;

        // Release temporary render canvases immediately before worker computation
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

        // Off-main-thread Web Worker pixel diff with zero-copy Transferable buffers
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
          closeSnapshot(overlaySnap);
          throw new RenderCancelledError();
        }
        pool.overlayCache.set(pageNumber, overlaySnap);

        return {
          sheetA: null,
          sheetB: null,
          overlay: overlaySnap,
          summary,
        };
      }

      // SIDE-BY-SIDE PATH:
      // Cap DPR at 1.75 for crisp text without 4x memory overhead.
      const dpr = typeof window !== 'undefined' ? Math.min(window.devicePixelRatio || 1, 1.75) : 1;
      const renderScale = zoom * dpr;

      const existingA = hasA ? (pool.sheetCache.get(sheetKeyA) ?? null) : null;
      const existingB = hasB ? (pool.sheetCache.get(sheetKeyB) ?? null) : null;
      const needDiff = !pool.summaryCache.has(pageNumber);

      // Render only missing sheets (or render if we still need pixels to compute the initial diff)
      const [rawA, rawB] = await Promise.all([
        hasA && (!existingA || needDiff)
          ? renderPdfPageCanvas(pdfA, pageNumber, renderScale, signal)
          : Promise.resolve(null),
        hasB && (!existingB || needDiff)
          ? renderPdfPageCanvas(pdfB, pageNumber, renderScale, signal)
          : Promise.resolve(null),
      ]);

      let summary = pool.summaryCache.get(pageNumber) ?? null;
      let overlaySnap = pool.overlayCache.get(pageNumber) ?? null;

      if (!summary) {
        const baseWidth = Math.max(rawA?.baseWidth ?? 0, rawB?.baseWidth ?? 0, 595);
        const baseHeight = Math.max(rawA?.baseHeight ?? 0, rawB?.baseHeight ?? 0, 842);

        const imgA = rawA
          ? extractAnalysisImageData(rawA.canvas, rawA.baseWidth, rawA.baseHeight)
          : null;
        const imgB = rawB
          ? extractAnalysisImageData(rawB.canvas, rawB.baseWidth, rawB.baseHeight)
          : null;

        // Compute regions off-main-thread. Skip generating overlay pixels while in
        // side-by-side mode so we don't pay overlay allocation/bitmap cost unless user opens Overlay.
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

      let finalSheetA = existingA;
      if (!finalSheetA && rawA) {
        finalSheetA = await canvasToSnapshot(
          rawA.canvas,
          Math.round(rawA.baseWidth * zoom),
          Math.round(rawA.baseHeight * zoom),
        );
        if (signal.aborted) {
          closeSnapshot(finalSheetA);
          throw new RenderCancelledError();
        }
        pool.sheetCache.set(sheetKeyA, finalSheetA);
      } else if (rawA) {
        rawA.canvas.width = 0;
        rawA.canvas.height = 0;
      }

      let finalSheetB = existingB;
      if (!finalSheetB && rawB) {
        finalSheetB = await canvasToSnapshot(
          rawB.canvas,
          Math.round(rawB.baseWidth * zoom),
          Math.round(rawB.baseHeight * zoom),
        );
        if (signal.aborted) {
          closeSnapshot(finalSheetB);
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
        overlay: overlaySnap,
        summary,
      };
    });

    promise.then(
      (res) => {
        if (disposed) return;
        setState({
          status: 'ready',
          sheetA: res.sheetA,
          sheetB: res.sheetB,
          overlay: res.overlay,
          summary: res.summary,
        });
        onDiffMeasured(pageNumber, !hasA || !hasB || res.summary.hasDiff, res.summary.regions.length);
      },
      (err) => {
        if (disposed || err instanceof RenderCancelledError) return;
        setState((prev) => ({
          ...prev,
          status: 'error',
          error: err instanceof Error ? err.message : 'Gagal merender halaman PDF.',
        }));
      },
    );

    return () => {
      disposed = true;
      cancel();
    };
  }, [
    isNearViewport,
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
  ]);

  const statusText = useMemo(() => {
    if (!hasA && hasB) {
      return { text: 'Halaman baru (hanya di Revisi)', tone: 'text-emerald-700' };
    }
    if (hasA && !hasB) {
      return { text: 'Halaman dihapus (hanya di Asli)', tone: 'text-rose-700' };
    }
    if (!cachedSummary) {
      return { text: 'Merender halaman...', tone: 'text-slate-500' };
    }
    if (!cachedSummary.hasDiff) {
      return { text: 'Identik secara visual', tone: 'text-emerald-700' };
    }
    return {
      text: `Berubah · ${cachedSummary.regions.length} area (${cachedSummary.changedPercent.toLocaleString('id-ID')}% piksel)`,
      tone: 'text-amber-700',
    };
  }, [hasA, hasB, cachedSummary]);

  const pageBaseWidth = cachedSummary?.baseWidth ?? defaultPageWidth;
  const pageBaseHeight = cachedSummary?.baseHeight ?? defaultPageHeight;
  const displaySheetWidth = Math.round(pageBaseWidth * zoom);
  const pageAspectRatio = `${pageBaseWidth} / ${pageBaseHeight}`;

  const renderPageSheet = (side: 'A' | 'B', snap: RenderedBitmapSnapshot | null, exists: boolean) => {
    const label = side === 'A' ? `Dokumen Asli (A) — ${docAName}` : `Dokumen Revisi (B) — ${docBName}`;
    const activeSnap = snap && (snap.bitmap || snap.fallbackCanvas) ? snap : null;
    return (
      <div className="flex min-w-0 flex-1 flex-col items-center">
        <div
          className="mb-1.5 flex w-full items-center justify-between px-1 text-[11px] text-slate-500"
          style={{ maxWidth: `${displaySheetWidth}px` }}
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
            style={{ width: `${displaySheetWidth}px`, maxWidth: '100%', aspectRatio: pageAspectRatio }}
          >
            Halaman {pageNumber} tidak terdapat pada {side === 'A' ? 'Dokumen Asli' : 'Dokumen Revisi'}.
          </div>
        ) : state.status === 'error' ? (
          <div className="flex min-h-[260px] w-full max-w-[595px] items-center justify-center rounded-md border border-rose-200 bg-rose-50 px-6 text-center text-xs text-rose-700">
            {state.error}
          </div>
        ) : !isNearViewport || !activeSnap ? (
          <div
            className="flex w-full flex-col items-center justify-center rounded border border-slate-200 bg-white text-xs text-slate-500 shadow-xs"
            style={{ width: `${displaySheetWidth}px`, maxWidth: '100%', aspectRatio: pageAspectRatio }}
          >
            {isNearViewport ? (
              <>
                <span className="h-5 w-5 animate-spin rounded-full border-2 border-slate-300 border-t-slate-900" />
                <span className="mt-2.5">Merender halaman {pageNumber}…</span>
              </>
            ) : (
              <span className="text-slate-400">Halaman {pageNumber} — siap dirender</span>
            )}
          </div>
        ) : (
          <div
            className="relative overflow-hidden rounded border border-slate-200 bg-white shadow-xs"
            style={{ width: `${activeSnap.width}px`, maxWidth: '100%' }}
          >
            <DirectBitmapCanvas
              snapshot={activeSnap}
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
          </div>
        )}
      </div>
    );
  };

  const activeOverlaySnap =
    cachedOverlay && (cachedOverlay.bitmap || cachedOverlay.fallbackCanvas) ? cachedOverlay : null;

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
          {renderPageSheet('A', cachedSheetA, hasA)}
          {renderPageSheet('B', cachedSheetB, hasB)}
        </div>
      ) : (
        <div className="flex flex-col items-center">
          {state.status === 'error' ? (
            <div className="flex min-h-[260px] w-full max-w-[595px] items-center justify-center rounded-md border border-rose-200 bg-rose-50 px-6 text-center text-xs text-rose-700">
              {state.error}
            </div>
          ) : !isNearViewport || !activeOverlaySnap ? (
            <div
              className="flex w-full flex-col items-center justify-center rounded border border-slate-200 bg-white text-xs text-slate-500 shadow-xs"
              style={{ width: `${displaySheetWidth}px`, maxWidth: '100%', aspectRatio: pageAspectRatio }}
            >
              {isNearViewport ? (
                <>
                  <span className="h-5 w-5 animate-spin rounded-full border-2 border-slate-300 border-t-slate-900" />
                  <span className="mt-2.5">Menyusun overlay visual halaman {pageNumber}…</span>
                </>
              ) : (
                <span className="text-slate-400">Overlay halaman {pageNumber} — siap dirender</span>
              )}
            </div>
          ) : (
            <div
              className="overflow-hidden rounded border border-slate-200 bg-white shadow-xs"
              style={{ width: `${displaySheetWidth}px`, maxWidth: '100%' }}
            >
              <DirectBitmapCanvas
                snapshot={activeOverlaySnap}
                ariaLabel={`Overlay perbedaan visual halaman ${pageNumber}`}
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
    defaultPageWidth: number;
    defaultPageHeight: number;
    error: string | null;
  } | null>(null);

  const [layoutMode, setLayoutMode] = useState<VisualLayoutMode>('side-by-side');
  const [showHighlights, setShowHighlights] = useState(true);
  const [onlyChangedPages, setOnlyChangedPages] = useState(false);
  const [zoomIdx, setZoomIdx] = useState(1); // 100%
  const [isTransitionPending, startTransition] = useTransition();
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

  // Per-document-pair resource pool (LRU bitmap cache + cancelable concurrency queue)
  const pool = useMemo(() => createResourcePool(pdfBytesA, pdfBytesB), [pdfBytesA, pdfBytesB]);

  useEffect(() => {
    return () => {
      pool.dispose();
    };
  }, [pool]);

  const [isSeekingChangedPage, setIsSeekingChangedPage] = useState(false);
  const pageNodesRef = useRef<Map<number, HTMLDivElement>>(new Map());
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

        // Read page 1 natural dimensions immediately (<2ms) so all page placeholders reserve
        // exact PDF sheet aspect ratios and never jump vertically when canvases finish rendering.
        let defaultPageWidth = 595;
        let defaultPageHeight = 842;
        try {
          const sampleDoc = pdfB.numPages > 0 ? pdfB : pdfA;
          if (sampleDoc.numPages > 0) {
            const firstPage = await sampleDoc.getPage(1);
            const vp = firstPage.getViewport({ scale: 1.0 });
            if (vp.width > 50 && vp.height > 50) {
              defaultPageWidth = Math.round(vp.width);
              defaultPageHeight = Math.round(vp.height);
            }
            firstPage.cleanup();
          }
        } catch {
          // Fall back to standard A4 dimensions
        }
        if (cancelled) return;

        setLoadedSession({
          bytesA: pdfBytesA,
          bytesB: pdfBytesB,
          pdfA,
          pdfB,
          totalPages: Math.max(pdfA.numPages, pdfB.numPages, 1),
          defaultPageWidth,
          defaultPageHeight,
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
          defaultPageWidth: 595,
          defaultPageHeight: 842,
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

  const pageNumbers = useMemo(
    () => buildPdfNavigablePages(pdfDocs?.totalPages ?? 0, onlyChangedPages, pageDiffMap),
    [pdfDocs?.totalPages, onlyChangedPages, pageDiffMap],
  );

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

  // When "Hanya halaman berubah" is active, quietly scan unmeasured pages in the background
  // so identical off-screen pages are pruned and the page stepper knows exact changed pages.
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
          const res = await measureSinglePageDiff(pdfA, pdfB, pool, p, controller.signal);
          if (controller.signal.aborted) return;
          handleDiffMeasured(p, res.hasDiff, res.regions);
          // Yield to keep scrolling & UI interactions responsive
          await new Promise<void>((resolve) => {
            window.setTimeout(resolve, 0);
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

      // Standard sequential mode: jump directly to adjacent page
      if (!onlyChangedPages) {
        scrollToPage(fallbackTarget);
        return;
      }

      // Changed-pages-only mode: guarantee we land strictly on a page that truly changed,
      // even if off-screen pages haven't finished background scanning yet.
      const controller = pool.startSeek();
      setIsSeekingChangedPage(true);

      try {
        const startPage = effectiveCurrentPage > 0 ? effectiveCurrentPage : currentPage;
        for (
          let p = startPage + direction;
          p >= 1 && p <= pdfDocs.totalPages;
          p += direction
        ) {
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

  const handleToggleOnlyChangedPages = useCallback(
    (checked: boolean) => {
      pool.abortSeek();
      setIsSeekingChangedPage(false);
      startTransition(() => setOnlyChangedPages(checked));
      if (checked && pdfDocs) {
        const nextNavigable = buildPdfNavigablePages(pdfDocs.totalPages, true, pageDiffMap);
        const snapped = resolveActiveNavigablePage(currentPage, nextNavigable);
        if (snapped > 0 && snapped !== currentPage) {
          scrollToPage(snapped);
        }
      }
    },
    [pool, pdfDocs, pageDiffMap, currentPage, scrollToPage],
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
              onClick={() => startTransition(() => setLayoutMode('side-by-side'))}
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
              onClick={() => startTransition(() => setLayoutMode('overlay'))}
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
          <div
            className={`mx-auto max-w-[1360px] space-y-5 transition-opacity duration-150 ${
              isTransitionPending ? 'opacity-65' : 'opacity-100'
            }`}
          >
            {/* Persistent summary bar — never pops in late or shifts page cards downward */}
            <div className="flex flex-wrap items-center justify-between gap-2 px-1 text-xs text-slate-600 tabular-nums">
              <span>
                {docAName} ({pdfDocs.pdfA.numPages} hal.) vs {docBName} ({pdfDocs.pdfB.numPages}{' '}
                hal.)
              </span>
              <span className="inline-flex items-center gap-2">
                {(isTransitionPending || measuredPagesCount === 0) && (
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
