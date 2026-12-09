import {
  computePagePixelDiff,
  type PagePixelDiffOptions,
  type PageVisualDiffResult,
} from '../utils/pdfVisualDiff';
import type {
  VisualDiffWorkerRequest,
  VisualDiffWorkerResponse,
} from './pdfVisualDiffWorker';

interface PendingVisualTask {
  resolve: (result: PageVisualDiffResult) => void;
  reject: (err: Error) => void;
  fallback: () => PageVisualDiffResult;
}

let workerInstance: Worker | null = null;
let workerFailed = false;
let nextRequestId = 1;
const pending = new Map<number, PendingVisualTask>();

function failWorkerAndFallback(): void {
  workerFailed = true;
  workerInstance?.terminate();
  workerInstance = null;

  const tasks = Array.from(pending.values());
  pending.clear();

  for (const task of tasks) {
    try {
      task.resolve(task.fallback());
    } catch (err) {
      task.reject(
        err instanceof Error ? err : new Error('Gagal membandingkan piksel halaman PDF.'),
      );
    }
  }
}

function getVisualWorker(): Worker | null {
  if (workerFailed || typeof Worker === 'undefined') return null;
  if (!workerInstance) {
    try {
      workerInstance = new Worker(new URL('./pdfVisualDiffWorker.ts', import.meta.url), {
        type: 'module',
      });
      workerInstance.onmessage = (event: MessageEvent<VisualDiffWorkerResponse>) => {
        const res = event.data;
        const task = pending.get(res.id);
        if (!task) return;
        pending.delete(res.id);
        if (res.ok) {
          task.resolve({
            width: res.width,
            height: res.height,
            diffPixels: new Uint8ClampedArray(res.diffBuffer),
            changedPixelCount: res.changedPixelCount,
            totalPixelCount: res.totalPixelCount,
            changedPercent: res.changedPercent,
            hasDiff: res.hasDiff,
            regions: res.regions,
          });
        } else {
          task.reject(new Error(res.error));
        }
      };
      workerInstance.onerror = () => {
        failWorkerAndFallback();
      };
      workerInstance.onmessageerror = () => {
        failWorkerAndFallback();
      };
    } catch {
      workerFailed = true;
      return null;
    }
  }
  return workerInstance;
}

/**
 * Runs `computePagePixelDiff` in a dedicated Web Worker using zero-copy Transferable
 * ArrayBuffers so heavy PDF overlay comparisons never block the UI thread.
 *
 * NOTE: After calling this function, `oldData` and `newData` buffers may be detached
 * (transferred to the worker) and must not be read again by the caller.
 */
export async function computePagePixelDiffAsync(
  oldData: Uint8ClampedArray | null,
  newData: Uint8ClampedArray | null,
  oldWidth: number,
  oldHeight: number,
  newWidth: number,
  newHeight: number,
  options: PagePixelDiffOptions = {},
): Promise<PageVisualDiffResult> {
  const worker = getVisualWorker();
  if (!worker) {
    // Graceful main-thread fallback (yield one macrotask tick so UI stays responsive)
    await new Promise((r) => setTimeout(r, 0));
    return computePagePixelDiff(
      oldData,
      newData,
      oldWidth,
      oldHeight,
      newWidth,
      newHeight,
      options,
    );
  }

  // Extract tightly-sized ArrayBuffers for safe zero-copy transfer
  const oldBuf =
    oldData === null
      ? null
      : oldData.byteOffset === 0 && oldData.byteLength === oldData.buffer.byteLength
        ? (oldData.buffer as ArrayBuffer)
        : (oldData.slice().buffer as ArrayBuffer);

  const newBuf =
    newData === null
      ? null
      : newData.byteOffset === 0 && newData.byteLength === newData.buffer.byteLength
        ? (newData.buffer as ArrayBuffer)
        : (newData.slice().buffer as ArrayBuffer);

  const id = nextRequestId++;
  const transferList: Transferable[] = [];
  if (oldBuf) transferList.push(oldBuf);
  if (newBuf && newBuf !== oldBuf) transferList.push(newBuf);

  return new Promise<PageVisualDiffResult>((resolve, reject) => {
    pending.set(id, {
      resolve,
      reject,
      fallback: () =>
        computePagePixelDiff(
          oldBuf && oldBuf.byteLength > 0 ? new Uint8ClampedArray(oldBuf) : null,
          newBuf && newBuf.byteLength > 0 ? new Uint8ClampedArray(newBuf) : null,
          oldWidth,
          oldHeight,
          newWidth,
          newHeight,
          options,
        ),
    });

    const req: VisualDiffWorkerRequest = {
      id,
      oldBuffer: oldBuf,
      newBuffer: newBuf,
      oldWidth,
      oldHeight,
      newWidth,
      newHeight,
      options,
    };

    try {
      worker.postMessage(req, transferList);
    } catch {
      pending.delete(id);
      failWorkerAndFallback();
    }
  });
}
