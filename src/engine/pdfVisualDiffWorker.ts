/// <reference lib="webworker" />

import {
  computePagePixelDiff,
  type PagePixelDiffOptions,
  type VisualDiffRegion,
} from '../utils/pdfVisualDiff';

export interface VisualDiffWorkerRequest {
  id: number;
  oldBuffer: ArrayBuffer | null;
  newBuffer: ArrayBuffer | null;
  oldWidth: number;
  oldHeight: number;
  newWidth: number;
  newHeight: number;
  options?: PagePixelDiffOptions;
}

export type VisualDiffWorkerResponse =
  | {
      id: number;
      ok: true;
      width: number;
      height: number;
      diffBuffer: ArrayBuffer;
      changedPixelCount: number;
      totalPixelCount: number;
      changedPercent: number;
      hasDiff: boolean;
      regions: VisualDiffRegion[];
    }
  | {
      id: number;
      ok: false;
      error: string;
    };

const workerSelf: DedicatedWorkerGlobalScope = self as unknown as DedicatedWorkerGlobalScope;

workerSelf.onmessage = (event: MessageEvent<VisualDiffWorkerRequest>) => {
  const req = event.data;
  try {
    const oldData = req.oldBuffer ? new Uint8ClampedArray(req.oldBuffer) : null;
    const newData = req.newBuffer ? new Uint8ClampedArray(req.newBuffer) : null;

    const result = computePagePixelDiff(
      oldData,
      newData,
      req.oldWidth,
      req.oldHeight,
      req.newWidth,
      req.newHeight,
      req.options,
    );

    const diffBuffer = result.diffPixels.buffer as ArrayBuffer;
    const response: VisualDiffWorkerResponse = {
      id: req.id,
      ok: true,
      width: result.width,
      height: result.height,
      diffBuffer,
      changedPixelCount: result.changedPixelCount,
      totalPixelCount: result.totalPixelCount,
      changedPercent: result.changedPercent,
      hasDiff: result.hasDiff,
      regions: result.regions,
    };

    workerSelf.postMessage(response, diffBuffer.byteLength > 0 ? [diffBuffer] : []);
  } catch (err) {
    const response: VisualDiffWorkerResponse = {
      id: req.id,
      ok: false,
      error:
        err instanceof Error
          ? err.message
          : 'Gagal menghitung perbandingan piksel halaman PDF di background worker.',
    };
    workerSelf.postMessage(response);
  }
};
