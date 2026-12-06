import { computeDocumentDiff } from './diffAlgorithm';
import { parseDocxBuffer } from './docxParser';
import type {
  DiffOptions,
  DiffResult,
  DocBlock,
  DocumentFormat,
  ParsedDocument,
} from '../types/diff';
import type { WorkerRequest, WorkerResponse } from './diffWorker';

type PendingTask = {
  resolve: (value: ParsedDocument | DiffResult) => void;
  reject: (reason: Error) => void;
  fallback: () => ParsedDocument | DiffResult;
  timer: ReturnType<typeof setTimeout>;
};

export const WORKER_TIMEOUT_MS = 45_000;

let workerInstance: Worker | null = null;
let workerFailed = false;
let nextRequestId = 1;
const pending = new Map<number, PendingTask>();

/** Resets worker singleton state (used in automated tests). */
export function resetDiffWorkerState(): void {
  workerInstance?.terminate();
  workerInstance = null;
  workerFailed = false;
  for (const task of pending.values()) {
    clearTimeout(task.timer);
  }
  pending.clear();
}

function failWorkerAndFallback(): void {
  workerFailed = true;
  workerInstance?.terminate();
  workerInstance = null;

  const tasks = Array.from(pending.values());
  pending.clear();

  for (const task of tasks) {
    clearTimeout(task.timer);
    try {
      task.resolve(task.fallback());
    } catch (err) {
      task.reject(err instanceof Error ? err : new Error('Gagal memproses dokumen secara lokal.'));
    }
  }
}

function getWorker(): Worker | null {
  if (workerFailed || typeof Worker === 'undefined') return null;
  if (!workerInstance) {
    try {
      workerInstance = new Worker(new URL('./diffWorker.ts', import.meta.url), {
        type: 'module',
      });
      workerInstance.onmessage = (event: MessageEvent<WorkerResponse>) => {
        const res = event.data;
        const task = pending.get(res.id);
        if (!task) return;
        clearTimeout(task.timer);
        pending.delete(res.id);
        if (res.ok) {
          task.resolve(res.result);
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

export async function parseDocxAsync(
  buffer: ArrayBuffer,
  fileName: string,
  fileSize: number,
): Promise<ParsedDocument> {
  const runSync = () => parseDocxBuffer(new Uint8Array(buffer), fileName, fileSize);
  const worker = getWorker();
  if (!worker) {
    return runSync();
  }

  return new Promise<ParsedDocument>((resolve, reject) => {
    const id = nextRequestId++;
    const timer = setTimeout(() => {
      if (!pending.has(id)) return;
      failWorkerAndFallback();
    }, WORKER_TIMEOUT_MS);

    pending.set(id, {
      resolve: (val) => resolve(val as ParsedDocument),
      reject,
      fallback: runSync,
      timer,
    });

    try {
      // Transfer a copy so caller buffer stays intact for fallback if needed
      const copy = buffer.slice(0);
      const req: WorkerRequest = {
        id,
        action: 'parse',
        buffer: copy,
        fileName,
        fileSize,
      };
      worker.postMessage(req, [copy]);
    } catch {
      clearTimeout(timer);
      pending.delete(id);
      try {
        resolve(runSync());
      } catch (err) {
        reject(err instanceof Error ? err : new Error('Gagal membaca dokumen DOCX.'));
      }
    }
  });
}

/**
 * Detects whether a binary buffer / file name represents a PDF or DOCX document.
 */
export function detectDocumentFormat(
  bytes: Uint8Array,
  fileName: string,
): DocumentFormat | 'unknown' {
  // Check "%PDF-" signature within first 1024 bytes
  const pdfLimit = Math.min(bytes.byteLength, 1024);
  for (let i = 0; i <= pdfLimit - 5; i++) {
    if (
      bytes[i] === 0x25 &&
      bytes[i + 1] === 0x50 &&
      bytes[i + 2] === 0x44 &&
      bytes[i + 3] === 0x46 &&
      bytes[i + 4] === 0x2d
    ) {
      return 'pdf';
    }
  }

  // Check ZIP local file header ("PK\x03\x04") used by OOXML .docx
  if (
    bytes.byteLength >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04
  ) {
    return 'docx';
  }

  const lower = fileName.trim().toLowerCase();
  if (lower.endsWith('.pdf')) return 'pdf';
  if (lower.endsWith('.docx')) return 'docx';
  return 'unknown';
}

/**
 * Unified local parser supporting both .docx and .pdf documents.
 * Lazily loads the PDF.js parser only when a PDF file is opened.
 */
export async function parseDocumentAsync(
  buffer: ArrayBuffer,
  fileName: string,
  fileSize: number,
): Promise<ParsedDocument> {
  const bytes = new Uint8Array(buffer);
  const format = detectDocumentFormat(bytes, fileName);

  if (format === 'pdf') {
    const { parsePdfBuffer } = await import('./pdfParser');
    return parsePdfBuffer(bytes, fileName, fileSize);
  }

  if (format === 'docx') {
    return parseDocxAsync(buffer, fileName, fileSize);
  }

  throw new Error(
    `Format berkas "${fileName}" tidak didukung. Pilih dokumen berformat .docx atau .pdf yang valid.`,
  );
}

export async function computeDiffAsync(
  oldBlocks: DocBlock[],
  newBlocks: DocBlock[],
  options: DiffOptions,
): Promise<DiffResult> {
  const runSync = () => computeDocumentDiff(oldBlocks, newBlocks, options);
  const worker = getWorker();
  if (!worker) {
    return runSync();
  }

  return new Promise<DiffResult>((resolve, reject) => {
    const id = nextRequestId++;
    const timer = setTimeout(() => {
      if (!pending.has(id)) return;
      failWorkerAndFallback();
    }, WORKER_TIMEOUT_MS);

    pending.set(id, {
      resolve: (val) => resolve(val as DiffResult),
      reject,
      fallback: runSync,
      timer,
    });

    try {
      const req: WorkerRequest = {
        id,
        action: 'diff',
        oldBlocks,
        newBlocks,
        options,
      };
      worker.postMessage(req);
    } catch {
      clearTimeout(timer);
      pending.delete(id);
      try {
        resolve(runSync());
      } catch (err) {
        reject(err instanceof Error ? err : new Error('Gagal membandingkan dokumen.'));
      }
    }
  });
}
