import { computeDocumentDiff } from './diffAlgorithm';
import { parseDocxBuffer } from './docxParser';
import type { DiffOptions, DiffResult, DocBlock, ParsedDocument } from '../types/diff';

export type WorkerRequest =
  | {
      id: number;
      action: 'parse';
      buffer: ArrayBuffer;
      fileName: string;
      fileSize: number;
    }
  | {
      id: number;
      action: 'diff';
      oldBlocks: DocBlock[];
      newBlocks: DocBlock[];
      options: DiffOptions;
    };

export type WorkerResponse =
  | { id: number; ok: true; result: ParsedDocument | DiffResult }
  | { id: number; ok: false; error: string };

self.onmessage = (event: MessageEvent<WorkerRequest>) => {
  const req = event.data;
  try {
    if (req.action === 'parse') {
      const parsed = parseDocxBuffer(new Uint8Array(req.buffer), req.fileName, req.fileSize);
      const res: WorkerResponse = { id: req.id, ok: true, result: parsed };
      self.postMessage(res);
    } else if (req.action === 'diff') {
      const diffResult = computeDocumentDiff(req.oldBlocks, req.newBlocks, req.options);
      const res: WorkerResponse = { id: req.id, ok: true, result: diffResult };
      self.postMessage(res);
    }
  } catch (err) {
    const message =
      err instanceof Error ? err.message : 'Terjadi kesalahan saat memproses dokumen.';
    const res: WorkerResponse = { id: req.id, ok: false, error: message };
    self.postMessage(res);
  }
};
