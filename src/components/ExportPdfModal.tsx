import React, { useEffect, useState } from 'react';
import { CheckCircle2, FileDown, X } from 'lucide-react';
import {
  exportComparisonToPdf,
  exportVisualPdfComparison,
  type PdfGenerationSummary,
} from '../engine/pdfExporter';
import type { DiffResult, ParsedDocument, PdfExportOptions } from '../types/diff';
import { isTauriDesktop, saveBinaryFile } from '../utils/desktopBridge';

interface ExportPdfModalProps {
  open: boolean;
  docA: ParsedDocument;
  docB: ParsedDocument;
  diff: DiffResult;
  onClose: () => void;
}

function cleanFileNameSegment(s: string): string {
  return s
    .replace(/\.(docx|pdf)$/i, '')
    .replace(/[^a-zA-Z0-9-_]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 28);
}

function defaultPdfFileName(nameA: string, nameB: string): string {
  return `perbandingan-${cleanFileNameSegment(nameA)}-vs-${cleanFileNameSegment(nameB)}.pdf`;
}

export const ExportPdfModal: React.FC<ExportPdfModalProps> = (props) => {
  if (!props.open) return null;
  return (
    <ExportPdfModalDialog
      key={`${props.docA.fileName}:${props.docB.fileName}`}
      docA={props.docA}
      docB={props.docB}
      diff={props.diff}
      onClose={props.onClose}
    />
  );
};

const ExportPdfModalDialog: React.FC<Omit<ExportPdfModalProps, 'open'>> = ({
  docA,
  docB,
  diff,
  onClose,
}) => {
  const isPdfVsPdf = Boolean(
    docA.format === 'pdf' && docB.format === 'pdf' && docA.rawPdfBytes && docB.rawPdfBytes,
  );
  const totalPdfPages = Math.max(docA.pageCount ?? 1, docB.pageCount ?? 1);

  const [scope, setScope] = useState<PdfExportOptions['scope']>('changes');
  const [layout, setLayout] = useState<PdfExportOptions['layout']>(
    isPdfVsPdf ? 'visual' : 'split',
  );
  const [includeSummary, setIncludeSummary] = useState(true);
  const [includeLineNumbers, setIncludeLineNumbers] = useState(true);
  const [fileName, setFileName] = useState(() => defaultPdfFileName(docA.fileName, docB.fileName));
  const [exporting, setExporting] = useState(false);
  const [summary, setSummary] = useState<PdfGenerationSummary | null>(null);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onClose]);

  const targetRowCount = scope === 'changes' ? diff.stats.totalChanges : diff.stats.totalRows;
  const isVisualLayout = layout === 'visual';
  const isDesktop = isTauriDesktop();

  const handleExport = () => {
    setExporting(true);
    setError(null);
    setSummary(null);
    // Defer 1 frame so button loading feedback paints smoothly on huge documents
    requestAnimationFrame(() => {
      void (async () => {
        try {
          const exportOpts: PdfExportOptions = {
            scope,
            layout,
            includeSummary,
            includeLineNumbers,
            fileName,
          };
          const result =
            layout === 'visual'
              ? await exportVisualPdfComparison(docA, docB, diff, exportOpts, false)
              : exportComparisonToPdf(docA, docB, diff, exportOpts, false);

          const saveOutcome = await saveBinaryFile({
            bytes: result.bytes,
            fileName: result.fileName,
            mimeType: 'application/pdf',
            filterName: 'Dokumen PDF',
            extensions: ['pdf'],
          });
          if (saveOutcome.saved) {
            setSummary(result);
          }
        } catch (err) {
          setError(
            err instanceof Error ? err.message : 'Gagal membuat laporan PDF. Silakan coba lagi.',
          );
        } finally {
          setExporting(false);
        }
      })();
    });
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="export-pdf-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
    >
      <div className="w-full max-w-lg rounded-lg border border-slate-200 bg-white shadow-xl">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <div>
            <h2 id="export-pdf-title" className="font-display text-base font-semibold text-slate-900">
              Ekspor Laporan Perbandingan PDF
            </h2>
            <p className="mt-0.5 text-xs text-slate-500">
              {isDesktop
                ? 'PDF dibuat 100% offline dan disimpan langsung ke komputer Anda.'
                : 'PDF dibuat langsung secara offline di peramban Anda.'}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Tutup dialog ekspor PDF"
            className="rounded-md p-1.5 text-slate-500 transition-colors hover:bg-slate-100 hover:text-slate-900"
          >
            <X className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>

        {/* Body */}
        <div className="space-y-5 px-6 py-5">
          {/* Layout Selector */}
          <div>
            <span className="block text-xs font-semibold text-slate-900">Tata Letak Halaman</span>
            <div className={`mt-2 grid gap-2 ${isPdfVsPdf ? 'grid-cols-3' : 'grid-cols-2'}`}>
              {isPdfVsPdf && (
                <button
                  type="button"
                  onClick={() => setLayout('visual')}
                  aria-pressed={layout === 'visual'}
                  className={`rounded-md border px-3 py-2.5 text-left transition-colors ${
                    layout === 'visual'
                      ? 'border-slate-900 bg-slate-900 text-white'
                      : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  <div className="text-xs font-semibold">Halaman PDF</div>
                  <div
                    className={`mt-0.5 text-[11px] ${
                      layout === 'visual' ? 'text-slate-300' : 'text-slate-500'
                    }`}
                  >
                    Visual · Landscape
                  </div>
                </button>
              )}
              <button
                type="button"
                onClick={() => setLayout('split')}
                aria-pressed={layout === 'split'}
                className={`rounded-md border px-3 py-2.5 text-left transition-colors ${
                  layout === 'split'
                    ? 'border-slate-900 bg-slate-900 text-white'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                }`}
              >
                <div className="text-xs font-semibold">Berdampingan</div>
                <div
                  className={`mt-0.5 text-[11px] ${
                    layout === 'split' ? 'text-slate-300' : 'text-slate-500'
                  }`}
                >
                  2 Kolom · Landscape
                </div>
              </button>
              <button
                type="button"
                onClick={() => setLayout('unified')}
                aria-pressed={layout === 'unified'}
                className={`rounded-md border px-3 py-2.5 text-left transition-colors ${
                  layout === 'unified'
                    ? 'border-slate-900 bg-slate-900 text-white'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                }`}
              >
                <div className="text-xs font-semibold">Terpadu (Inline)</div>
                <div
                  className={`mt-0.5 text-[11px] ${
                    layout === 'unified' ? 'text-slate-300' : 'text-slate-500'
                  }`}
                >
                  1 Kolom · Portrait
                </div>
              </button>
            </div>
          </div>

          {/* Scope Selector */}
          <div>
            <span className="block text-xs font-semibold text-slate-900">Cakupan Isi</span>
            <div className="mt-2 grid grid-cols-2 gap-2">
              <button
                type="button"
                onClick={() => setScope('changes')}
                aria-pressed={scope === 'changes'}
                className={`rounded-md border px-3.5 py-2.5 text-left transition-colors ${
                  scope === 'changes'
                    ? 'border-slate-900 bg-slate-900 text-white'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                }`}
              >
                <div className="text-xs font-semibold">Hanya Perubahan</div>
                <div
                  className={`mt-0.5 text-[11px] tabular-nums ${
                    scope === 'changes' ? 'text-slate-300' : 'text-slate-500'
                  }`}
                >
                  {isVisualLayout
                    ? 'Halaman yang berubah'
                    : `${diff.stats.totalChanges.toLocaleString('id-ID')} bagian berubah`}
                </div>
              </button>
              <button
                type="button"
                onClick={() => setScope('all')}
                aria-pressed={scope === 'all'}
                className={`rounded-md border px-3.5 py-2.5 text-left transition-colors ${
                  scope === 'all'
                    ? 'border-slate-900 bg-slate-900 text-white'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                }`}
              >
                <div className="text-xs font-semibold">
                  {isVisualLayout ? 'Semua Halaman' : 'Semua Paragraf'}
                </div>
                <div
                  className={`mt-0.5 text-[11px] tabular-nums ${
                    scope === 'all' ? 'text-slate-300' : 'text-slate-500'
                  }`}
                >
                  {isVisualLayout
                    ? `${totalPdfPages.toLocaleString('id-ID')} total halaman PDF`
                    : `${diff.stats.totalRows.toLocaleString('id-ID')} total bagian`}
                </div>
              </button>
            </div>
          </div>

          {/* Additional Checkboxes */}
          <div className="space-y-2 border-t border-slate-100 pt-4">
            <label className="flex cursor-pointer items-center gap-2.5 text-xs text-slate-700">
              <input
                type="checkbox"
                checked={includeSummary}
                onChange={(e) => setIncludeSummary(e.target.checked)}
                className="h-3.5 w-3.5 rounded border-slate-300 text-slate-900"
              />
              <span>Sertakan ringkasan statistik &amp; legenda penandaan</span>
            </label>
            {!isVisualLayout && (
              <label className="flex cursor-pointer items-center gap-2.5 text-xs text-slate-700">
                <input
                  type="checkbox"
                  checked={includeLineNumbers}
                  onChange={(e) => setIncludeLineNumbers(e.target.checked)}
                  className="h-3.5 w-3.5 rounded border-slate-300 text-slate-900"
                />
                <span>Sertakan nomor urutan paragraf asli dan revisi</span>
              </label>
            )}
          </div>

          {/* Output Filename */}
          <div>
            <label htmlFor="pdf-filename-input" className="block text-xs font-semibold text-slate-900">
              Nama Berkas PDF
            </label>
            <input
              id="pdf-filename-input"
              type="text"
              value={fileName}
              onChange={(e) => setFileName(e.target.value)}
              className="mt-1.5 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 focus:border-slate-900 focus:outline-none"
            />
          </div>

          {/* Feedback states */}
          {error && (
            <div role="alert" className="rounded-md border border-rose-200 bg-rose-50 px-3.5 py-2.5 text-xs text-rose-800">
              {error}
            </div>
          )}

          {summary && (
            <div
              role="status"
              className="flex items-center gap-2.5 rounded-md border border-emerald-200 bg-emerald-50 px-3.5 py-2.5 text-xs text-emerald-900"
            >
              <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-700" aria-hidden="true" />
              <span>
                {isDesktop ? 'PDF berhasil disimpan:' : 'PDF berhasil diunduh:'}{' '}
                <strong>{summary.fileName}</strong> ({summary.pageCount} halaman ·{' '}
                {isVisualLayout
                  ? `${summary.exportedRows.toLocaleString('id-ID')} halaman PDF`
                  : `${summary.exportedRows.toLocaleString('id-ID')} bagian`}
                ).
              </span>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex items-center justify-between gap-3 border-t border-slate-200 bg-slate-50 px-6 py-3.5 rounded-b-lg">
          <span className="text-xs text-slate-500 tabular-nums">
            {isVisualLayout
              ? scope === 'changes'
                ? 'Halaman berubah akan dirender visual'
                : `${totalPdfPages.toLocaleString('id-ID')} halaman PDF akan dirender`
              : `${targetRowCount.toLocaleString('id-ID')} bagian akan diekspor`}
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50"
            >
              Tutup
            </button>
            <button
              type="button"
              onClick={handleExport}
              disabled={exporting}
              className="inline-flex items-center gap-1.5 rounded-md bg-slate-900 px-4 py-2 text-xs font-medium text-white transition-colors hover:bg-slate-800 disabled:opacity-60 whitespace-nowrap shrink-0"
            >
              <FileDown className="h-3.5 w-3.5" aria-hidden="true" />
              <span>{exporting ? 'Membuat PDF...' : isDesktop ? 'Simpan PDF' : 'Unduh PDF'}</span>
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
