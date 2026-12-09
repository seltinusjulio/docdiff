import React, { useRef, useState } from 'react';
import {
  AlertCircle,
  ArrowLeftRight,
  ArrowRight,
  Download,
  FileText,
  Trash2,
  Upload,
} from 'lucide-react';
import type { CompareMode, ParsedDocument } from '../types/diff';
import { SAMPLE_PRESETS, type SamplePresetMeta } from '../engine/sampleDocuments';
import { APP_VERSION_LABEL } from '../utils/appMeta';

interface UploadWorkbenchProps {
  docA: ParsedDocument | null;
  docB: ParsedDocument | null;
  compareMode: CompareMode;
  loadingA: boolean;
  loadingB: boolean;
  loadingPreset: boolean;
  comparing: boolean;
  errorMessage: string | null;
  onChangeCompareMode: (mode: CompareMode) => void;
  onFileSelected: (side: 'A' | 'B', file: File) => void;
  onClearSide: (side: 'A' | 'B') => void;
  onSwapDocs: () => void;
  onStartCompare: () => void;
  onLoadPreset: (presetId: SamplePresetMeta['id']) => void;
  onDownloadSamplePair: (presetId: SamplePresetMeta['id']) => void;
  onOpenChangelog: () => void;
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

interface DropZoneCardProps {
  side: 'A' | 'B';
  label: string;
  helperText: string;
  doc: ParsedDocument | null;
  isLoading: boolean;
  onSelect: (file: File) => void;
  onClear: () => void;
}

const DropZoneCard: React.FC<DropZoneCardProps> = ({
  side,
  label,
  helperText,
  doc,
  isLoading,
  onSelect,
  onClear,
}) => {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const inputId = `docx-input-${side}`;

  const handleFiles = (files: FileList | null) => {
    if (!files || files.length === 0) return;
    onSelect(files[0]);
  };

  return (
    <div
      onDragOver={(e) => {
        e.preventDefault();
        setDragging(true);
      }}
      onDragLeave={() => setDragging(false)}
      onDrop={(e) => {
        e.preventDefault();
        setDragging(false);
        handleFiles(e.dataTransfer.files);
      }}
      className={`flex flex-col justify-between rounded-lg border bg-white p-6 transition-colors ${
        dragging
          ? 'border-slate-900 bg-slate-50'
          : doc
            ? 'border-slate-300'
            : 'border-dashed border-slate-300 hover:border-slate-400'
      }`}
    >
      <div>
        <div className="flex items-center justify-between gap-2">
          <span className="font-display text-sm font-semibold text-slate-900">{label}</span>
          {doc && !isLoading && (
            <button
              type="button"
              onClick={onClear}
              aria-label={`Hapus ${label}`}
              className="inline-flex items-center gap-1 rounded px-2 py-1 text-xs font-medium text-slate-500 transition-colors hover:bg-slate-100 hover:text-rose-700"
            >
              <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Hapus</span>
            </button>
          )}
        </div>

        <input
          ref={inputRef}
          id={inputId}
          type="file"
          tabIndex={-1}
          aria-hidden="true"
          accept=".docx,.pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document,application/pdf"
          onChange={(e) => {
            handleFiles(e.target.files);
            e.target.value = '';
          }}
          className="hidden"
        />

        {isLoading ? (
          <div className="mt-6 flex min-h-[124px] flex-col items-center justify-center text-center">
            <div className="h-5 w-5 animate-spin rounded-full border-2 border-slate-300 border-t-slate-900" />
            <p className="mt-3 text-sm font-medium text-slate-700">Membaca struktur dokumen...</p>
            <p className="mt-1 text-xs text-slate-500">
              Mengekstrak paragraf, halaman, dan tabel secara lokal
            </p>
          </div>
        ) : doc ? (
          <div className="mt-5 min-h-[124px]">
            <div className="flex items-start gap-3">
              <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-md border border-slate-200 bg-slate-50 text-slate-700">
                <FileText className="h-5 w-5" aria-hidden="true" />
              </div>
              <div className="min-w-0 flex-1">
                <p className="truncate text-sm font-semibold text-slate-900" title={doc.fileName}>
                  {doc.fileName}
                </p>
                <div className="mt-1.5 flex flex-wrap items-center gap-x-2 gap-y-1 text-xs text-slate-500 tabular-nums">
                  <span className="font-mono font-medium uppercase text-slate-700">
                    {doc.format === 'pdf' ? 'PDF' : 'DOCX'}
                  </span>
                  <span aria-hidden="true">·</span>
                  <span>{formatBytes(doc.fileSize)}</span>
                  {doc.pageCount && doc.pageCount > 0 && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span>{doc.pageCount.toLocaleString('id-ID')} halaman</span>
                    </>
                  )}
                  <span aria-hidden="true">·</span>
                  <span>{doc.blocks.length.toLocaleString('id-ID')} bagian</span>
                  <span aria-hidden="true">·</span>
                  <span>{doc.wordCount.toLocaleString('id-ID')} kata</span>
                  {doc.tableCount > 0 && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span>{doc.tableCount} tabel</span>
                    </>
                  )}
                  {doc.imageCount > 0 && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span>{doc.imageCount} gambar</span>
                    </>
                  )}
                </div>
                {doc.metadata.creator && (
                  <p className="mt-2 text-xs text-slate-500 truncate">
                    Penulis: {doc.metadata.creator}
                  </p>
                )}
              </div>
            </div>

            <div className="mt-5 border-t border-slate-100 pt-3">
              <button
                type="button"
                onClick={() => inputRef.current?.click()}
                className="text-xs font-medium text-slate-700 underline-offset-4 hover:text-slate-900 hover:underline"
              >
                Ganti berkas {side === 'A' ? 'Asli' : 'Revisi'}
              </button>
            </div>
          </div>
        ) : (
          <div className="mt-5 flex min-h-[124px] flex-col items-center justify-center py-2 text-center">
            <Upload className="h-6 w-6 text-slate-400" aria-hidden="true" />
            <p className="mt-3 text-sm text-slate-700">{helperText}</p>
            <p className="mt-1 text-xs text-slate-500">
              Seret berkas .docx atau .pdf ke area ini atau pilih dari perangkat Anda
            </p>
            <button
              type="button"
              onClick={() => inputRef.current?.click()}
              aria-label={`Pilih berkas DOCX atau PDF untuk ${label}`}
              className="mt-4 inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-800 transition-colors hover:bg-slate-50 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900"
            >
              Pilih Berkas DOCX / PDF
            </button>
          </div>
        )}
      </div>
    </div>
  );
};

export const UploadWorkbench: React.FC<UploadWorkbenchProps> = ({
  docA,
  docB,
  compareMode,
  loadingA,
  loadingB,
  loadingPreset,
  comparing,
  errorMessage,
  onChangeCompareMode,
  onFileSelected,
  onClearSide,
  onSwapDocs,
  onStartCompare,
  onLoadPreset,
  onDownloadSamplePair,
  onOpenChangelog,
}) => {
  const isAnyLoading = loadingA || loadingB || loadingPreset;
  const canCompare = Boolean(docA && docB && !isAnyLoading && !comparing);

  return (
    <main className="mx-auto w-full max-w-6xl px-4 py-7 sm:px-6 lg:py-8">
      {/* Focal Header */}
      <section id="area-unggah" className="max-w-2xl">
        <h1 className="font-display text-2xl font-bold tracking-tight text-slate-900 sm:text-3xl [text-wrap:balance]">
          Bandingkan dokumen DOCX &amp; PDF secara instan dan privat
        </h1>
        <p className="mt-2.5 text-sm leading-relaxed text-slate-600 sm:text-base [text-wrap:balance]">
          Alternatif ringan pengganti Compare Microsoft Word — mendukung perbandingan DOCX, PDF,
          maupun lintas format DOCX vs PDF. Semua pemrosesan hingga ekspor PDF berjalan 100%
          offline di perangkat Anda.
        </p>
      </section>

      {/* Error feedback */}
      {errorMessage && (
        <div
          role="alert"
          className="mt-6 flex items-start gap-3 rounded-md border border-rose-200 bg-rose-50 px-4 py-3 text-sm text-rose-800"
        >
          <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-rose-700" aria-hidden="true" />
          <p>{errorMessage}</p>
        </div>
      )}

      {/* Dual Dropzones + Swap Control */}
      <section aria-label="Area unggah dua dokumen DOCX atau PDF" className="mt-6">
        <div className="grid grid-cols-1 items-stretch gap-4 lg:grid-cols-[1fr_auto_1fr]">
          <DropZoneCard
            side="A"
            label="Dokumen Asli (A)"
            helperText="Unggah versi awal atau naskah acuan (.docx / .pdf)"
            doc={docA}
            isLoading={loadingA}
            onSelect={(file) => onFileSelected('A', file)}
            onClear={() => onClearSide('A')}
          />

          <div className="flex items-center justify-center">
            <button
              type="button"
              onClick={onSwapDocs}
              disabled={(!docA && !docB) || isAnyLoading || comparing}
              aria-label="Tukar posisi Dokumen Asli dan Dokumen Revisi"
              title="Tukar Dokumen A dan B"
              className="inline-flex h-10 w-10 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-600 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:cursor-not-allowed disabled:opacity-40 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900"
            >
              <ArrowLeftRight className="h-4 w-4" aria-hidden="true" />
            </button>
          </div>

          <DropZoneCard
            side="B"
            label="Dokumen Revisi (B)"
            helperText="Unggah versi pembaruan atau naskah revisi (.docx / .pdf)"
            doc={docB}
            isLoading={loadingB}
            onSelect={(file) => onFileSelected('B', file)}
            onClear={() => onClearSide('B')}
          />
        </div>

        {/* Primary Action Row */}
        <div className="mt-5 flex flex-col items-start justify-between gap-4 border-b border-slate-200 pb-7 md:flex-row md:items-center">
          <div className="flex flex-wrap items-center gap-3">
            <span className="text-xs font-medium text-slate-600">Mode perbandingan:</span>
            <div
              role="group"
              aria-label="Pilih mode perbandingan dokumen"
              className="inline-flex items-center rounded-md bg-slate-100 p-0.5"
            >
              <button
                type="button"
                onClick={() => onChangeCompareMode('full')}
                aria-pressed={compareMode === 'full'}
                className={`rounded px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                  compareMode === 'full'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Teks, Gaya &amp; Gambar
              </button>
              <button
                type="button"
                onClick={() => onChangeCompareMode('text')}
                aria-pressed={compareMode === 'text'}
                className={`rounded px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                  compareMode === 'text'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Teks Saja (Cepat)
              </button>
            </div>
          </div>

          <button
            type="button"
            onClick={onStartCompare}
            disabled={!canCompare}
            className="inline-flex items-center gap-2 rounded-md bg-slate-900 px-6 py-2.5 text-sm font-medium text-white transition-colors hover:bg-slate-800 disabled:cursor-not-allowed disabled:bg-slate-300 disabled:text-slate-500 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 whitespace-nowrap shrink-0"
          >
            {comparing ? (
              <>
                <span className="h-4 w-4 animate-spin rounded-full border-2 border-white/40 border-t-white" />
                <span>Membandingkan...</span>
              </>
            ) : (
              <>
                <span>Bandingkan Dokumen</span>
                <ArrowRight className="h-4 w-4" aria-hidden="true" />
              </>
            )}
          </button>
        </div>
      </section>

      {/* Curated Real-DOCX Presets */}
      <section id="contoh-uji" className="mt-7">
        <div className="flex flex-col justify-between gap-2 sm:flex-row sm:items-end">
          <div>
            <h2 className="font-display text-base font-semibold text-slate-900">
              Contoh Dokumen Siap Uji
            </h2>
            <p className="mt-1 text-sm text-slate-600">
              Muat pasangan berkas .docx maupun .pdf asli yang dibuat langsung di peramban untuk
              menguji seluruh skenario perbandingan — teks, spasi/tab, gaya, tabel, gambar, hingga
              skala besar.
            </p>
          </div>
        </div>

        <div className="mt-4 divide-y divide-slate-200 rounded-lg border border-slate-200 bg-white">
          {SAMPLE_PRESETS.map((preset) => (
            <div
              key={preset.id}
              className="flex flex-col justify-between gap-3 px-5 py-3.5 sm:flex-row sm:items-center"
            >
              <div className="min-w-0">
                <div className="flex flex-wrap items-baseline gap-x-2.5 gap-y-0.5">
                  <h3 className="font-display text-sm font-semibold text-slate-900">
                    {preset.title}
                  </h3>
                  <span className="text-xs text-slate-500 tabular-nums">{preset.scaleLabel}</span>
                  <span className="text-[11px] font-medium text-slate-500">
                    ·{' '}
                    {preset.recommendedOptions.mode === 'full'
                      ? 'Mode Gaya & Gambar'
                      : 'Mode Teks Saja'}
                  </span>
                </div>
                <p className="mt-0.5 text-xs leading-relaxed text-slate-600">{preset.subtitle}</p>
                <p className="mt-1 text-[11px] text-slate-500">
                  <span className="font-medium text-slate-600">Cakupan uji:</span>{' '}
                  {preset.featureSummary}
                </p>
              </div>

              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={() => onDownloadSamplePair(preset.id)}
                  disabled={isAnyLoading || comparing}
                  aria-label={`Unduh contoh berkas ${preset.format === 'pdf' ? 'PDF' : 'DOCX'} untuk ${preset.title}`}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 hover:text-slate-900 disabled:opacity-50 whitespace-nowrap shrink-0"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>{preset.format === 'pdf' ? 'Unduh .pdf' : 'Unduh .docx'}</span>
                </button>
                <button
                  type="button"
                  onClick={() => onLoadPreset(preset.id)}
                  disabled={isAnyLoading || comparing}
                  aria-label={`Bandingkan ${preset.title}`}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-900 bg-slate-900 px-3.5 py-2 text-xs font-medium text-white transition-colors hover:bg-slate-800 disabled:opacity-50 whitespace-nowrap shrink-0"
                >
                  <span>Bandingkan</span>
                  <ArrowRight className="h-3.5 w-3.5" aria-hidden="true" />
                </button>
              </div>
            </div>
          ))}
        </div>
      </section>

      {/* Architecture & Offline Privacy Pillars */}
      <section
        id="arsitektur-privasi"
        className="mt-12 grid grid-cols-1 gap-8 border-t border-slate-200 pt-10 md:grid-cols-3"
      >
        <div>
          <h3 className="font-display text-sm font-semibold text-slate-900">
            01. Privasi Penuh &amp; Mode Offline
          </h3>
          <p className="mt-2 text-sm leading-relaxed text-slate-600">
            Arsip DOCX diekstrak langsung di memori lokal menggunakan Web Worker. Aplikasi dapat
            dipasang sebagai PWA dan digunakan sepenuhnya tanpa koneksi internet.
          </p>
        </div>
        <div>
          <h3 className="font-display text-sm font-semibold text-slate-900">
            02. Algoritma Patience &amp; Gulir Virtual
          </h3>
          <p className="mt-2 text-sm leading-relaxed text-slate-600">
            Menggunakan penyelarasan hash FNV-1a dan algoritma Patience/Myers yang diadaptasi dari
            arsitektur inti Rust, dipadukan dengan gulir virtual agar dokumen ribuan paragraf tetap
            mulus.
          </p>
        </div>
        <div>
          <h3 className="font-display text-sm font-semibold text-slate-900">
            03. Laporan PDF Siap Distribusi
          </h3>
          <p className="mt-2 text-sm leading-relaxed text-slate-600">
            Ekspor seluruh isi atau hanya pasal yang berubah ke format PDF A4 (Berdampingan atau
            Terpadu) lengkap dengan ringkasan statistik, penandaan warna, dan penomoran halaman.
          </p>
        </div>
      </section>

      {/* Quiet Editorial Footer with Version & Changelog Trigger */}
      <footer className="mt-12 flex flex-col items-start justify-between gap-2 border-t border-slate-200 pt-6 text-xs text-slate-500 sm:flex-row sm:items-center">
        <div className="flex items-center gap-2">
          <span className="font-display font-semibold text-slate-700">DocDiff</span>
          <span className="font-mono text-[11px] text-slate-500">{APP_VERSION_LABEL}</span>
          <span aria-hidden="true" className="text-slate-300">·</span>
          <span>100% pemrosesan lokal tanpa unggah ke server</span>
        </div>
        <button
          type="button"
          onClick={onOpenChangelog}
          className="inline-flex items-center gap-1.5 font-medium text-slate-600 underline-offset-4 transition-colors hover:text-slate-900 hover:underline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 rounded-sm"
        >
          <FileText className="h-3.5 w-3.5 text-slate-400" aria-hidden="true" />
          <span>Catatan Perubahan (CHANGELOG.md)</span>
        </button>
      </footer>
    </main>
  );
};
