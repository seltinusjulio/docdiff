import React, { useState } from 'react';
import { ChevronDown, ChevronRight, PanelLeftClose, X } from 'lucide-react';
import type { DiffOptions, DiffResult, DiffRow } from '../types/diff';
import { describeWhitespaceDiffNote } from '../utils/whitespaceDiff';

interface ChangeSidebarProps {
  diff: DiffResult;
  activeChangeIndex: number;
  options: DiffOptions;
  onChangeOptions: (next: DiffOptions) => void;
  onSelectChange: (changeIndex: number) => void;
  desktopCollapsed: boolean;
  onToggleDesktopCollapse: () => void;
  mobileOpen: boolean;
  onCloseMobile: () => void;
}

function formatSignedDelta(delta: number): string {
  if (delta > 0) return `+${delta.toLocaleString('id-ID')}`;
  if (delta < 0) return `−${Math.abs(delta).toLocaleString('id-ID')}`;
  return '0';
}

function getDeltaColorClass(delta: number): string {
  if (delta > 0) return 'text-emerald-700';
  if (delta < 0) return 'text-rose-700';
  return 'text-slate-700';
}

function getChangeMeta(row: DiffRow): {
  label: string;
  symbol: string;
  textColor: string;
} {
  const isImage = row.oldBlock?.kind === 'image' || row.newBlock?.kind === 'image';
  if (isImage) {
    if (row.type === 'insert') {
      return { label: 'Tambah Gambar', symbol: '+', textColor: 'text-emerald-700' };
    }
    if (row.type === 'delete') {
      return { label: 'Hapus Gambar', symbol: '−', textColor: 'text-rose-700' };
    }
    return { label: 'Ubah Gambar', symbol: '~', textColor: 'text-amber-700' };
  }
  if (row.isStyleOnlyChange) {
    return { label: 'Format', symbol: '~', textColor: 'text-amber-700' };
  }
  switch (row.type) {
    case 'insert':
      return { label: 'Tambah', symbol: '+', textColor: 'text-emerald-700' };
    case 'delete':
      return { label: 'Hapus', symbol: '−', textColor: 'text-rose-700' };
    case 'modify':
      return { label: 'Ubah', symbol: '~', textColor: 'text-amber-700' };
    default:
      return { label: 'Sama', symbol: '=', textColor: 'text-slate-500' };
  }
}

export const ChangeSidebar: React.FC<ChangeSidebarProps> = ({
  diff,
  activeChangeIndex,
  options,
  onChangeOptions,
  onSelectChange,
  desktopCollapsed,
  onToggleDesktopCollapse,
  mobileOpen,
  onCloseMobile,
}) => {
  const [summaryCollapsed, setSummaryCollapsed] = useState(false);
  const changedRows = diff.changeRowIndices.map((idx) => diff.rows[idx]);
  const { stats } = diff;

  const sidebarContent = (
    <div className="flex h-full flex-col bg-white">
      {/* Sidebar Header (Mobile close / Desktop collapse) */}
      <div className="flex h-11 shrink-0 items-center justify-between border-b border-slate-200 px-4">
        <span className="font-display text-xs font-semibold text-slate-900 whitespace-nowrap">
          Ringkasan &amp; Navigasi
        </span>
        <div className="flex items-center gap-1">
          <button
            type="button"
            onClick={onToggleDesktopCollapse}
            aria-label="Ciutkan panel ringkasan"
            title="Ciutkan panel ringkasan"
            className="hidden lg:inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-500 transition-colors hover:bg-slate-100 hover:text-slate-900 focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-slate-900"
          >
            <PanelLeftClose className="h-4 w-4" aria-hidden="true" />
          </button>
          <button
            type="button"
            onClick={onCloseMobile}
            aria-label="Tutup panel ringkasan"
            className="inline-flex h-7 w-7 items-center justify-center rounded-md text-slate-500 hover:bg-slate-100 hover:text-slate-900 lg:hidden"
          >
            <X className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>
      </div>

      {/* Collapsible Executive Summary Metrics */}
      <section aria-label="Ringkasan statistik perbandingan" className="border-b border-slate-200">
        <button
          type="button"
          onClick={() => setSummaryCollapsed((v) => !v)}
          aria-expanded={!summaryCollapsed}
          aria-controls="ringkasan-statistik-body"
          className="flex w-full items-center justify-between gap-2 px-4 py-2.5 text-left transition-colors hover:bg-slate-50 focus-visible:outline-2 focus-visible:outline-inset focus-visible:outline-slate-900"
        >
          <span className="inline-flex items-center gap-1.5 font-display text-xs font-semibold text-slate-900">
            {summaryCollapsed ? (
              <ChevronRight className="h-3.5 w-3.5 text-slate-500" aria-hidden="true" />
            ) : (
              <ChevronDown className="h-3.5 w-3.5 text-slate-500" aria-hidden="true" />
            )}
            <span>Statistik</span>
          </span>
          <span className="font-mono text-[11px] text-slate-500 tabular-nums">
            {summaryCollapsed
              ? `${stats.similarityPercent}% · ${stats.totalChanges.toLocaleString('id-ID')} ubah`
              : `${stats.diffTimeMs} ms`}
          </span>
        </button>

        {!summaryCollapsed && (
          <div id="ringkasan-statistik-body" className="px-4 pb-4 pt-1">
            <div className="flex items-baseline justify-between">
              <span className="text-xs text-slate-600">Tingkat Kemiripan</span>
              <span className="font-mono text-xl font-semibold text-slate-900 tabular-nums">
                {stats.similarityPercent}%
              </span>
            </div>

            {/* Minimal proportional bar */}
            <div
              aria-hidden="true"
              className="mt-2 flex h-1.5 w-full overflow-hidden rounded-full bg-slate-100"
            >
              {stats.totalRows > 0 && (
                <>
                  <div
                    style={{ width: `${(stats.equalCount / stats.totalRows) * 100}%` }}
                    className="bg-slate-300"
                  />
                  <div
                    style={{ width: `${(stats.modifiedCount / stats.totalRows) * 100}%` }}
                    className="bg-amber-500"
                  />
                  <div
                    style={{ width: `${(stats.addedCount / stats.totalRows) * 100}%` }}
                    className="bg-emerald-600"
                  />
                  <div
                    style={{ width: `${(stats.removedCount / stats.totalRows) * 100}%` }}
                    className="bg-rose-600"
                  />
                </>
              )}
            </div>

            {/* Paragraph / Block change summary */}
            <div className="mt-3 flex items-baseline justify-between text-xs">
              <span className="text-slate-600">Paragraf berubah</span>
              <span
                data-testid="stat-paragraphs-changed"
                className="font-mono font-semibold text-slate-900 tabular-nums"
              >
                {stats.totalChanges.toLocaleString('id-ID')}{' '}
                <span className="font-normal text-slate-400">
                  / {stats.totalRows.toLocaleString('id-ID')}
                </span>
              </span>
            </div>

            <dl className="mt-2.5 grid grid-cols-2 gap-x-4 gap-y-2 text-xs">
              <div className="flex items-baseline justify-between">
                <dt className="text-slate-600">Tambah</dt>
                <dd
                  data-testid="stat-added-count"
                  className="font-mono font-semibold text-emerald-700 tabular-nums"
                >
                  +{stats.addedCount.toLocaleString('id-ID')}
                </dd>
              </div>
              <div className="flex items-baseline justify-between">
                <dt className="text-slate-600">Hapus</dt>
                <dd
                  data-testid="stat-removed-count"
                  className="font-mono font-semibold text-rose-700 tabular-nums"
                >
                  −{stats.removedCount.toLocaleString('id-ID')}
                </dd>
              </div>
              <div className="flex items-baseline justify-between">
                <dt className="text-slate-600">Ubah</dt>
                <dd
                  data-testid="stat-modified-count"
                  className="font-mono font-semibold text-amber-700 tabular-nums"
                >
                  ~{stats.modifiedCount.toLocaleString('id-ID')}
                </dd>
              </div>
              <div className="flex items-baseline justify-between">
                <dt className="text-slate-600">Sama</dt>
                <dd className="font-mono font-medium text-slate-700 tabular-nums">
                  {stats.equalCount.toLocaleString('id-ID')}
                </dd>
              </div>
              {options.mode === 'full' && (stats.styleOnlyCount > 0 || stats.imageChangeCount > 0) && (
                <>
                  <div className="flex items-baseline justify-between">
                    <dt className="text-slate-600">Format</dt>
                    <dd className="font-mono font-medium text-amber-700 tabular-nums">
                      {stats.styleOnlyCount.toLocaleString('id-ID')}
                    </dd>
                  </div>
                  <div className="flex items-baseline justify-between">
                    <dt className="text-slate-600">Gambar</dt>
                    <dd className="font-mono font-medium text-slate-800 tabular-nums">
                      {stats.imageChangeCount.toLocaleString('id-ID')}
                    </dd>
                  </div>
                </>
              )}
            </dl>

            {/* Character & Word Count Difference */}
            <dl className="mt-3 space-y-2 border-t border-slate-100 pt-2.5 text-xs">
              <div>
                <div className="flex items-baseline justify-between gap-2">
                  <dt className="text-slate-600">Selisih karakter</dt>
                  <dd
                    data-testid="stat-char-delta"
                    className={`font-mono font-semibold tabular-nums ${getDeltaColorClass(stats.charDiffDelta)}`}
                  >
                    {formatSignedDelta(stats.charDiffDelta)}
                  </dd>
                </div>
                <div className="mt-0.5 flex items-baseline justify-between gap-2 font-mono text-[11px] text-slate-500 tabular-nums">
                  <span>
                    {stats.oldCharCount.toLocaleString('id-ID')} →{' '}
                    {stats.newCharCount.toLocaleString('id-ID')}
                  </span>
                  <span data-testid="stat-char-add-remove">
                    <span className="text-emerald-700">
                      +{stats.charsAdded.toLocaleString('id-ID')}
                    </span>
                    <span className="mx-1 text-slate-300">/</span>
                    <span className="text-rose-700">
                      −{stats.charsRemoved.toLocaleString('id-ID')}
                    </span>
                  </span>
                </div>
              </div>

              <div className="flex items-baseline justify-between gap-2">
                <dt className="text-slate-600">Selisih kata</dt>
                <dd
                  data-testid="stat-word-delta"
                  className="font-mono text-[11px] text-slate-500 tabular-nums"
                >
                  <span className={`font-semibold text-xs ${getDeltaColorClass(stats.wordDiffDelta)}`}>
                    {formatSignedDelta(stats.wordDiffDelta)}
                  </span>{' '}
                  <span>
                    ({stats.oldWordCount.toLocaleString('id-ID')} →{' '}
                    {stats.newWordCount.toLocaleString('id-ID')})
                  </span>
                </dd>
              </div>
            </dl>
          </div>
        )}
      </section>

      {/* Comparison Options */}
      <section aria-label="Pengaturan perbandingan" className="border-b border-slate-200 p-4">
        <h2 className="font-display text-xs font-semibold text-slate-900">Pengaturan</h2>

        {/* Selectable Mode: Text Only vs Full (Text + Style + Images) */}
        <div
          role="group"
          aria-label="Mode perbandingan"
          className="mt-2.5 grid grid-cols-2 rounded-md bg-slate-100 p-0.5"
        >
          <button
            type="button"
            onClick={() => onChangeOptions({ ...options, mode: 'full' })}
            aria-pressed={options.mode === 'full'}
            className={`rounded px-2 py-1 text-[11px] font-medium transition-colors whitespace-nowrap ${
              options.mode === 'full'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Gaya &amp; Gambar
          </button>
          <button
            type="button"
            onClick={() => onChangeOptions({ ...options, mode: 'text' })}
            aria-pressed={options.mode === 'text'}
            className={`rounded px-2 py-1 text-[11px] font-medium transition-colors whitespace-nowrap ${
              options.mode === 'text'
                ? 'bg-white text-slate-900 shadow-xs'
                : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Teks Saja
          </button>
        </div>

        <div className="mt-3 space-y-2">
          <label className="flex cursor-pointer items-center gap-2.5 text-xs text-slate-700">
            <input
              type="checkbox"
              checked={options.ignoreWhitespace}
              onChange={(e) =>
                onChangeOptions({ ...options, ignoreWhitespace: e.target.checked })
              }
              className="h-3.5 w-3.5 rounded border-slate-300 text-slate-900 focus:ring-slate-900"
            />
            <span>Abaikan spasi berlebih</span>
          </label>
          <label className="flex cursor-pointer items-center gap-2.5 text-xs text-slate-700">
            <input
              type="checkbox"
              checked={options.ignoreCase}
              onChange={(e) => onChangeOptions({ ...options, ignoreCase: e.target.checked })}
              className="h-3.5 w-3.5 rounded border-slate-300 text-slate-900 focus:ring-slate-900"
            />
            <span>Abaikan huruf besar/kecil</span>
          </label>
          <label className="flex cursor-pointer items-center gap-2.5 text-xs text-slate-700">
            <input
              type="checkbox"
              checked={options.ignoreSoftHyphen}
              onChange={(e) =>
                onChangeOptions({ ...options, ignoreSoftHyphen: e.target.checked })
              }
              className="h-3.5 w-3.5 rounded border-slate-300 text-slate-900 focus:ring-slate-900"
            />
            <span>Abaikan soft-hyphen</span>
          </label>
        </div>
      </section>

      {/* Change Outline Navigator */}
      <section aria-label="Daftar perubahan" className="flex min-h-0 flex-1 flex-col">
        <div className="flex items-center justify-between border-b border-slate-100 px-4 py-2.5">
          <h2 className="font-display text-xs font-semibold text-slate-900">Daftar Perubahan</h2>
          <span className="font-mono text-xs text-slate-500 tabular-nums">
            {changedRows.length.toLocaleString('id-ID')}
          </span>
        </div>

        {changedRows.length === 0 ? (
          <div className="space-y-2.5 p-4 text-xs text-slate-600">
            <p className="font-medium text-slate-900">Tidak ada perubahan yang terdeteksi.</p>
            <p>
              {options.mode === 'text'
                ? 'Teks kedua dokumen identik. Mode Teks Saja tidak memeriksa perubahan gaya/format atau gambar.'
                : 'Kedua dokumen identik (teks, gaya/format, dan gambar sama).'}
            </p>
            {options.mode === 'text' && (
              <button
                type="button"
                onClick={() => {
                  onChangeOptions({ ...options, mode: 'full' });
                  onCloseMobile();
                }}
                className="w-full rounded-md border border-amber-300 bg-amber-50 px-3 py-1.5 text-xs font-medium text-amber-900 transition-colors hover:bg-amber-100"
              >
                Periksa Gaya &amp; Gambar
              </button>
            )}
          </div>
        ) : (
          <div className="diff-scroll flex-1 overflow-y-auto divide-y divide-slate-100">
            {changedRows.map((row) => {
              const meta = getChangeMeta(row);
              const previewText = (row.newBlock?.text ?? row.oldBlock?.text ?? '').trim();
              const isActive = row.changeIndex === activeChangeIndex;
              const numRef = row.newNumber ?? row.oldNumber ?? 0;
              const wsNote =
                row.type === 'modify'
                  ? describeWhitespaceDiffNote(row.oldSpans, row.newSpans)
                  : null;

              return (
                <button
                  key={row.id}
                  type="button"
                  onClick={() => {
                    onSelectChange(row.changeIndex);
                    onCloseMobile();
                  }}
                  aria-current={isActive ? 'location' : undefined}
                  className={`flex w-full flex-col gap-1 px-4 py-2.5 text-left transition-colors focus-visible:outline-2 focus-visible:outline-inset focus-visible:outline-slate-900 ${
                    isActive ? 'bg-slate-100' : 'hover:bg-slate-50'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2 text-xs">
                    <span className={`font-medium ${meta.textColor}`}>
                      <span className="font-mono mr-1">{meta.symbol}</span>
                      {meta.label}
                    </span>
                    <span className="font-mono text-[11px] text-slate-400 tabular-nums">
                      #{numRef}
                    </span>
                  </div>
                  <p className="truncate text-xs text-slate-700">{previewText}</p>
                  {wsNote && <p className="truncate text-[11px] text-sky-700">{wsNote}</p>}
                  {row.styleChanges && row.styleChanges.length > 0 && (
                    <p className="truncate text-[11px] text-slate-500">
                      {row.styleChanges.join(' · ')}
                    </p>
                  )}
                </button>
              );
            })}
          </div>
        )}
      </section>
    </div>
  );

  return (
    <>
      {/* Desktop collapsible sidebar */}
      {!desktopCollapsed && (
        <aside
          data-testid="desktop-summary-sidebar"
          className="hidden w-68 shrink-0 border-r border-slate-200 lg:block"
        >
          {sidebarContent}
        </aside>
      )}

      {/* Mobile slide-over drawer */}
      {mobileOpen && (
        <div className="fixed inset-0 z-40 flex lg:hidden">
          <div
            onClick={onCloseMobile}
            aria-hidden="true"
            className="fixed inset-0 bg-slate-900/40"
          />
          <aside className="relative z-10 flex h-full w-72 max-w-[85vw] flex-col border-r border-slate-200 bg-white shadow-xl">
            {sidebarContent}
          </aside>
        </div>
      )}
    </>
  );
};
