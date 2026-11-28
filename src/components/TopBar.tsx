import React from 'react';
import { FileDown, PanelLeft, RotateCcw } from 'lucide-react';
import { PWAInstallButton } from './PWAInstallButton';
import { VersionInfoOverlay } from './VersionInfoOverlay';

interface TopBarProps {
  mode: 'upload' | 'compare';
  docAName?: string;
  docBName?: string;
  onReset: () => void;
  onOpenPdfModal: () => void;
  onOpenChangelog: () => void;
  onLoadQuickSample: () => void;
  onToggleMobileSidebar?: () => void;
  mobileSidebarOpen?: boolean;
}

export const TopBar: React.FC<TopBarProps> = ({
  mode,
  docAName,
  docBName,
  onReset,
  onOpenPdfModal,
  onOpenChangelog,
  onLoadQuickSample,
  onToggleMobileSidebar,
  mobileSidebarOpen,
}) => {
  return (
    <header className="sticky top-0 z-30 flex h-14 items-center justify-between gap-3 border-b border-slate-200 bg-white px-3.5 sm:px-6 md:gap-8">
      {/* Zone 1: Brand wordmark + contextual workspace breadcrumb */}
      <div className="flex min-w-0 items-center gap-2.5 sm:gap-3">
        {mode === 'compare' && onToggleMobileSidebar && (
          <button
            type="button"
            onClick={onToggleMobileSidebar}
            aria-label="Buka atau tutup ringkasan perubahan"
            aria-expanded={mobileSidebarOpen}
            className="inline-flex h-9 w-9 items-center justify-center rounded-md border border-slate-200 text-slate-700 transition-colors hover:bg-slate-50 lg:hidden shrink-0"
          >
            <PanelLeft className="h-4 w-4" aria-hidden="true" />
          </button>
        )}

        <button
          type="button"
          onClick={onReset}
          className="font-display text-base sm:text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 rounded-sm"
        >
          DocDiff
        </button>

        <VersionInfoOverlay onOpenChangelog={onOpenChangelog} />

        {mode === 'compare' && docAName && docBName && (
          <div className="hidden md:flex min-w-0 items-center gap-2 text-xs text-slate-500">
            <span aria-hidden="true" className="text-slate-300">/</span>
            <span className="truncate max-w-[220px] font-medium text-slate-700" title={docAName}>
              {docAName}
            </span>
            <span aria-hidden="true" className="text-slate-400">vs</span>
            <span className="truncate max-w-[220px] font-medium text-slate-700" title={docBName}>
              {docBName}
            </span>
          </div>
        )}
      </div>

      {/* Zone 2: Clean navigation links on upload screen */}
      {mode === 'upload' && (
        <nav
          aria-label="Navigasi utama"
          className="hidden md:flex items-center gap-6 text-sm font-medium text-slate-600"
        >
          <a
            href="#area-unggah"
            className="transition-colors hover:text-slate-900 whitespace-nowrap shrink-0"
          >
            Unggah Dokumen
          </a>
          <a
            href="#contoh-uji"
            className="transition-colors hover:text-slate-900 whitespace-nowrap shrink-0"
          >
            Contoh Uji
          </a>
          <a
            href="#arsitektur-privasi"
            className="transition-colors hover:text-slate-900 whitespace-nowrap shrink-0"
          >
            Privasi Offline
          </a>
        </nav>
      )}

      {/* Zone 3: Primary action(s) */}
      <div className="flex items-center gap-2 sm:gap-2.5 shrink-0">
        {mode === 'upload' ? (
          <>
            <PWAInstallButton />
            <button
              type="button"
              onClick={onLoadQuickSample}
              className="rounded-md bg-slate-900 px-3.5 sm:px-4 py-2 text-xs font-medium text-white transition-colors hover:bg-slate-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 whitespace-nowrap shrink-0"
            >
              Uji Contoh PKS
            </button>
          </>
        ) : (
          <>
            <button
              type="button"
              onClick={onReset}
              aria-label="Bandingkan Baru"
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 sm:px-3.5 py-2 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 hover:text-slate-900 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 whitespace-nowrap shrink-0"
            >
              <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
              <span className="hidden sm:inline">Bandingkan Baru</span>
              <span className="sm:hidden">Baru</span>
            </button>
            <button
              type="button"
              onClick={onOpenPdfModal}
              className="inline-flex items-center gap-1.5 rounded-md bg-slate-900 px-3 sm:px-4 py-2 text-xs font-medium text-white transition-colors hover:bg-slate-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 whitespace-nowrap shrink-0"
            >
              <FileDown className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Ekspor PDF</span>
            </button>
          </>
        )}
      </div>
    </header>
  );
};
