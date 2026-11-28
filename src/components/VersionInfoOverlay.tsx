import React, { useEffect, useRef, useState } from 'react';
import { ArrowUpRight, FileText } from 'lucide-react';
import { APP_VERSION_LABEL, CHANGELOG_MARKDOWN } from '../utils/appMeta';
import { countReleaseEntries, parseChangelogMarkdown } from '../utils/changelogParser';
import { isTauriDesktop } from '../utils/desktopBridge';
import { InlineMarkdownText } from './ChangelogModal';

interface VersionInfoOverlayProps {
  onOpenChangelog: () => void;
}

const LATEST_RELEASE = parseChangelogMarkdown(CHANGELOG_MARKDOWN).releases[0] ?? null;
const PREVIEW_ITEMS = LATEST_RELEASE
  ? LATEST_RELEASE.groups.flatMap((group) => group.items).slice(0, 2)
  : [];
const TOTAL_LATEST_ENTRIES = LATEST_RELEASE ? countReleaseEntries(LATEST_RELEASE) : 0;

export const VersionInfoOverlay: React.FC<VersionInfoOverlayProps> = ({ onOpenChangelog }) => {
  const [open, setOpen] = useState(false);
  const containerRef = useRef<HTMLDivElement>(null);

  const latestRelease = LATEST_RELEASE;
  const previewItems = PREVIEW_ITEMS;
  const totalLatestEntries = TOTAL_LATEST_ENTRIES;
  const runtimeLabel = isTauriDesktop() ? 'Windows Portable (Tauri)' : 'Web Offline (PWA)';

  useEffect(() => {
    if (!open) return;

    const handlePointerDown = (event: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(event.target as Node)) {
        setOpen(false);
      }
    };

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        setOpen(false);
      }
    };

    document.addEventListener('mousedown', handlePointerDown);
    window.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handlePointerDown);
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [open]);

  const handleOpenChangelog = () => {
    setOpen(false);
    onOpenChangelog();
  };

  return (
    <div ref={containerRef} className="relative shrink-0">
      <button
        type="button"
        onClick={() => setOpen((prev) => !prev)}
        aria-haspopup="dialog"
        aria-expanded={open}
        aria-label={`Informasi versi aplikasi ${APP_VERSION_LABEL}`}
        title={`DocDiff ${APP_VERSION_LABEL} — Klik untuk info versi & catatan perubahan`}
        className={`rounded border px-1.5 py-0.5 font-mono text-[11px] font-medium transition-colors focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 ${
          open
            ? 'border-slate-900 bg-slate-900 text-white'
            : 'border-slate-200 bg-slate-50 text-slate-600 hover:border-slate-300 hover:bg-slate-100 hover:text-slate-900'
        }`}
      >
        {APP_VERSION_LABEL}
      </button>

      {open && (
        <div
          role="dialog"
          aria-label="Informasi versi DocDiff"
          className="absolute left-0 top-full z-40 mt-2 w-72 rounded-lg border border-slate-200 bg-white p-4 shadow-lg sm:w-80"
        >
          <div className="flex items-start justify-between gap-2 border-b border-slate-100 pb-3">
            <div>
              <p className="font-display text-sm font-semibold text-slate-900">
                DocDiff <span className="font-mono text-xs font-medium text-slate-600">{APP_VERSION_LABEL}</span>
              </p>
              <p className="mt-0.5 text-xs text-slate-500">{runtimeLabel}</p>
            </div>
            <span className="rounded border border-slate-200 bg-slate-50 px-1.5 py-0.5 text-[10px] font-medium text-slate-600">
              100% Offline
            </span>
          </div>

          {latestRelease && previewItems.length > 0 && (
            <div className="mt-3">
              <div className="flex items-center justify-between text-[11px] font-medium text-slate-500">
                <span>
                  {latestRelease.isUnreleased
                    ? 'Pembaruan Terbaru'
                    : `Rilis v${latestRelease.version}`}
                </span>
                <span>{totalLatestEntries} catatan</span>
              </div>
              <ul className="mt-2 space-y-1.5">
                {previewItems.map((item, idx) => (
                  <li
                    key={idx}
                    className="line-clamp-2 text-xs leading-relaxed text-slate-600"
                  >
                    • <InlineMarkdownText text={item} />
                  </li>
                ))}
              </ul>
            </div>
          )}

          <div className="mt-3.5 border-t border-slate-100 pt-3">
            <button
              type="button"
              onClick={handleOpenChangelog}
              className="flex w-full items-center justify-between rounded-md border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-medium text-slate-800 transition-colors hover:border-slate-300 hover:bg-slate-100 hover:text-slate-950 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900"
            >
              <span className="inline-flex items-center gap-1.5">
                <FileText className="h-3.5 w-3.5 text-slate-500" aria-hidden="true" />
                <span>Lihat Catatan Perubahan</span>
              </span>
              <ArrowUpRight className="h-3.5 w-3.5 text-slate-400" aria-hidden="true" />
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
