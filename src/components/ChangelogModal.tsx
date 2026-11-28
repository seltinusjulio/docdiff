import React, { useEffect, useMemo, useState } from 'react';
import { Check, Copy, FileText, X } from 'lucide-react';
import { APP_VERSION, APP_VERSION_LABEL, CHANGELOG_MARKDOWN } from '../utils/appMeta';
import {
  countReleaseEntries,
  parseChangelogMarkdown,
  parseInlineMarkdown,
  type ChangelogGroup,
  type ChangelogRelease,
} from '../utils/changelogParser';
import { isTauriDesktop } from '../utils/desktopBridge';

interface ChangelogModalProps {
  open: boolean;
  onClose: () => void;
}

export const InlineMarkdownText: React.FC<{ text: string }> = ({ text }) => {
  const tokens = useMemo(() => parseInlineMarkdown(text), [text]);
  return (
    <>
      {tokens.map((token, idx) => {
        switch (token.type) {
          case 'bold':
            return (
              <strong key={idx} className="font-semibold text-slate-900">
                {token.value}
              </strong>
            );
          case 'italic':
            return (
              <em key={idx} className="italic text-slate-700">
                {token.value}
              </em>
            );
          case 'code':
            return (
              <code
                key={idx}
                className="rounded border border-slate-200 bg-slate-100 px-1 py-0.5 font-mono text-[11px] text-slate-800"
              >
                {token.value}
              </code>
            );
          case 'link':
            return (
              <a
                key={idx}
                href={token.href}
                target="_blank"
                rel="noopener noreferrer"
                className="font-medium text-slate-800 underline decoration-slate-300 underline-offset-2 transition-colors hover:text-slate-950 hover:decoration-slate-600"
              >
                {token.label}
              </a>
            );
          default:
            return <React.Fragment key={idx}>{token.value}</React.Fragment>;
        }
      })}
    </>
  );
};

function getGroupAccentClasses(heading: string): { border: string; label: string; dot: string } {
  const lower = heading.toLowerCase();
  if (lower.includes('tambah') || lower.includes('added')) {
    return {
      border: 'border-emerald-200',
      label: 'text-emerald-800',
      dot: 'bg-emerald-500',
    };
  }
  if (lower.includes('perbaik') || lower.includes('fixed')) {
    return {
      border: 'border-sky-200',
      label: 'text-sky-800',
      dot: 'bg-sky-500',
    };
  }
  if (lower.includes('ubah') || lower.includes('changed') || lower.includes('deprecated')) {
    return {
      border: 'border-amber-200',
      label: 'text-amber-800',
      dot: 'bg-amber-500',
    };
  }
  if (lower.includes('hapus') || lower.includes('removed') || lower.includes('keamanan')) {
    return {
      border: 'border-rose-200',
      label: 'text-rose-800',
      dot: 'bg-rose-500',
    };
  }
  return {
    border: 'border-slate-200',
    label: 'text-slate-700',
    dot: 'bg-slate-400',
  };
}

const ReleaseGroupBlock: React.FC<{ group: ChangelogGroup }> = ({ group }) => {
  const accent = getGroupAccentClasses(group.heading);
  return (
    <div className={`border-l-2 pl-3.5 ${accent.border}`}>
      <h4 className={`text-xs font-semibold uppercase tracking-wider ${accent.label}`}>
        {group.heading}
      </h4>
      <ul className="mt-2 space-y-2">
        {group.items.map((item, idx) => (
          <li key={idx} className="flex items-start gap-2.5 text-sm leading-relaxed text-slate-700">
            <span
              aria-hidden="true"
              className={`mt-2 h-1.5 w-1.5 shrink-0 rounded-full ${accent.dot}`}
            />
            <span className="min-w-0">
              <InlineMarkdownText text={item} />
            </span>
          </li>
        ))}
      </ul>
    </div>
  );
};

const ReleaseSectionCard: React.FC<{ release: ChangelogRelease }> = ({ release }) => {
  const isCurrentVersion = !release.isUnreleased && release.version === APP_VERSION;
  const totalEntries = countReleaseEntries(release);

  return (
    <section
      aria-label={`Rilis ${release.version}`}
      className="rounded-md border border-slate-200 bg-white p-4 sm:p-5"
    >
      <div className="flex flex-wrap items-baseline justify-between gap-2 border-b border-slate-100 pb-3">
        <div className="flex flex-wrap items-center gap-2">
          <h3 className="font-display text-sm font-semibold text-slate-900">
            {release.isUnreleased ? 'Belum Dirilis (Unreleased)' : `v${release.version}`}
          </h3>
          {isCurrentVersion && (
            <span className="rounded border border-slate-900 bg-slate-900 px-1.5 py-0.5 text-[10px] font-medium text-white">
              Versi Saat Ini
            </span>
          )}
          {release.isUnreleased && (
            <span className="rounded border border-slate-200 bg-slate-100 px-1.5 py-0.5 text-[10px] font-medium text-slate-700">
              Pembaruan Terbaru
            </span>
          )}
        </div>
        <div className="flex items-center gap-2 text-xs text-slate-500">
          {release.date && <span className="font-mono">{release.date}</span>}
          {release.date && <span aria-hidden="true">·</span>}
          <span>{totalEntries} catatan</span>
        </div>
      </div>

      <div className="mt-4 space-y-4">
        {release.groups.map((group) => (
          <ReleaseGroupBlock key={group.heading} group={group} />
        ))}
      </div>
    </section>
  );
};

export const ChangelogModal: React.FC<ChangelogModalProps> = ({ open, onClose }) => {
  if (!open) return null;
  return <ChangelogModalDialog onClose={onClose} />;
};

const ChangelogModalDialog: React.FC<{ onClose: () => void }> = ({ onClose }) => {
  const documentData = useMemo(() => parseChangelogMarkdown(CHANGELOG_MARKDOWN), []);
  const [selectedReleaseId, setSelectedReleaseId] = useState<string>('all');
  const [copied, setCopied] = useState(false);

  const isDesktop = isTauriDesktop();
  const runtimeLabel = isDesktop ? 'Desktop Windows (Offline)' : 'Web / PWA (Offline)';

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [onClose]);

  const visibleReleases = useMemo(() => {
    if (selectedReleaseId === 'all') return documentData.releases;
    return documentData.releases.filter((r) => r.id === selectedReleaseId);
  }, [documentData.releases, selectedReleaseId]);

  const handleCopyMarkdown = () => {
    if (typeof navigator === 'undefined' || !navigator.clipboard) return;
    void navigator.clipboard.writeText(CHANGELOG_MARKDOWN).then(() => {
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    });
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="changelog-modal-title"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
    >
      <div className="flex max-h-[86vh] w-full max-w-2xl flex-col rounded-lg border border-slate-200 bg-white shadow-xl">
        {/* Header */}
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-5 py-4 sm:px-6">
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-2">
              <h2
                id="changelog-modal-title"
                className="font-display text-base font-semibold text-slate-900"
              >
                Catatan Perubahan
              </h2>
              <span className="rounded border border-slate-200 bg-slate-100 px-1.5 py-0.5 font-mono text-[11px] font-medium text-slate-700">
                {APP_VERSION_LABEL}
              </span>
            </div>
            <p className="mt-1 text-xs text-slate-500">
              Versi terpasang {APP_VERSION_LABEL} · {runtimeLabel}
            </p>
          </div>

          <button
            type="button"
            onClick={onClose}
            aria-label="Tutup catatan perubahan"
            className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-md text-slate-500 transition-colors hover:bg-slate-100 hover:text-slate-900 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900"
          >
            <X className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>

        {/* Optional release filter bar when multiple releases exist */}
        {documentData.releases.length > 1 && (
          <div className="flex items-center gap-1.5 overflow-x-auto border-b border-slate-200 bg-slate-50 px-5 py-2.5 sm:px-6">
            <button
              type="button"
              onClick={() => setSelectedReleaseId('all')}
              className={`rounded-md px-2.5 py-1 text-xs font-medium whitespace-nowrap transition-colors ${
                selectedReleaseId === 'all'
                  ? 'bg-slate-900 text-white'
                  : 'text-slate-600 hover:bg-slate-200/70 hover:text-slate-900'
              }`}
            >
              Semua Versi ({documentData.releases.length})
            </button>
            {documentData.releases.map((release) => (
              <button
                key={release.id}
                type="button"
                onClick={() => setSelectedReleaseId(release.id)}
                className={`rounded-md px-2.5 py-1 font-mono text-xs font-medium whitespace-nowrap transition-colors ${
                  selectedReleaseId === release.id
                    ? 'bg-slate-900 text-white'
                    : 'text-slate-600 hover:bg-slate-200/70 hover:text-slate-900'
                }`}
              >
                {release.isUnreleased ? 'Unreleased' : `v${release.version}`}
              </button>
            ))}
          </div>
        )}

        {/* Scrollable Content */}
        <div className="min-h-0 flex-1 overflow-y-auto bg-slate-50/60 px-5 py-4 sm:px-6 sm:py-5">
          {documentData.intro && (
            <p className="mb-4 text-xs leading-relaxed text-slate-600">
              <InlineMarkdownText text={documentData.intro} />
            </p>
          )}

          {visibleReleases.length > 0 ? (
            <div className="space-y-4">
              {visibleReleases.map((release) => (
                <ReleaseSectionCard key={release.id} release={release} />
              ))}
            </div>
          ) : (
            <div className="rounded-md border border-slate-200 bg-white p-6 text-center text-sm text-slate-500">
              Belum ada catatan perubahan yang tersedia.
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 bg-white px-5 py-3.5 sm:px-6">
          <div className="flex items-center gap-1.5 text-xs text-slate-500">
            <FileText className="h-3.5 w-3.5 text-slate-400" aria-hidden="true" />
            <span className="font-mono">CHANGELOG.md</span>
          </div>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={handleCopyMarkdown}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 hover:text-slate-900 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900"
            >
              {copied ? (
                <>
                  <Check className="h-3.5 w-3.5 text-emerald-600" aria-hidden="true" />
                  <span>Tersalin</span>
                </>
              ) : (
                <>
                  <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Salin Markdown</span>
                </>
              )}
            </button>
            <button
              type="button"
              onClick={onClose}
              className="rounded-md bg-slate-900 px-4 py-1.5 text-xs font-medium text-white transition-colors hover:bg-slate-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900"
            >
              Tutup
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
