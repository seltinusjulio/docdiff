import { useCallback, useEffect, useRef, useState } from 'react';
import { ChangelogModal } from './components/ChangelogModal';
import { ComparisonWorkspace } from './components/ComparisonWorkspace';
import { ExportPdfModal } from './components/ExportPdfModal';
import { OfflineIndicator } from './components/PWAInstallButton';
import { TopBar } from './components/TopBar';
import { UploadWorkbench } from './components/UploadWorkbench';
import { computeDiffAsync, parseDocumentAsync } from './engine/diffService';
import {
  generateSampleDocxPair,
  SAMPLE_PRESETS,
  type SamplePresetMeta,
} from './engine/sampleDocuments';
import type {
  CompareMode,
  DiffOptions,
  DiffResult,
  DocumentFormat,
  ParsedDocument,
} from './types/diff';
import { isTauriDesktop, saveBinaryFile } from './utils/desktopBridge';
import { useEmbeddedDocumentFonts } from './utils/embeddedFontLoader';

async function saveSampleBinary(
  buffer: ArrayBuffer,
  fileName: string,
  format: DocumentFormat = 'docx',
): Promise<boolean> {
  const isPdf = format === 'pdf' || fileName.toLowerCase().endsWith('.pdf');
  const result = await saveBinaryFile({
    bytes: new Uint8Array(buffer),
    fileName,
    mimeType: isPdf
      ? 'application/pdf'
      : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    filterName: isPdf ? 'Dokumen PDF (.pdf)' : 'Dokumen Word (.docx)',
    extensions: [isPdf ? 'pdf' : 'docx'],
  });
  return result.saved;
}

export default function App() {
  const [docA, setDocA] = useState<ParsedDocument | null>(null);
  const [docB, setDocB] = useState<ParsedDocument | null>(null);
  const [diffResult, setDiffResult] = useState<DiffResult | null>(null);
  const [options, setOptions] = useState<DiffOptions>(() => {
    const modeParam =
      typeof window !== 'undefined'
        ? new URLSearchParams(window.location.search).get('mode')
        : null;
    return {
      mode: modeParam === 'text' ? 'text' : 'full',
      ignoreWhitespace: false,
      ignoreCase: false,
      ignoreSoftHyphen: false,
    };
  });

  const [loadingState, setLoadingState] = useState({ A: false, B: false, preset: false });
  const [comparing, setComparing] = useState(false);
  const [recalculating, setRecalculating] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [pdfModalOpen, setPdfModalOpen] = useState(false);
  const [changelogModalOpen, setChangelogModalOpen] = useState(false);
  const [mobileSidebarOpen, setMobileSidebarOpen] = useState(false);

  const compareSeqRef = useRef(0);
  const parseSeqRef = useRef({ A: 0, B: 0 });

  useEmbeddedDocumentFonts(docA?.embeddedFonts, docB?.embeddedFonts);

  const runComparison = useCallback(
    async (
      left: ParsedDocument,
      right: ParsedDocument,
      opts: DiffOptions,
      isRecalc = false,
      commitDocs?: { docA: ParsedDocument; docB: ParsedDocument },
    ) => {
      const reqSeq = ++compareSeqRef.current;
      setErrorMessage(null);
      if (isRecalc) setRecalculating(true);
      else setComparing(true);

      try {
        const result = await computeDiffAsync(left.blocks, right.blocks, opts);
        if (reqSeq !== compareSeqRef.current) return;
        if (commitDocs) {
          setDocA(commitDocs.docA);
          setDocB(commitDocs.docB);
        }
        setDiffResult(result);
      } catch (err) {
        if (reqSeq !== compareSeqRef.current) return;
        setErrorMessage(
          err instanceof Error ? err.message : 'Terjadi kesalahan saat membandingkan dokumen.',
        );
      } finally {
        if (reqSeq === compareSeqRef.current) {
          setComparing(false);
          setRecalculating(false);
        }
      }
    },
    [],
  );

  const handleFileSelected = useCallback(async (side: 'A' | 'B', file: File) => {
    const reqSeq = ++parseSeqRef.current[side];
    setErrorMessage(null);
    setLoadingState((prev) => ({ ...prev, [side]: true }));
    try {
      const buffer = await file.arrayBuffer();
      const parsed = await parseDocumentAsync(buffer, file.name, file.size);
      if (reqSeq !== parseSeqRef.current[side]) return;
      if (side === 'A') setDocA(parsed);
      else setDocB(parsed);
    } catch (err) {
      if (reqSeq !== parseSeqRef.current[side]) return;
      setErrorMessage(
        err instanceof Error
          ? err.message
          : `Gagal membaca berkas "${file.name}". Pastikan berkas berformat .docx atau .pdf.`,
      );
    } finally {
      if (reqSeq === parseSeqRef.current[side]) {
        setLoadingState((prev) => ({ ...prev, [side]: false }));
      }
    }
  }, []);

  const handleClearSide = useCallback((side: 'A' | 'B') => {
    parseSeqRef.current[side]++;
    setErrorMessage(null);
    setLoadingState((prev) => ({ ...prev, [side]: false }));
    if (side === 'A') setDocA(null);
    else setDocB(null);
  }, []);

  const handleSwapDocs = useCallback(() => {
    const nextA = docB;
    const nextB = docA;
    if (diffResult && nextA && nextB) {
      // Commit swapped documents atomically alongside their freshly computed diff
      // so the workspace never flashes mismatched A/B headers against stale diff rows.
      void runComparison(nextA, nextB, options, true, { docA: nextA, docB: nextB });
      return;
    }
    setDocA(nextA);
    setDocB(nextB);
  }, [docA, docB, diffResult, options, runComparison]);

  const handleStartCompare = useCallback(() => {
    if (!docA || !docB) {
      setErrorMessage(
        'Mohon pilih kedua berkas DOCX atau PDF (Dokumen Asli dan Dokumen Revisi) terlebih dahulu.',
      );
      return;
    }
    void runComparison(docA, docB, options, false);
  }, [docA, docB, options, runComparison]);

  const handleLoadPreset = useCallback(
    async (presetId: SamplePresetMeta['id'], optionOverrides?: Partial<DiffOptions>) => {
      const reqSeq = ++compareSeqRef.current;
      setErrorMessage(null);
      setLoadingState((prev) => ({ ...prev, preset: true }));
      setComparing(true);
      try {
        // Yield one paint frame so loading UI renders smoothly before generating large sample buffers
        await new Promise<void>((resolve) => {
          if (typeof requestAnimationFrame === 'function') {
            requestAnimationFrame(() => resolve());
          } else {
            setTimeout(resolve, 0);
          }
        });
        if (reqSeq !== compareSeqRef.current) return;

        const { meta, oldBuffer, newBuffer } = generateSampleDocxPair(presetId);
        const effectiveOptions: DiffOptions = {
          ...options,
          ...meta.recommendedOptions,
          ...optionOverrides,
        };
        setOptions(effectiveOptions);

        const [parsedA, parsedB] = await Promise.all([
          parseDocumentAsync(oldBuffer, meta.originalName, oldBuffer.byteLength),
          parseDocumentAsync(newBuffer, meta.revisedName, newBuffer.byteLength),
        ]);
        if (reqSeq !== compareSeqRef.current) return;
        const result = await computeDiffAsync(parsedA.blocks, parsedB.blocks, effectiveOptions);
        if (reqSeq !== compareSeqRef.current) return;
        setDocA(parsedA);
        setDocB(parsedB);
        setDiffResult(result);
      } catch (err) {
        if (reqSeq !== compareSeqRef.current) return;
        setErrorMessage(
          err instanceof Error ? err.message : 'Gagal memuat contoh dokumen.',
        );
      } finally {
        if (reqSeq === compareSeqRef.current) {
          setLoadingState((prev) => ({ ...prev, preset: false }));
          setComparing(false);
        }
      }
    },
    [options],
  );

  const handleDownloadSamplePair = useCallback((presetId: SamplePresetMeta['id']) => {
    const { meta, oldBuffer, newBuffer } = generateSampleDocxPair(presetId);
    const fmt: DocumentFormat = meta.format ?? 'docx';
    if (isTauriDesktop()) {
      void (async () => {
        try {
          const savedA = await saveSampleBinary(oldBuffer, meta.originalName, fmt);
          if (savedA) {
            await saveSampleBinary(newBuffer, meta.revisedName, fmt);
          }
        } catch (err) {
          setErrorMessage(
            err instanceof Error ? err.message : 'Gagal menyimpan contoh berkas.',
          );
        }
      })();
      return;
    }
    void saveSampleBinary(oldBuffer, meta.originalName, fmt);
    setTimeout(() => {
      void saveSampleBinary(newBuffer, meta.revisedName, fmt);
    }, 250);
  }, []);

  const handleChangeOptions = useCallback(
    (next: DiffOptions) => {
      setOptions(next);
      if (docA && docB && diffResult) {
        void runComparison(docA, docB, next, true);
      }
    },
    [docA, docB, diffResult, runComparison],
  );

  const handleReset = useCallback(() => {
    compareSeqRef.current++;
    setDiffResult(null);
    setPdfModalOpen(false);
    setMobileSidebarOpen(false);
    setErrorMessage(null);
  }, []);

  const didAutostartRef = useRef(false);

  // Optional ?autostart=1 (or ?autostart=<presetId>) convenience query for direct workspace launch
  useEffect(() => {
    if (didAutostartRef.current) return;
    const params = new URLSearchParams(window.location.search);
    const auto = params.get('autostart');
    if (!auto) return;
    const matchedPreset =
      auto === '1'
        ? SAMPLE_PRESETS[0]
        : SAMPLE_PRESETS.find((item) => item.id === auto) ?? null;
    if (!matchedPreset) return;

    const modeParam = params.get('mode');
    const urlOverride: Partial<DiffOptions> | undefined =
      modeParam === 'full' || modeParam === 'text' ? { mode: modeParam } : undefined;

    const timer = window.setTimeout(() => {
      if (didAutostartRef.current) return;
      didAutostartRef.current = true;
      void handleLoadPreset(matchedPreset.id, urlOverride);
    }, 0);
    return () => window.clearTimeout(timer);
  }, [handleLoadPreset]);

  const isComparingView = Boolean(docA && docB && diffResult);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <TopBar
        mode={isComparingView ? 'compare' : 'upload'}
        docAName={docA?.fileName}
        docBName={docB?.fileName}
        onReset={handleReset}
        onOpenPdfModal={() => setPdfModalOpen(true)}
        onOpenChangelog={() => setChangelogModalOpen(true)}
        onLoadQuickSample={() => void handleLoadPreset('pks')}
        onToggleMobileSidebar={() => setMobileSidebarOpen((v) => !v)}
        mobileSidebarOpen={mobileSidebarOpen}
      />

      {isComparingView && docA && docB && diffResult ? (
        <>
          <ComparisonWorkspace
            docA={docA}
            docB={docB}
            diff={diffResult}
            options={options}
            recalculating={recalculating || comparing}
            errorMessage={errorMessage}
            onDismissError={() => setErrorMessage(null)}
            mobileSidebarOpen={mobileSidebarOpen}
            onCloseMobileSidebar={() => setMobileSidebarOpen(false)}
            onChangeOptions={handleChangeOptions}
            onSwapDocs={handleSwapDocs}
          />
          <ExportPdfModal
            open={pdfModalOpen}
            docA={docA}
            docB={docB}
            diff={diffResult}
            onClose={() => setPdfModalOpen(false)}
          />
        </>
      ) : (
        <UploadWorkbench
          docA={docA}
          docB={docB}
          compareMode={options.mode}
          loadingA={loadingState.A}
          loadingB={loadingState.B}
          loadingPreset={loadingState.preset}
          comparing={comparing}
          errorMessage={errorMessage}
          onChangeCompareMode={(mode: CompareMode) =>
            setOptions((prev) => ({ ...prev, mode }))
          }
          onFileSelected={(side, file) => void handleFileSelected(side, file)}
          onClearSide={handleClearSide}
          onSwapDocs={handleSwapDocs}
          onStartCompare={handleStartCompare}
          onLoadPreset={(id) => void handleLoadPreset(id)}
          onDownloadSamplePair={handleDownloadSamplePair}
          onOpenChangelog={() => setChangelogModalOpen(true)}
        />
      )}

      <ChangelogModal
        open={changelogModalOpen}
        onClose={() => setChangelogModalOpen(false)}
      />

      <OfflineIndicator />
    </div>
  );
}
