import {
  getDocument,
  GlobalWorkerOptions,
  VerbosityLevel,
} from 'pdfjs-dist/legacy/build/pdf.mjs';
import pdfWorkerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.mjs?url';
import type { BlockKind, BlockStyle, DocBlock, DocMetadata, ParsedDocument } from '../types/diff';

const MAX_PDF_BYTES = 100 * 1024 * 1024; // 100 MB safety guard

let workerConfigured = false;

function ensurePdfWorkerConfigured(): void {
  if (workerConfigured) return;
  workerConfigured = true;
  if (typeof window !== 'undefined' && typeof Worker !== 'undefined') {
    GlobalWorkerOptions.workerSrc = pdfWorkerUrl;
  }
}

/**
 * Opens a PDF.js loading task using a detached byte copy with offline worker configuration.
 */
export function openPdfDocument(bytes: Uint8Array) {
  ensurePdfWorkerConfigured();
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return getDocument({
    data: copy,
    useSystemFonts: true,
    verbosity: VerbosityLevel.ERRORS,
  });
}

/**
 * Checks for the standard "%PDF-" magic header within the first 1024 bytes.
 */
export function isPdfSignature(bytes: Uint8Array): boolean {
  const limit = Math.min(bytes.byteLength, 1024);
  for (let i = 0; i <= limit - 5; i++) {
    if (
      bytes[i] === 0x25 && // %
      bytes[i + 1] === 0x50 && // P
      bytes[i + 2] === 0x44 && // D
      bytes[i + 3] === 0x46 && // F
      bytes[i + 4] === 0x2d // -
    ) {
      return true;
    }
  }
  return false;
}

export interface PdfPositionedSpan {
  str: string;
  x: number;
  y: number;
  width: number;
  height: number;
  fontName: string;
  fontFamily?: string;
}

export interface PdfVisualLine {
  y: number;
  xStart: number;
  xEnd: number;
  fontSizePt: number;
  text: string;
  columns?: string[];
  style: BlockStyle;
  pageNumber: number;
}

const LIST_PREFIX_RE = /^\s*(?:[•▪◦‣●○■□–—-]\s+|\d+[.)]\s+|[a-zA-Z][.)]\s+)/;

function normalizePdfFontFamily(rawFontName: string, styleFamily?: string): string | undefined {
  // Strip PDF font subset prefix like "ABCDEE+Helvetica-Bold"
  const withoutSubset = rawFontName.replace(/^[A-Z]{6}\+/, '');
  const base = withoutSubset
    .replace(/[-,](?:BoldItalic|BoldOblique|Bold|Italic|Oblique|Regular|Medium|Light|Semibold|SemiBold|Black|MT|PSMT)+$/i, '')
    .trim();

  if (base && !/^g_d\d+_f\d+$/i.test(base) && !/^F\d+$/i.test(base)) {
    return base;
  }
  if (styleFamily && styleFamily !== 'sans-serif' && styleFamily !== 'serif' && styleFamily !== 'monospace') {
    return styleFamily;
  }
  return undefined;
}

function inferStyleFromSpan(span: PdfPositionedSpan): BlockStyle {
  const probe = `${span.fontName} ${span.fontFamily ?? ''}`;
  const bold = /(?:^|[-_,\s+])(bold|black|heavy|semibold|demi|extrabold)(?:$|[-_,\s])/i.test(
    probe,
  );
  const italic = /(?:^|[-_,\s+])(italic|oblique|slant)(?:$|[-_,\s])/i.test(probe);
  const fontSizePt = Math.max(6, Math.round(span.height * 2) / 2);
  const fontFamily = normalizePdfFontFamily(span.fontName, span.fontFamily);

  const style: BlockStyle = { fontSizePt };
  if (bold) style.bold = true;
  if (italic) style.italic = true;
  if (fontFamily) style.fontFamily = fontFamily;
  return style;
}

function buildVisualLinesForPage(spans: PdfPositionedSpan[], pageNumber: number): PdfVisualLine[] {
  // Ignore PDF.js synthetic whitespace spacer spans so geometric column gaps stay accurate
  const nonEmpty = spans.filter((s) => s.str.trim().length > 0);
  if (nonEmpty.length === 0) return [];

  // Sort top-to-bottom (higher PDF Y first), then left-to-right (lower X first)
  const sorted = nonEmpty.toSorted((a, b) => {
    const tol = Math.max(2.5, Math.min(a.height, b.height) * 0.45);
    if (Math.abs(a.y - b.y) > tol) return b.y - a.y;
    return a.x - b.x;
  });

  // Group spans sharing the same visual baseline
  const clusters: PdfPositionedSpan[][] = [];
  for (const span of sorted) {
    const lastCluster = clusters[clusters.length - 1];
    if (!lastCluster) {
      clusters.push([span]);
      continue;
    }
    const ref = lastCluster[0];
    const tol = Math.max(2.5, Math.min(ref.height, span.height) * 0.48);
    if (Math.abs(span.y - ref.y) <= tol) {
      lastCluster.push(span);
    } else {
      clusters.push([span]);
    }
  }

  const lines: PdfVisualLine[] = [];
  for (const cluster of clusters) {
    cluster.sort((a, b) => a.x - b.x);

    let lineText = '';
    const columns: string[] = [];
    let currentCol = '';
    let prevEndX: number | null = null;

    // Track weighted dominant style by non-whitespace character count
    let boldChars = 0;
    let italicChars = 0;
    let totalVisibleChars = 0;
    let weightedFontSize = 0;
    let dominantFamily: string | undefined;
    let dominantFamilyChars = 0;
    const familyCounts = new Map<string, number>();

    let xStart = cluster[0].x;
    let xEnd = cluster[0].x + cluster[0].width;
    let avgY = 0;

    for (const span of cluster) {
      avgY += span.y;
      xStart = Math.min(xStart, span.x);
      xEnd = Math.max(xEnd, span.x + span.width);

      const spanStyle = inferStyleFromSpan(span);
      const visLen = span.str.replace(/\s+/g, '').length;
      if (visLen > 0) {
        totalVisibleChars += visLen;
        weightedFontSize += (spanStyle.fontSizePt ?? 11) * visLen;
        if (spanStyle.bold) boldChars += visLen;
        if (spanStyle.italic) italicChars += visLen;
        if (spanStyle.fontFamily) {
          const nextCount = (familyCounts.get(spanStyle.fontFamily) ?? 0) + visLen;
          familyCounts.set(spanStyle.fontFamily, nextCount);
          if (nextCount > dominantFamilyChars) {
            dominantFamilyChars = nextCount;
            dominantFamily = spanStyle.fontFamily;
          }
        }
      }

      if (prevEndX !== null) {
        const gap = span.x - prevEndX;
        const refSize = Math.max(span.height, 8);
        if (gap >= refSize * 2.2) {
          // Wide horizontal gap indicates a column/tab break
          const trimmedCol = currentCol.trim();
          if (trimmedCol.length > 0) {
            columns.push(trimmedCol);
          }
          currentCol = span.str;
          lineText = lineText.trimEnd() + '\t' + span.str.trimStart();
        } else if (
          gap >= refSize * 0.18 &&
          lineText.length > 0 &&
          !lineText.endsWith(' ') &&
          !lineText.endsWith('\t') &&
          !span.str.startsWith(' ')
        ) {
          lineText += ' ' + span.str;
          currentCol += ' ' + span.str;
        } else {
          lineText += span.str;
          currentCol += span.str;
        }
      } else {
        lineText += span.str;
        currentCol += span.str;
      }

      prevEndX = Math.max(prevEndX ?? span.x, span.x + span.width);
    }

    const cleaned = lineText.replace(/\u00A0/g, ' ').trim();
    if (!cleaned) continue;

    if (columns.length > 0) {
      const lastCol = currentCol.trim();
      if (lastCol.length > 0) columns.push(lastCol);
    }

    const fontSizePt =
      totalVisibleChars > 0
        ? Math.round((weightedFontSize / totalVisibleChars) * 2) / 2
        : Math.max(6, Math.round(cluster[0].height * 2) / 2);

    const style: BlockStyle = { fontSizePt };
    if (totalVisibleChars > 0 && boldChars / totalVisibleChars >= 0.5) style.bold = true;
    if (totalVisibleChars > 0 && italicChars / totalVisibleChars >= 0.5) style.italic = true;
    if (dominantFamily) style.fontFamily = dominantFamily;

    lines.push({
      y: avgY / cluster.length,
      xStart,
      xEnd,
      fontSizePt,
      text: cleaned,
      columns: columns.length >= 2 ? columns : undefined,
      style,
      pageNumber,
    });
  }

  return lines;
}

function computeMedianBodyFontSize(lines: PdfVisualLine[]): number {
  const weightedSizes: Array<{ size: number; weight: number }> = [];
  let totalWeight = 0;
  for (const line of lines) {
    const w = Math.max(1, line.text.length);
    weightedSizes.push({ size: line.fontSizePt, weight: w });
    totalWeight += w;
  }
  if (weightedSizes.length === 0) return 11;
  weightedSizes.sort((a, b) => a.size - b.size);
  const half = totalWeight / 2;
  let acc = 0;
  for (const item of weightedSizes) {
    acc += item.weight;
    if (acc >= half) return item.size;
  }
  return weightedSizes[weightedSizes.length - 1].size;
}

function classifyLineKind(line: PdfVisualLine, bodyFontSize: number): BlockKind {
  if (LIST_PREFIX_RE.test(line.text)) return 'list';
  if (line.fontSizePt >= bodyFontSize * 1.35 && line.text.length <= 160) return 'heading1';
  if (line.fontSizePt >= bodyFontSize * 1.15 && line.text.length <= 160) return 'heading2';
  if (line.style.bold && line.fontSizePt >= bodyFontSize * 1.05 && line.text.length <= 120) {
    return 'heading3';
  }
  return 'paragraph';
}

function joinWrappedLines(prev: string, next: string): string {
  if (prev.endsWith('\u00AD')) return prev + next;
  if (prev.endsWith('-') && !prev.endsWith(' -') && /^[a-z]/.test(next)) {
    return prev + next;
  }
  return `${prev} ${next}`;
}

/**
 * Converts extracted per-page positioned PDF text spans into structured DocBlocks
 * (headings, lists, multi-column tables, and merged paragraphs) ready for diffing.
 */
export function buildBlocksFromPdfPages(pages: PdfPositionedSpan[][]): DocBlock[] {
  const allLines: PdfVisualLine[] = [];
  for (let p = 0; p < pages.length; p++) {
    const pageLines = buildVisualLinesForPage(pages[p], p + 1);
    allLines.push(...pageLines);
  }

  if (allLines.length === 0) return [];

  const bodyFontSize = computeMedianBodyFontSize(allLines);
  const blocks: DocBlock[] = [];
  let blockId = 0;
  let i = 0;

  while (i < allLines.length) {
    const line = allLines[i];

    // Group 2+ consecutive multi-column lines on the same page with matching column count into a table block
    if (line.columns && line.columns.length >= 2) {
      const colCount = line.columns.length;
      let j = i + 1;
      while (
        j < allLines.length &&
        allLines[j].pageNumber === line.pageNumber &&
        allLines[j].columns &&
        allLines[j].columns!.length === colCount
      ) {
        const verticalGap = allLines[j - 1].y - allLines[j].y;
        const maxRowGap = Math.max(line.fontSizePt * 3.2, 34);
        if (verticalGap < 0 || verticalGap > maxRowGap) break;
        j++;
      }

      if (j - i >= 2) {
        const tableRows: string[][] = [];
        const tableCellStyles: Array<Array<BlockStyle | undefined>> = [];
        for (let k = i; k < j; k++) {
          const cols = allLines[k].columns!;
          tableRows.push(cols);
          const rowStyle = allLines[k].style;
          tableCellStyles.push(cols.map(() => ({ ...rowStyle })));
        }
        blocks.push({
          id: blockId++,
          kind: 'table',
          text: tableRows.map((r) => r.join(' | ')).join('\n'),
          tableRows,
          tableCellStyles,
        });
        i = j;
        continue;
      }
    }

    const kind = classifyLineKind(line, bodyFontSize);
    let text = line.text;
    const style = line.style;
    let prevLine = line;
    let j = i + 1;

    // Merge soft-wrapped lines belonging to the same paragraph or list item
    while (j < allLines.length) {
      const nextLine = allLines[j];
      if (nextLine.pageNumber !== prevLine.pageNumber) break;
      if (nextLine.columns && nextLine.columns.length >= 2) break;

      const nextKind = classifyLineKind(nextLine, bodyFontSize);
      if (nextKind === 'list') break;
      if (kind !== nextKind && !(kind === 'list' && nextKind === 'paragraph')) break;

      const verticalGap = prevLine.y - nextLine.y;
      const lineHeight = Math.max(prevLine.fontSizePt, nextLine.fontSizePt, 9);
      // Paragraph break if vertical distance is noticeably larger than normal line leading
      if (verticalGap < 0 || verticalGap > lineHeight * 1.65) break;

      // Break if font size or bold emphasis changed noticeably
      if (Math.abs(nextLine.fontSizePt - prevLine.fontSizePt) > 1) break;
      if (Boolean(nextLine.style.bold) !== Boolean(prevLine.style.bold)) break;

      // Break headings after a single line unless tightly wrapped at same size
      if (
        (kind === 'heading1' || kind === 'heading2' || kind === 'heading3') &&
        verticalGap > lineHeight * 1.4
      ) {
        break;
      }

      // Detect first-line indent starting a new paragraph
      if (kind === 'paragraph' && nextLine.xStart - line.xStart > lineHeight * 1.2) {
        break;
      }

      text = joinWrappedLines(text, nextLine.text);
      prevLine = nextLine;
      j++;
    }

    blocks.push({
      id: blockId++,
      kind,
      text,
      style,
    });
    i = j;
  }

  return blocks;
}

function parsePdfDate(raw?: string): string | undefined {
  if (!raw) return undefined;
  // Standard PDF date format: D:YYYYMMDDHHmmSS...
  const m = /^D:(\d{4})(\d{2})?(\d{2})?(\d{2})?(\d{2})?(\d{2})?/.exec(raw.trim());
  if (!m) return raw.trim() || undefined;
  const [, y, mo = '01', d = '01', h = '00', mi = '00', s = '00'] = m;
  return `${y}-${mo}-${d}T${h}:${mi}:${s}Z`;
}

/**
 * Parses a binary .pdf document locally using PDF.js and extracts structured
 * DocBlocks, metadata, page count, and word count — 100% offline.
 */
export async function parsePdfBuffer(
  bytes: Uint8Array,
  fileName: string,
  fileSize?: number,
): Promise<ParsedDocument> {
  const startTime = typeof performance !== 'undefined' ? performance.now() : Date.now();

  if (bytes.byteLength > MAX_PDF_BYTES) {
    throw new Error(
      `Ukuran berkas "${fileName}" melebihi batas aman pemrosesan lokal (100 MB).`,
    );
  }

  if (!isPdfSignature(bytes)) {
    throw new Error(
      `Berkas "${fileName}" bukan dokumen PDF yang valid. Pastikan Anda memilih berkas .pdf atau .docx.`,
    );
  }

  const rawPdfBytes = new Uint8Array(bytes.byteLength);
  rawPdfBytes.set(bytes);

  const loadingTask = openPdfDocument(bytes);

  let pdfDoc: Awaited<typeof loadingTask.promise> | null = null;
  try {
    pdfDoc = await loadingTask.promise;
    const pageCount = pdfDoc.numPages;

    const pages: PdfPositionedSpan[][] = [];
    for (let pageNum = 1; pageNum <= pageCount; pageNum++) {
      const page = await pdfDoc.getPage(pageNum);
      try {
        const textContent = await page.getTextContent();
        const styles = textContent.styles as Record<string, { fontFamily?: string } | undefined>;
        const spans: PdfPositionedSpan[] = [];

        for (const item of textContent.items) {
          if (!('str' in item)) continue;
          const t = item.transform;
          const x = t[4] ?? 0;
          const y = t[5] ?? 0;
          const height = Math.abs(item.height) > 0 ? Math.abs(item.height) : Math.hypot(t[0], t[1]);
          const fontStyle = styles?.[item.fontName];
          spans.push({
            str: item.str,
            x,
            y,
            width: item.width ?? 0,
            height: height || 11,
            fontName: item.fontName ?? '',
            fontFamily: fontStyle?.fontFamily,
          });
        }
        pages.push(spans);
      } finally {
        page.cleanup();
      }
    }

    const blocks = buildBlocksFromPdfPages(pages);
    if (blocks.length === 0) {
      throw new Error(
        `Berkas PDF "${fileName}" tidak memiliki lapisan teks yang dapat dibaca (kemungkinan hasil pindaian/gambar tanpa OCR).`,
      );
    }

    const metadata: DocMetadata = {};
    try {
      const meta = await pdfDoc.getMetadata();
      const info = (meta?.info ?? {}) as Record<string, unknown>;
      if (typeof info.Title === 'string' && info.Title.trim()) {
        metadata.title = info.Title.trim();
      }
      if (typeof info.Author === 'string' && info.Author.trim()) {
        metadata.creator = info.Author.trim();
      }
      if (typeof info.ModDate === 'string' && info.ModDate.trim()) {
        metadata.modified = parsePdfDate(info.ModDate);
      }
    } catch {
      // Metadata is optional; ignore malformed info dictionaries
    }

    let wordCount = 0;
    let tableCount = 0;
    for (const block of blocks) {
      if (block.kind === 'table') tableCount++;
      const trimmed = block.text.trim();
      if (trimmed) {
        wordCount += trimmed.split(/\s+/).length;
      }
    }

    const endTime = typeof performance !== 'undefined' ? performance.now() : Date.now();
    return {
      fileName,
      fileSize: fileSize ?? bytes.byteLength,
      format: 'pdf',
      pageCount,
      blocks,
      wordCount,
      tableCount,
      imageCount: 0,
      parseTimeMs: Math.max(1, Math.round((endTime - startTime) * 10) / 10),
      metadata,
      rawPdfBytes,
    };
  } catch (err) {
    if (err instanceof Error) {
      if (err.name === 'PasswordException') {
        throw new Error(
          `Dokumen PDF "${fileName}" dilindungi kata sandi dan tidak dapat dibaca tanpa membuka proteksinya terlebih dahulu.`,
          { cause: err },
        );
      }
      if (
        err.message.includes('tidak memiliki lapisan teks') ||
        err.message.includes('bukan dokumen PDF') ||
        err.message.includes('melebihi batas aman')
      ) {
        throw err;
      }
    }
    throw new Error(
      `Gagal membaca berkas PDF "${fileName}". Pastikan berkas tidak rusak dan berformat .pdf yang valid.`,
      { cause: err },
    );
  } finally {
    await loadingTask.destroy();
  }
}
