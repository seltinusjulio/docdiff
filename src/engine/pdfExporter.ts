import { jsPDF } from 'jspdf';
import type {
  DiffResult,
  DiffRow,
  DocBlock,
  ParsedDocument,
  PdfExportOptions,
  TableCellDiff,
  TableDiffRow,
  WordSpan,
} from '../types/diff';
import { computePagePixelDiff, type VisualDiffRegion } from '../utils/pdfVisualDiff';
import {
  describeWhitespaceDiffNote,
  hasWhitespaceOrTabDiff,
  tokenizeChangedSpanForDisplay,
  tokenizeEqualSpanForDisplay,
} from '../utils/whitespaceDiff';

type RgbColor = readonly [number, number, number];

type AtomKind =
  | 'equal'
  | 'delete'
  | 'insert'
  | 'delete-ws'
  | 'insert-ws'
  | 'equal-tab'
  | 'note-ws'
  | 'note-style';

interface StyledAtom {
  text: string;
  kind: AtomKind;
  isLineBreak?: boolean;
}

interface RichSegment {
  text: string;
  kind: AtomKind;
}

type RichLine = RichSegment[];

const COLOR_SLATE_900: RgbColor = [15, 23, 42];
const COLOR_SLATE_700: RgbColor = [51, 65, 85];
const COLOR_SLATE_600: RgbColor = [71, 85, 105];
const COLOR_SLATE_500: RgbColor = [100, 116, 139];
const COLOR_ROSE_TEXT: RgbColor = [159, 18, 57];
const COLOR_ROSE_STRIKE: RgbColor = [190, 18, 60];
const COLOR_ROSE_FILL: RgbColor = [254, 205, 211];
const COLOR_ROSE_WS_FILL: RgbColor = [253, 164, 175];
const COLOR_ROSE_WS_BORDER: RgbColor = [244, 63, 94];
const COLOR_EMERALD_TEXT: RgbColor = [6, 95, 70];
const COLOR_EMERALD_FILL: RgbColor = [167, 243, 208];
const COLOR_EMERALD_WS_FILL: RgbColor = [110, 231, 183];
const COLOR_EMERALD_WS_BORDER: RgbColor = [16, 185, 129];
const COLOR_AMBER_TEXT: RgbColor = [146, 64, 14];
const COLOR_SKY_TEXT: RgbColor = [3, 105, 161];

/**
 * Sanitizes characters outside standard WinAnsi range so jsPDF Helvetica renders crisply
 * without garbled glyphs. Preserves `\t` when `preserveTabs` is true so callers can render
 * explicit `[TAB]` markers before falling back to spaces.
 */
function sanitizePdfText(text: string, preserveTabs = false): string {
  const cleaned = text
    .replace(/\u00AD[ \t]*\r?\n[ \t]*/g, '')
    .replace(/\u00AD/g, '')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/\u2014/g, '--')
    .replace(/\u2013/g, '-')
    .replace(/\u2212/g, '-')
    .replace(/\u2192/g, '->')
    .replace(/\u2190/g, '<-')
    .replace(/\u00A0/g, ' ');
  return preserveTabs ? cleaned : cleaned.replace(/\t/g, '    ');
}

function formatDateIndonesian(date: Date): string {
  return new Intl.DateTimeFormat('id-ID', {
    day: '2-digit',
    month: 'long',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  }).format(date);
}

function formatSignedDelta(delta: number): string {
  if (delta > 0) return `+${delta.toLocaleString('id-ID')}`;
  if (delta < 0) return `-${Math.abs(delta).toLocaleString('id-ID')}`;
  return '0';
}

function formatImageLabel(block: DocBlock): string {
  if (!block.image) return block.text;
  const kb =
    block.image.byteLength < 1024
      ? `${block.image.byteLength} B`
      : `${(block.image.byteLength / 1024).toFixed(1)} KB`;
  return `[Gambar: ${block.image.altText || block.image.fileName} (${block.image.fileName}, ${kb})]`;
}

function formatDocMetaLine(doc: ParsedDocument): string {
  const parts: string[] = [];
  if (doc.pageCount && doc.pageCount > 0) {
    parts.push(`${doc.pageCount} halaman`);
  }
  parts.push(`${doc.blocks.length.toLocaleString('id-ID')} bagian`);
  parts.push(`${doc.wordCount.toLocaleString('id-ID')} kata`);
  parts.push(`${doc.tableCount} tabel`);
  if (doc.imageCount > 0) {
    parts.push(`${doc.imageCount} gambar`);
  }
  return parts.join(' · ');
}

function pushTextChunks(out: StyledAtom[], text: string, kind: AtomKind): void {
  if (!text) return;
  const normalized = sanitizePdfText(text, false).replace(/\r\n/g, '\n');
  const rawLines = normalized.split('\n');
  for (let i = 0; i < rawLines.length; i++) {
    if (i > 0) {
      out.push({ text: '', kind, isLineBreak: true });
    }
    const line = rawLines[i];
    if (!line) continue;
    // Split into alternating non-space words and spaces for natural wrapping
    const parts = line.match(/\S+| +/g);
    if (parts) {
      for (const part of parts) {
        out.push({ text: part, kind });
      }
    }
  }
}

function spansToAtoms(spans: WordSpan[], showWhitespaceMarkers: boolean): StyledAtom[] {
  const atoms: StyledAtom[] = [];
  for (const span of spans) {
    if (span.type === 'equal') {
      const tokens = tokenizeEqualSpanForDisplay(span.text, showWhitespaceMarkers);
      for (const tok of tokens) {
        if (tok.kind === 'tab') {
          atoms.push({ text: '[TAB]', kind: 'equal-tab' });
        } else {
          pushTextChunks(atoms, tok.text, 'equal');
        }
      }
    } else {
      const wsKind: AtomKind = span.type === 'delete' ? 'delete-ws' : 'insert-ws';
      const txtKind: AtomKind = span.type === 'delete' ? 'delete' : 'insert';
      const tokens = tokenizeChangedSpanForDisplay(span.text);
      for (const tok of tokens) {
        if (tok.kind === 'tab') {
          atoms.push({ text: '[TAB]', kind: wsKind });
        } else if (tok.kind === 'space') {
          if (showWhitespaceMarkers) {
            atoms.push({ text: '\u00B7', kind: wsKind });
          } else {
            pushTextChunks(atoms, ' ', txtKind);
          }
        } else if (tok.kind === 'newline') {
          atoms.push({ text: '', kind: txtKind, isLineBreak: true });
        } else {
          pushTextChunks(atoms, tok.text, txtKind);
        }
      }
    }
  }
  return atoms;
}

function needsListBulletPrefix(block: DocBlock): boolean {
  return block.kind === 'list' && !/^[-*\u2022]\s/.test(block.text.trimStart());
}

function appendRowNotes(
  atoms: StyledAtom[],
  wsNote: string | null,
  styleChanges?: string[],
): void {
  if (wsNote) {
    if (atoms.length > 0) atoms.push({ text: '', kind: 'note-ws', isLineBreak: true });
    pushTextChunks(atoms, `[Spasi & Tab: ${wsNote}]`, 'note-ws');
  }
  if (styleChanges && styleChanges.length > 0) {
    if (atoms.length > 0) atoms.push({ text: '', kind: 'note-style', isLineBreak: true });
    pushTextChunks(atoms, `[Format & media: ${styleChanges.join(' | ')}]`, 'note-style');
  }
}

function buildSplitAtomsForSide(row: DiffRow, side: 'old' | 'new'): StyledAtom[] {
  const block = side === 'old' ? row.oldBlock : row.newBlock;
  if (!block) return [];

  const atoms: StyledAtom[] = [];
  const wsNote =
    side === 'new' && row.type === 'modify'
      ? describeWhitespaceDiffNote(row.oldSpans, row.newSpans)
      : null;

  if (block.kind === 'image') {
    const kind: AtomKind =
      row.type === 'delete' ? 'delete' : row.type === 'insert' ? 'insert' : 'equal';
    pushTextChunks(atoms, formatImageLabel(block), kind);
    if (side === 'new') {
      appendRowNotes(atoms, wsNote, row.styleChanges);
    }
    return atoms;
  }

  if (needsListBulletPrefix(block)) {
    atoms.push({ text: '- ', kind: 'equal' });
  }

  const spans = side === 'old' ? row.oldSpans : row.newSpans;
  if (row.type === 'modify' && !row.isStyleOnlyChange && spans && spans.length > 0) {
    const hasWs = hasWhitespaceOrTabDiff(row.oldSpans, row.newSpans);
    atoms.push(...spansToAtoms(spans, hasWs));
  } else if (row.type === 'delete' && side === 'old') {
    atoms.push(...spansToAtoms([{ type: 'delete', text: block.text }], false));
  } else if (row.type === 'insert' && side === 'new') {
    atoms.push(...spansToAtoms([{ type: 'insert', text: block.text }], false));
  } else {
    pushTextChunks(atoms, block.text, 'equal');
  }

  if (side === 'new') {
    appendRowNotes(atoms, wsNote, row.styleChanges);
  }
  return atoms;
}

function buildUnifiedAtoms(row: DiffRow): StyledAtom[] {
  const atoms: StyledAtom[] = [];
  const block = row.newBlock ?? row.oldBlock;

  if (block?.kind === 'image') {
    const kind: AtomKind =
      row.type === 'delete' ? 'delete' : row.type === 'insert' ? 'insert' : 'equal';
    pushTextChunks(atoms, formatImageLabel(block), kind);
    appendRowNotes(atoms, null, row.styleChanges);
    return atoms;
  }

  if (block && needsListBulletPrefix(block)) {
    atoms.push({ text: '- ', kind: 'equal' });
  }

  if (row.type === 'modify' && !row.isStyleOnlyChange && row.unifiedSpans && row.unifiedSpans.length > 0) {
    const hasWs = hasWhitespaceOrTabDiff(row.oldSpans, row.newSpans);
    atoms.push(...spansToAtoms(row.unifiedSpans, hasWs));
    const wsNote = describeWhitespaceDiffNote(row.oldSpans, row.newSpans);
    appendRowNotes(atoms, wsNote, row.styleChanges);
    return atoms;
  }

  if (row.type === 'delete' && row.oldBlock) {
    atoms.push(...spansToAtoms([{ type: 'delete', text: row.oldBlock.text }], false));
    return atoms;
  }

  if (row.type === 'insert' && row.newBlock) {
    atoms.push(...spansToAtoms([{ type: 'insert', text: row.newBlock.text }], false));
    appendRowNotes(atoms, null, row.styleChanges);
    return atoms;
  }

  if (block) {
    pushTextChunks(atoms, block.text, 'equal');
  }
  appendRowNotes(atoms, null, row.styleChanges);
  return atoms;
}

function appendSegment(line: RichLine, text: string, kind: AtomKind): void {
  if (!text) return;
  const last = line[line.length - 1];
  if (last && last.kind === kind && !kind.endsWith('-ws') && kind !== 'equal-tab') {
    last.text += text;
  } else {
    line.push({ text, kind });
  }
}

function layoutRichLines(
  doc: jsPDF,
  atoms: StyledAtom[],
  maxWidth: number,
  fontSize: number,
  isBold: boolean,
): RichLine[] {
  if (atoms.length === 0) return [];
  const safeMaxW = Math.max(8, maxWidth);
  doc.setFont('helvetica', isBold ? 'bold' : 'normal');
  doc.setFontSize(fontSize);

  const lines: RichLine[] = [[]];
  let currentWidth = 0;

  const startNewLine = () => {
    lines.push([]);
    currentWidth = 0;
  };

  for (const atom of atoms) {
    if (atom.isLineBreak) {
      startNewLine();
      continue;
    }

    const isNote = atom.kind === 'note-ws' || atom.kind === 'note-style';
    const isWsBadge =
      atom.kind === 'delete-ws' || atom.kind === 'insert-ws' || atom.kind === 'equal-tab';
    doc.setFont('helvetica', isWsBadge ? 'bold' : isBold && !isNote ? 'bold' : 'normal');
    doc.setFontSize(isNote ? Math.max(6.8, fontSize - 1) : fontSize);

    const pieceWidth = doc.getTextWidth(atom.text) + (isWsBadge ? 0.8 : 0);
    const currentLine = lines[lines.length - 1];

    // Drop pure regular spaces at the very start of a wrapped line
    if (currentLine.length === 0 && atom.kind === 'equal' && /^ +$/.test(atom.text)) {
      continue;
    }

    if (currentWidth + pieceWidth <= safeMaxW) {
      appendSegment(currentLine, atom.text, atom.kind);
      currentWidth += pieceWidth;
      continue;
    }

    // If piece itself fits on a fresh line, wrap now
    if (pieceWidth <= safeMaxW && currentLine.length > 0) {
      startNewLine();
      if (!(atom.kind === 'equal' && /^ +$/.test(atom.text))) {
        appendSegment(lines[lines.length - 1], atom.text, atom.kind);
        currentWidth = pieceWidth;
      }
      continue;
    }

    // Very long token: split character-by-character so it never overflows the column
    let chunk = '';
    for (const ch of atom.text) {
      const nextChunk = chunk + ch;
      const w = doc.getTextWidth(nextChunk);
      if (currentWidth + w > safeMaxW && (chunk.length > 0 || lines[lines.length - 1].length > 0)) {
        if (chunk.length > 0) {
          appendSegment(lines[lines.length - 1], chunk, atom.kind);
        }
        startNewLine();
        chunk = ch;
      } else {
        chunk = nextChunk;
      }
    }
    if (chunk.length > 0) {
      appendSegment(lines[lines.length - 1], chunk, atom.kind);
      currentWidth += doc.getTextWidth(chunk);
    }
  }

  return lines;
}

function drawRichLines(
  doc: jsPDF,
  lines: RichLine[],
  x: number,
  startY: number,
  lineH: number,
  fontSize: number,
  isBold: boolean,
  baseColor: RgbColor = COLOR_SLATE_900,
): void {
  const fontSizeMm = fontSize * 0.352778;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const baselineY = startY + i * lineH;
    let curX = x;

    for (const seg of line) {
      const isNote = seg.kind === 'note-ws' || seg.kind === 'note-style';
      const isWsBadge =
        seg.kind === 'delete-ws' || seg.kind === 'insert-ws' || seg.kind === 'equal-tab';
      const segFontSize = isNote ? Math.max(6.8, fontSize - 1) : fontSize;
      doc.setFont('helvetica', isWsBadge ? 'bold' : isBold && !isNote ? 'bold' : 'normal');
      doc.setFontSize(segFontSize);

      const textW = doc.getTextWidth(seg.text);
      const padX = isWsBadge ? 0.4 : 0.25;
      const boxH = fontSizeMm * 1.12;
      const boxTop = baselineY - fontSizeMm * 0.84;

      if (seg.kind === 'delete' || seg.kind === 'delete-ws') {
        const fill = seg.kind === 'delete-ws' ? COLOR_ROSE_WS_FILL : COLOR_ROSE_FILL;
        doc.setFillColor(fill[0], fill[1], fill[2]);
        if (seg.kind === 'delete-ws') {
          doc.setDrawColor(COLOR_ROSE_WS_BORDER[0], COLOR_ROSE_WS_BORDER[1], COLOR_ROSE_WS_BORDER[2]);
          doc.setLineWidth(0.18);
          doc.rect(curX, boxTop, textW + padX * 2, boxH, 'FD');
        } else {
          doc.rect(curX - 0.15, boxTop, textW + 0.3, boxH, 'F');
        }
        doc.setTextColor(COLOR_ROSE_TEXT[0], COLOR_ROSE_TEXT[1], COLOR_ROSE_TEXT[2]);
        const drawX = seg.kind === 'delete-ws' ? curX + padX : curX;
        doc.text(seg.text, drawX, baselineY);
        // Strikethrough line across deleted tokens
        doc.setDrawColor(COLOR_ROSE_STRIKE[0], COLOR_ROSE_STRIKE[1], COLOR_ROSE_STRIKE[2]);
        doc.setLineWidth(0.22);
        const strikeY = baselineY - fontSizeMm * 0.28;
        doc.line(drawX, strikeY, drawX + textW, strikeY);
        curX += textW + (seg.kind === 'delete-ws' ? padX * 2 : 0);
      } else if (seg.kind === 'insert' || seg.kind === 'insert-ws') {
        const fill = seg.kind === 'insert-ws' ? COLOR_EMERALD_WS_FILL : COLOR_EMERALD_FILL;
        doc.setFillColor(fill[0], fill[1], fill[2]);
        if (seg.kind === 'insert-ws') {
          doc.setDrawColor(
            COLOR_EMERALD_WS_BORDER[0],
            COLOR_EMERALD_WS_BORDER[1],
            COLOR_EMERALD_WS_BORDER[2],
          );
          doc.setLineWidth(0.18);
          doc.rect(curX, boxTop, textW + padX * 2, boxH, 'FD');
        } else {
          doc.rect(curX - 0.15, boxTop, textW + 0.3, boxH, 'F');
        }
        doc.setTextColor(COLOR_EMERALD_TEXT[0], COLOR_EMERALD_TEXT[1], COLOR_EMERALD_TEXT[2]);
        const drawX = seg.kind === 'insert-ws' ? curX + padX : curX;
        doc.text(seg.text, drawX, baselineY);
        curX += textW + (seg.kind === 'insert-ws' ? padX * 2 : 0);
      } else if (seg.kind === 'equal-tab') {
        doc.setFillColor(226, 232, 240);
        doc.setDrawColor(148, 163, 184);
        doc.setLineWidth(0.15);
        doc.rect(curX, boxTop, textW + padX * 2, boxH, 'FD');
        doc.setTextColor(COLOR_SLATE_600[0], COLOR_SLATE_600[1], COLOR_SLATE_600[2]);
        doc.text(seg.text, curX + padX, baselineY);
        curX += textW + padX * 2;
      } else if (seg.kind === 'note-ws') {
        doc.setTextColor(COLOR_SKY_TEXT[0], COLOR_SKY_TEXT[1], COLOR_SKY_TEXT[2]);
        doc.text(seg.text, curX, baselineY);
        curX += textW;
      } else if (seg.kind === 'note-style') {
        doc.setTextColor(COLOR_AMBER_TEXT[0], COLOR_AMBER_TEXT[1], COLOR_AMBER_TEXT[2]);
        doc.text(seg.text, curX, baselineY);
        curX += textW;
      } else {
        doc.setTextColor(baseColor[0], baseColor[1], baseColor[2]);
        doc.text(seg.text, curX, baselineY);
        curX += textW;
      }
    }
  }
}

function buildCellAtoms(
  cell: TableCellDiff,
  mode: 'split-old' | 'split-new' | 'unified',
): StyledAtom[] {
  const atoms: StyledAtom[] = [];
  if (mode === 'split-old') {
    if (cell.type === 'insert') {
      pushTextChunks(atoms, '-', 'equal');
      return atoms;
    }
    if (cell.type === 'modify' && cell.oldSpans && cell.oldSpans.length > 0) {
      atoms.push(...spansToAtoms(cell.oldSpans, Boolean(cell.hasWhitespaceDiff)));
      return atoms;
    }
    if (cell.type === 'delete') {
      atoms.push(...spansToAtoms([{ type: 'delete', text: cell.oldText ?? '' }], false));
      return atoms;
    }
    pushTextChunks(atoms, cell.oldText ?? '', 'equal');
    return atoms;
  }

  if (mode === 'split-new') {
    if (cell.type === 'delete') {
      pushTextChunks(atoms, '-', 'equal');
      return atoms;
    }
    if (cell.type === 'modify' && cell.newSpans && cell.newSpans.length > 0) {
      atoms.push(...spansToAtoms(cell.newSpans, Boolean(cell.hasWhitespaceDiff)));
      if (cell.styleChanges && cell.styleChanges.length > 0) {
        atoms.push({ text: '', kind: 'note-style', isLineBreak: true });
        pushTextChunks(atoms, `[Format: ${cell.styleChanges.join('; ')}]`, 'note-style');
      }
      return atoms;
    }
    if (cell.type === 'insert') {
      atoms.push(...spansToAtoms([{ type: 'insert', text: cell.newText ?? '' }], false));
      return atoms;
    }
    pushTextChunks(atoms, cell.newText ?? '', 'equal');
    if (cell.styleChanges && cell.styleChanges.length > 0) {
      atoms.push({ text: '', kind: 'note-style', isLineBreak: true });
      pushTextChunks(atoms, `[Format: ${cell.styleChanges.join('; ')}]`, 'note-style');
    }
    return atoms;
  }

  // Unified cell
  if (cell.type === 'modify' && cell.unifiedSpans && cell.unifiedSpans.length > 0) {
    atoms.push(...spansToAtoms(cell.unifiedSpans, Boolean(cell.hasWhitespaceDiff)));
  } else if (cell.type === 'delete') {
    atoms.push(...spansToAtoms([{ type: 'delete', text: cell.oldText ?? '' }], false));
  } else if (cell.type === 'insert') {
    atoms.push(...spansToAtoms([{ type: 'insert', text: cell.newText ?? '' }], false));
  } else {
    pushTextChunks(atoms, cell.newText ?? cell.oldText ?? '', 'equal');
  }
  if (cell.styleChanges && cell.styleChanges.length > 0) {
    atoms.push({ text: '', kind: 'note-style', isLineBreak: true });
    pushTextChunks(atoms, `[Format: ${cell.styleChanges.join('; ')}]`, 'note-style');
  }
  return atoms;
}

function formatTableDiffSummary(row: DiffRow): string | null {
  if (!row.tableDiff) return null;
  const { addedRows, removedRows, modifiedCells, styleChangedCells } = row.tableDiff.stats;
  const parts: string[] = [];
  if (addedRows > 0) parts.push(`+${addedRows} baris ditambah`);
  if (removedRows > 0) parts.push(`-${removedRows} baris dihapus`);
  if (modifiedCells > 0) parts.push(`${modifiedCells} sel diubah`);
  if (styleChangedCells > 0) parts.push(`${styleChangedCells} sel ubah format`);
  return parts.length > 0 ? `Ringkasan tabel: ${parts.join(' · ')}` : null;
}

function synthesizeTableDiffRows(
  tableRows: string[][],
  rowType: 'equal' | 'insert' | 'delete',
): { columnCount: number; rows: TableDiffRow[] } {
  const columnCount = Math.max(1, ...tableRows.map((r) => r.length));
  const rows: TableDiffRow[] = tableRows.map((cells, rIdx) => {
    const padded: TableCellDiff[] = [];
    for (let c = 0; c < columnCount; c++) {
      const txt = cells[c] ?? '';
      padded.push({
        type: rowType,
        oldText: rowType === 'insert' ? undefined : txt,
        newText: rowType === 'delete' ? undefined : txt,
      });
    }
    return {
      type: rowType,
      oldRowIndex: rowType === 'insert' ? undefined : rIdx,
      newRowIndex: rowType === 'delete' ? undefined : rIdx,
      cells: padded,
    };
  });
  return { columnCount, rows };
}

function drawRunningHeaderBar(
  doc: jsPDF,
  docA: ParsedDocument,
  docB: ParsedDocument,
  marginX: number,
  pageWidth: number,
  contentWidth: number,
): void {
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8);
  doc.setTextColor(COLOR_SLATE_600[0], COLOR_SLATE_600[1], COLOR_SLATE_600[2]);
  doc.text('DocDiff -- Laporan Perbandingan Dokumen', marginX, 9.5);
  doc.setFont('helvetica', 'normal');
  doc.text(
    sanitizePdfText(`${docA.fileName} vs ${docB.fileName}`),
    pageWidth - marginX,
    9.5,
    { align: 'right', maxWidth: contentWidth * 0.56 },
  );
  doc.setDrawColor(226, 232, 240);
  doc.setLineWidth(0.25);
  doc.line(marginX, 11.5, pageWidth - marginX, 11.5);
}

function drawRunningFooters(doc: jsPDF, marginX: number): void {
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const totalPages = doc.getNumberOfPages();
  for (let p = 1; p <= totalPages; p++) {
    doc.setPage(p);
    doc.setDrawColor(226, 232, 240);
    doc.setLineWidth(0.2);
    doc.line(marginX, pageHeight - 11.5, pageWidth - marginX, pageHeight - 11.5);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.5);
    doc.setTextColor(COLOR_SLATE_500[0], COLOR_SLATE_500[1], COLOR_SLATE_500[2]);
    doc.text(
      'Diproses 100% secara offline -- Privasi dokumen terjaga di perangkat lokal',
      marginX,
      pageHeight - 7.5,
    );
    doc.text(`Halaman ${p} dari ${totalPages}`, pageWidth - marginX, pageHeight - 7.5, {
      align: 'right',
    });
  }
}

function renderReportCoverAndSummary(
  doc: jsPDF,
  docA: ParsedDocument,
  docB: ParsedDocument,
  diff: DiffResult,
  options: PdfExportOptions,
  marginX: number,
  startY: number,
  contentWidth: number,
  layoutLabel: string,
  visualLegend = false,
): number {
  let y = startY;
  const generatedAt = formatDateIndonesian(new Date());

  // Executive dark header banner
  doc.setFillColor(15, 23, 42);
  doc.rect(marginX, y, contentWidth, 18, 'F');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13.5);
  doc.setTextColor(255, 255, 255);
  doc.text('LAPORAN PERBANDINGAN DOKUMEN', marginX + 5, y + 7.5);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.2);
  doc.setTextColor(203, 213, 225);
  doc.text(
    sanitizePdfText(
      `Dibuat offline oleh DocDiff · ${generatedAt} · Tata letak: ${layoutLabel} · Cakupan: ${
        options.scope === 'changes' ? 'Hanya Perubahan' : 'Semua Bagian'
      }`,
    ),
    marginX + 5,
    y + 13.5,
    { maxWidth: contentWidth - 10 },
  );
  y += 21.5;

  // Document A & B Metadata Cards
  const halfW = (contentWidth - 4) / 2;
  const fmtA = (docA.format ?? 'docx').toUpperCase();
  const fmtB = (docB.format ?? 'docx').toUpperCase();
  doc.setDrawColor(226, 232, 240);
  doc.setFillColor(248, 250, 252);
  doc.setLineWidth(0.2);
  doc.rect(marginX, y, halfW, 17, 'FD');
  doc.rect(marginX + halfW + 4, y, halfW, 17, 'FD');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.5);
  doc.setTextColor(COLOR_SLATE_500[0], COLOR_SLATE_500[1], COLOR_SLATE_500[2]);
  doc.text(`DOKUMEN ASLI (A) · ${fmtA}`, marginX + 3, y + 4.5);
  doc.text(`DOKUMEN REVISI (B) · ${fmtB}`, marginX + halfW + 7, y + 4.5);

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.2);
  doc.setTextColor(COLOR_SLATE_900[0], COLOR_SLATE_900[1], COLOR_SLATE_900[2]);
  doc.text(sanitizePdfText(docA.fileName), marginX + 3, y + 9.6, { maxWidth: halfW - 6 });
  doc.text(sanitizePdfText(docB.fileName), marginX + halfW + 7, y + 9.6, { maxWidth: halfW - 6 });

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.8);
  doc.setTextColor(COLOR_SLATE_600[0], COLOR_SLATE_600[1], COLOR_SLATE_600[2]);
  doc.text(sanitizePdfText(formatDocMetaLine(docA)), marginX + 3, y + 14.3, {
    maxWidth: halfW - 6,
  });
  doc.text(sanitizePdfText(formatDocMetaLine(docB)), marginX + halfW + 7, y + 14.3, {
    maxWidth: halfW - 6,
  });
  y += 20.5;

  if (!options.includeSummary) {
    return y;
  }

  // Row 1: Primary Paragraph & Similarity Metrics
  const primaryMetrics = [
    {
      label: 'Kemiripan',
      value: `${diff.stats.similarityPercent}%`,
      color: COLOR_SLATE_900,
    },
    {
      label: 'Paragraf Berubah',
      value: `${diff.stats.totalChanges.toLocaleString('id-ID')}`,
      color: COLOR_SLATE_900,
    },
    {
      label: 'Tambah [+]',
      value: `+${diff.stats.addedCount.toLocaleString('id-ID')}`,
      color: [4, 120, 87] as RgbColor,
    },
    {
      label: 'Hapus [-]',
      value: `-${diff.stats.removedCount.toLocaleString('id-ID')}`,
      color: [185, 28, 28] as RgbColor,
    },
    {
      label: 'Ubah [~]',
      value: `${diff.stats.modifiedCount.toLocaleString('id-ID')}`,
      color: [180, 83, 9] as RgbColor,
    },
    {
      label: 'Sama',
      value: `${diff.stats.equalCount.toLocaleString('id-ID')}`,
      color: COLOR_SLATE_600,
    },
  ];
  const row1H = 13.5;
  const col1W = contentWidth / primaryMetrics.length;
  doc.setDrawColor(226, 232, 240);
  doc.setFillColor(255, 255, 255);
  doc.rect(marginX, y, contentWidth, row1H, 'FD');

  primaryMetrics.forEach((m, idx) => {
    const x = marginX + idx * col1W;
    if (idx > 0) {
      doc.setDrawColor(226, 232, 240);
      doc.line(x, y + 2, x, y + row1H - 2);
    }
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.2);
    doc.setTextColor(COLOR_SLATE_500[0], COLOR_SLATE_500[1], COLOR_SLATE_500[2]);
    doc.text(m.label, x + 2.6, y + 4.7);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10.5);
    doc.setTextColor(m.color[0], m.color[1], m.color[2]);
    doc.text(m.value, x + 2.6, y + 10.6);
  });
  y += row1H + 1.8;

  // Row 2: Detailed Character, Word, Format, and Image Metrics
  const charColor: RgbColor =
    diff.stats.charDiffDelta > 0
      ? [4, 120, 87]
      : diff.stats.charDiffDelta < 0
        ? [185, 28, 28]
        : COLOR_SLATE_700;
  const wordColor: RgbColor =
    diff.stats.wordDiffDelta > 0
      ? [4, 120, 87]
      : diff.stats.wordDiffDelta < 0
        ? [185, 28, 28]
        : COLOR_SLATE_700;

  const secondaryMetrics = [
    {
      label: 'Selisih Karakter',
      value: `${formatSignedDelta(diff.stats.charDiffDelta)} kar`,
      sub: `${diff.stats.oldCharCount.toLocaleString('id-ID')} -> ${diff.stats.newCharCount.toLocaleString('id-ID')} (+${diff.stats.charsAdded.toLocaleString('id-ID')} / -${diff.stats.charsRemoved.toLocaleString('id-ID')})`,
      color: charColor,
    },
    {
      label: 'Selisih Kata',
      value: `${formatSignedDelta(diff.stats.wordDiffDelta)} kata`,
      sub: `${diff.stats.oldWordCount.toLocaleString('id-ID')} -> ${diff.stats.newWordCount.toLocaleString('id-ID')} kata`,
      color: wordColor,
    },
    {
      label: 'Format & Gaya',
      value: `${diff.stats.styleOnlyCount.toLocaleString('id-ID')} bagian`,
      sub: 'Perubahan gaya tanpa teks',
      color: diff.stats.styleOnlyCount > 0 ? COLOR_AMBER_TEXT : COLOR_SLATE_600,
    },
    {
      label: 'Perubahan Gambar',
      value: `${diff.stats.imageChangeCount.toLocaleString('id-ID')} media`,
      sub: 'Gambar tersemat berubah',
      color: diff.stats.imageChangeCount > 0 ? COLOR_SKY_TEXT : COLOR_SLATE_600,
    },
  ];
  const row2H = 14.5;
  const col2W = contentWidth / secondaryMetrics.length;
  doc.setDrawColor(226, 232, 240);
  doc.setFillColor(248, 250, 252);
  doc.rect(marginX, y, contentWidth, row2H, 'FD');

  secondaryMetrics.forEach((m, idx) => {
    const x = marginX + idx * col2W;
    if (idx > 0) {
      doc.setDrawColor(226, 232, 240);
      doc.line(x, y + 2, x, y + row2H - 2);
    }
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.1);
    doc.setTextColor(COLOR_SLATE_500[0], COLOR_SLATE_500[1], COLOR_SLATE_500[2]);
    doc.text(m.label, x + 2.6, y + 4.3);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9.2);
    doc.setTextColor(m.color[0], m.color[1], m.color[2]);
    doc.text(sanitizePdfText(m.value), x + 2.6, y + 9.0, { maxWidth: col2W - 5 });
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.6);
    doc.setTextColor(COLOR_SLATE_600[0], COLOR_SLATE_600[1], COLOR_SLATE_600[2]);
    doc.text(sanitizePdfText(m.sub), x + 2.6, y + 12.7, { maxWidth: col2W - 5 });
  });
  y += row2H + 2.5;

  // Visual Swatch Legend
  let lx = marginX;
  const ly = y + 3.2;
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.2);
  doc.setTextColor(COLOR_SLATE_600[0], COLOR_SLATE_600[1], COLOR_SLATE_600[2]);
  doc.text('Legenda:', lx, ly);
  lx += doc.getTextWidth('Legenda:') + 3;

  // Swatch 1: Deleted
  doc.setFillColor(COLOR_ROSE_FILL[0], COLOR_ROSE_FILL[1], COLOR_ROSE_FILL[2]);
  doc.setDrawColor(244, 63, 94);
  doc.setLineWidth(0.18);
  doc.rect(lx, y + 0.5, 13, 3.6, 'FD');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(6.8);
  doc.setTextColor(COLOR_ROSE_TEXT[0], COLOR_ROSE_TEXT[1], COLOR_ROSE_TEXT[2]);
  doc.text(visualLegend ? 'Area Hapus' : 'Dihapus', lx + 1.2, ly - 0.1);
  if (!visualLegend) {
    const delLabelW = doc.getTextWidth('Dihapus');
    doc.setDrawColor(COLOR_ROSE_STRIKE[0], COLOR_ROSE_STRIKE[1], COLOR_ROSE_STRIKE[2]);
    doc.line(lx + 1.2, ly - 0.85, lx + 1.2 + delLabelW, ly - 0.85);
  }
  lx += 15.5;

  // Swatch 2: Inserted
  doc.setFillColor(COLOR_EMERALD_FILL[0], COLOR_EMERALD_FILL[1], COLOR_EMERALD_FILL[2]);
  doc.setDrawColor(16, 185, 129);
  doc.rect(lx, y + 0.5, 14.5, 3.6, 'FD');
  doc.setTextColor(COLOR_EMERALD_TEXT[0], COLOR_EMERALD_TEXT[1], COLOR_EMERALD_TEXT[2]);
  doc.text(visualLegend ? 'Area Tambah' : 'Ditambah', lx + 1.2, ly - 0.1);
  lx += 17;

  // Swatch 3: Format / Modified Area
  doc.setFillColor(254, 243, 199);
  doc.setDrawColor(245, 158, 11);
  doc.rect(lx, y + 0.5, visualLegend ? 16 : 19, 3.6, 'FD');
  doc.setTextColor(COLOR_AMBER_TEXT[0], COLOR_AMBER_TEXT[1], COLOR_AMBER_TEXT[2]);
  doc.text(visualLegend ? 'Area Diubah' : 'Ubah Format', lx + 1.2, ly - 0.1);
  lx += visualLegend ? 18.5 : 21.5;

  if (!visualLegend) {
    // Swatch 4: Tab / Whitespace badge
    doc.setFillColor(COLOR_EMERALD_WS_FILL[0], COLOR_EMERALD_WS_FILL[1], COLOR_EMERALD_WS_FILL[2]);
    doc.setDrawColor(COLOR_EMERALD_WS_BORDER[0], COLOR_EMERALD_WS_BORDER[1], COLOR_EMERALD_WS_BORDER[2]);
    doc.rect(lx, y + 0.5, 9, 3.6, 'FD');
    doc.setTextColor(COLOR_EMERALD_TEXT[0], COLOR_EMERALD_TEXT[1], COLOR_EMERALD_TEXT[2]);
    doc.text('[TAB]', lx + 1.0, ly - 0.1);
    lx += 10.5;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7);
    doc.setTextColor(COLOR_SLATE_600[0], COLOR_SLATE_600[1], COLOR_SLATE_600[2]);
    doc.text('/ \u00B7 = Perubahan tab & spasi', lx, ly - 0.1);
  }

  y += 7;
  return y;
}

export interface PdfGenerationSummary {
  pageCount: number;
  exportedRows: number;
  fileName: string;
  bytes: Uint8Array;
}

/**
 * Generates a publication-grade offline PDF comparison report directly in the browser.
 * Synchronous for `'split'` (A4 Landscape) and `'unified'` (A4 Portrait) text/table layouts.
 */
export function exportComparisonToPdf(
  docA: ParsedDocument,
  docB: ParsedDocument,
  diff: DiffResult,
  options: PdfExportOptions,
  triggerDownload = true,
): PdfGenerationSummary {
  const isLandscape = options.layout === 'split';
  const doc = new jsPDF({
    orientation: isLandscape ? 'landscape' : 'portrait',
    unit: 'mm',
    format: 'a4',
    compress: true,
  });

  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const marginX = 14;
  const marginTop = 16;
  const marginBottom = 16;
  const contentWidth = pageWidth - marginX * 2;

  const rowsToExport =
    options.scope === 'changes'
      ? diff.rows.filter((r) => r.type !== 'equal')
      : diff.rows;

  let y = marginTop;

  const drawSplitColumnHeader = () => {
    const colGap = 4;
    const colW = (contentWidth - colGap) / 2;
    doc.setFillColor(241, 245, 249);
    doc.rect(marginX, y, colW, 7, 'F');
    doc.rect(marginX + colW + colGap, y, colW, 7, 'F');
    doc.setDrawColor(203, 213, 225);
    doc.setLineWidth(0.2);
    doc.rect(marginX, y, colW, 7, 'S');
    doc.rect(marginX + colW + colGap, y, colW, 7, 'S');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.3);
    doc.setTextColor(COLOR_SLATE_900[0], COLOR_SLATE_900[1], COLOR_SLATE_900[2]);
    doc.text(sanitizePdfText(`Dokumen Asli (A): ${docA.fileName}`), marginX + 2.5, y + 4.7, {
      maxWidth: colW - 5,
    });
    doc.text(
      sanitizePdfText(`Dokumen Revisi (B): ${docB.fileName}`),
      marginX + colW + colGap + 2.5,
      y + 4.7,
      { maxWidth: colW - 5 },
    );
    y += 8.8;
  };

  const ensureSpace = (neededHeight: number, currentY?: number): number => {
    if (currentY !== undefined) {
      y = currentY;
    }
    if (y + neededHeight > pageHeight - marginBottom) {
      doc.addPage();
      drawRunningHeaderBar(doc, docA, docB, marginX, pageWidth, contentWidth);
      y = marginTop + 2;
      if (options.layout === 'split') {
        drawSplitColumnHeader();
      }
    }
    return y;
  };

  const layoutLabel =
    options.layout === 'split' ? 'Berdampingan (2 Kolom)' : 'Terpadu (Inline)';
  y = renderReportCoverAndSummary(
    doc,
    docA,
    docB,
    diff,
    options,
    marginX,
    y,
    contentWidth,
    layoutLabel,
    false,
  );

  // Empty-changes notice if scope === 'changes' and docs are identical
  if (rowsToExport.length === 0) {
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(226, 232, 240);
    doc.rect(marginX, y, contentWidth, 16, 'FD');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10);
    doc.setTextColor(COLOR_SLATE_900[0], COLOR_SLATE_900[1], COLOR_SLATE_900[2]);
    doc.text('Tidak ditemukan perbedaan antara kedua dokumen.', marginX + 5, y + 9.5);
  } else if (options.layout === 'split') {
    drawSplitColumnHeader();
    const colGap = 4;
    const colW = (contentWidth - colGap) / 2;
    const rightX = marginX + colW + colGap;
    const numColW = options.includeLineNumbers ? 10 : 0;
    const textW = colW - numColW - 5;
    const lineH = 4.35;

    for (const row of rowsToExport) {
      // Structured table renderer for modified or standalone tables
      const tableSource =
        row.tableDiff ??
        (row.oldBlock?.kind === 'table' && row.oldBlock.tableRows
          ? synthesizeTableDiffRows(
              row.oldBlock.tableRows,
              row.type === 'delete' ? 'delete' : 'equal',
            )
          : row.newBlock?.kind === 'table' && row.newBlock.tableRows
            ? synthesizeTableDiffRows(
                row.newBlock.tableRows,
                row.type === 'insert' ? 'insert' : 'equal',
              )
            : null);

      if (tableSource) {
        y = renderSplitTableRows(
          doc,
          row,
          tableSource.columnCount,
          tableSource.rows,
          marginX,
          rightX,
          colW,
          numColW,
          y,
          options.includeLineNumbers,
          ensureSpace,
        );
        continue;
      }

      const isHeading = Boolean(
        row.oldBlock?.kind.startsWith('heading') || row.newBlock?.kind.startsWith('heading'),
      );
      const fontSize = isHeading ? 9.4 : 8.4;

      const leftAtoms = buildSplitAtomsForSide(row, 'old');
      const rightAtoms = buildSplitAtomsForSide(row, 'new');
      const leftLines = layoutRichLines(doc, leftAtoms, textW, fontSize, isHeading);
      const rightLines = layoutRichLines(doc, rightAtoms, textW, fontSize, isHeading);
      const maxLines = Math.max(leftLines.length, rightLines.length, 1);
      const maxPerPage = Math.max(4, Math.floor((pageHeight - marginTop - marginBottom - 20) / lineH));

      let offset = 0;
      while (offset < maxLines) {
        const sliceCount = Math.min(maxPerPage, maxLines - offset);
        const sliceH = sliceCount * lineH + 4.4;
        ensureSpace(sliceH + 1);

        renderSplitRichSlice(
          doc,
          row,
          leftLines.slice(offset, offset + sliceCount),
          rightLines.slice(offset, offset + sliceCount),
          marginX,
          rightX,
          y,
          colW,
          numColW,
          sliceH,
          lineH,
          fontSize,
          offset === 0 && options.includeLineNumbers,
          isHeading,
        );

        y += sliceH + 1.1;
        offset += sliceCount;
      }
    }
  } else {
    // Unified Portrait Layout
    const markerW = 10.5;
    const numW = options.includeLineNumbers ? 14 : 0;
    const textW = contentWidth - markerW - numW - 5.5;
    const lineH = 4.6;

    for (const row of rowsToExport) {
      const tableSource =
        row.tableDiff ??
        (row.oldBlock?.kind === 'table' && row.oldBlock.tableRows
          ? synthesizeTableDiffRows(
              row.oldBlock.tableRows,
              row.type === 'delete' ? 'delete' : 'equal',
            )
          : row.newBlock?.kind === 'table' && row.newBlock.tableRows
            ? synthesizeTableDiffRows(
                row.newBlock.tableRows,
                row.type === 'insert' ? 'insert' : 'equal',
              )
            : null);

      if (tableSource) {
        y = renderUnifiedTableRows(
          doc,
          row,
          tableSource.columnCount,
          tableSource.rows,
          marginX,
          contentWidth,
          markerW,
          numW,
          y,
          options.includeLineNumbers,
          ensureSpace,
        );
        continue;
      }

      const isHeading = Boolean(
        row.oldBlock?.kind.startsWith('heading') || row.newBlock?.kind.startsWith('heading'),
      );
      const fontSize = isHeading ? 9.8 : 8.7;
      const atoms = buildUnifiedAtoms(row);
      const lines = layoutRichLines(doc, atoms, textW, fontSize, isHeading);
      const totalLines = Math.max(lines.length, 1);
      const maxPerPage = Math.max(4, Math.floor((pageHeight - marginTop - marginBottom - 16) / lineH));

      let offset = 0;
      while (offset < totalLines) {
        const sliceCount = Math.min(maxPerPage, totalLines - offset);
        const sliceLines = lines.slice(offset, offset + sliceCount);
        const boxH = Math.max(sliceLines.length, 1) * lineH + 4.5;
        ensureSpace(boxH + 1);

        // Background tint distinguishing style-only amber from content changes
        if (row.type === 'insert') {
          doc.setFillColor(236, 253, 245);
          doc.setDrawColor(167, 243, 208);
        } else if (row.type === 'delete') {
          doc.setFillColor(254, 242, 242);
          doc.setDrawColor(254, 202, 202);
        } else if (row.isStyleOnlyChange) {
          doc.setFillColor(255, 251, 235);
          doc.setDrawColor(252, 211, 77);
        } else if (row.type === 'modify') {
          doc.setFillColor(248, 250, 252);
          doc.setDrawColor(203, 213, 225);
        } else {
          doc.setFillColor(255, 255, 255);
          doc.setDrawColor(241, 245, 249);
        }
        doc.setLineWidth(0.2);
        doc.rect(marginX, y, contentWidth, boxH, 'FD');

        // Left status accent stripe
        if (row.type !== 'equal') {
          if (row.type === 'insert') doc.setFillColor(16, 185, 129);
          else if (row.type === 'delete') doc.setFillColor(225, 29, 72);
          else if (row.isStyleOnlyChange) doc.setFillColor(245, 158, 11);
          else doc.setFillColor(100, 116, 139);
          doc.rect(marginX, y, 1.1, boxH, 'F');
        }

        const marker =
          row.type === 'insert'
            ? '[+]'
            : row.type === 'delete'
              ? '[-]'
              : row.type === 'modify'
                ? '[~]'
                : '[=]';
        doc.setFont('courier', 'bold');
        doc.setFontSize(8);
        if (row.type === 'insert') doc.setTextColor(4, 120, 87);
        else if (row.type === 'delete') doc.setTextColor(185, 28, 28);
        else if (row.type === 'modify') doc.setTextColor(180, 83, 9);
        else doc.setTextColor(148, 163, 184);

        if (offset === 0) {
          doc.text(marker, marginX + 2.4, y + 5.1);
        }

        if (offset === 0 && options.includeLineNumbers) {
          doc.setFont('courier', 'normal');
          doc.setFontSize(7.4);
          doc.setTextColor(COLOR_SLATE_500[0], COLOR_SLATE_500[1], COLOR_SLATE_500[2]);
          const numLabel = `${row.oldNumber ?? '-'}/${row.newNumber ?? '-'}`;
          doc.text(numLabel, marginX + markerW + 0.8, y + 5.1);
        }

        const baseColor: RgbColor =
          row.type === 'insert'
            ? COLOR_EMERALD_TEXT
            : row.type === 'delete'
              ? COLOR_ROSE_TEXT
              : COLOR_SLATE_900;

        drawRichLines(
          doc,
          sliceLines,
          marginX + markerW + numW + 2.8,
          y + 5.1,
          lineH,
          fontSize,
          isHeading,
          baseColor,
        );

        y += boxH + 1.2;
        offset += sliceCount;
      }
    }
  }

  drawRunningFooters(doc, marginX);

  const safeName = options.fileName.trim().endsWith('.pdf')
    ? options.fileName.trim()
    : `${options.fileName.trim() || 'laporan-perbandingan'}.pdf`;

  const bytes = new Uint8Array(doc.output('arraybuffer'));
  if (triggerDownload) {
    doc.save(safeName);
  }

  return {
    pageCount: doc.getNumberOfPages(),
    exportedRows: rowsToExport.length,
    fileName: safeName,
    bytes,
  };
}

function renderSplitRichSlice(
  doc: jsPDF,
  row: DiffRow,
  leftLines: RichLine[],
  rightLines: RichLine[],
  marginX: number,
  rightX: number,
  y: number,
  colW: number,
  numColW: number,
  boxH: number,
  lineH: number,
  fontSize: number,
  showNumbers: boolean,
  isHeading: boolean,
): void {
  // Left box background (style-only uses amber tint instead of rose!)
  if (row.isStyleOnlyChange) {
    doc.setFillColor(255, 251, 235);
    doc.setDrawColor(252, 211, 77);
  } else if (row.type === 'delete') {
    doc.setFillColor(254, 242, 242);
    doc.setDrawColor(254, 202, 202);
  } else if (row.type === 'modify') {
    doc.setFillColor(255, 248, 248);
    doc.setDrawColor(254, 205, 211);
  } else if (row.type === 'insert') {
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(226, 232, 240);
  } else {
    doc.setFillColor(255, 255, 255);
    doc.setDrawColor(241, 245, 249);
  }
  doc.setLineWidth(0.2);
  doc.rect(marginX, y, colW, boxH, 'FD');

  // Right box background
  if (row.isStyleOnlyChange) {
    doc.setFillColor(255, 251, 235);
    doc.setDrawColor(252, 211, 77);
  } else if (row.type === 'insert') {
    doc.setFillColor(236, 253, 245);
    doc.setDrawColor(167, 243, 208);
  } else if (row.type === 'modify') {
    doc.setFillColor(244, 254, 249);
    doc.setDrawColor(167, 243, 208);
  } else if (row.type === 'delete') {
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(226, 232, 240);
  } else {
    doc.setFillColor(255, 255, 255);
    doc.setDrawColor(241, 245, 249);
  }
  doc.rect(rightX, y, colW, boxH, 'FD');

  // Subtle left-edge accent bars for changed rows
  if (row.isStyleOnlyChange) {
    doc.setFillColor(245, 158, 11);
    doc.rect(marginX, y, 1.0, boxH, 'F');
    doc.rect(rightX, y, 1.0, boxH, 'F');
  } else {
    if (row.type === 'delete' || row.type === 'modify') {
      doc.setFillColor(225, 29, 72);
      doc.rect(marginX, y, 1.0, boxH, 'F');
    }
    if (row.type === 'insert' || row.type === 'modify') {
      doc.setFillColor(16, 185, 129);
      doc.rect(rightX, y, 1.0, boxH, 'F');
    }
  }

  if (showNumbers) {
    doc.setFont('courier', 'normal');
    doc.setFontSize(7.4);
    doc.setTextColor(COLOR_SLATE_500[0], COLOR_SLATE_500[1], COLOR_SLATE_500[2]);
    if (row.oldNumber !== undefined) {
      const prefix = row.type === 'delete' ? '-' : row.type === 'modify' ? '~' : '';
      doc.text(`${prefix}${row.oldNumber}`, marginX + 2.1, y + 4.9);
    }
    if (row.newNumber !== undefined) {
      const prefix = row.type === 'insert' ? '+' : row.type === 'modify' ? '~' : '';
      doc.text(`${prefix}${row.newNumber}`, rightX + 2.1, y + 4.9);
    }
  }

  if (leftLines.length > 0) {
    drawRichLines(
      doc,
      leftLines,
      marginX + numColW + 2.4,
      y + 4.9,
      lineH,
      fontSize,
      isHeading,
      row.type === 'delete' ? COLOR_ROSE_TEXT : COLOR_SLATE_900,
    );
  }

  if (rightLines.length > 0) {
    drawRichLines(
      doc,
      rightLines,
      rightX + numColW + 2.4,
      y + 4.9,
      lineH,
      fontSize,
      isHeading,
      row.type === 'insert' ? COLOR_EMERALD_TEXT : COLOR_SLATE_900,
    );
  }
}

function getSplitCellFill(
  tRowType: TableDiffRow['type'],
  cellType: TableCellDiff['type'],
  side: 'old' | 'new',
  isHeader: boolean,
): RgbColor {
  if (tRowType === 'delete') {
    return side === 'old' ? [254, 242, 242] : [248, 250, 252];
  }
  if (tRowType === 'insert') {
    return side === 'new' ? [236, 253, 245] : [248, 250, 252];
  }
  if (cellType === 'style-only') return [255, 251, 235];
  if (cellType === 'modify') {
    return side === 'old' ? [255, 241, 242] : [236, 253, 245];
  }
  if (cellType === 'delete') return side === 'old' ? [254, 242, 242] : [248, 250, 252];
  if (cellType === 'insert') return side === 'new' ? [236, 253, 245] : [248, 250, 252];
  return isHeader ? [241, 245, 249] : [255, 255, 255];
}

function renderSplitTableRows(
  doc: jsPDF,
  row: DiffRow,
  columnCount: number,
  tableRows: TableDiffRow[],
  marginX: number,
  rightX: number,
  colW: number,
  numColW: number,
  initialY: number,
  includeLineNumbers: boolean,
  ensureSpace: (neededHeight: number, currentY?: number) => number,
): number {
  let y = initialY;
  const tableXLeft = marginX + numColW + 2;
  const tableXRight = rightX + numColW + 2;
  const tableW = colW - numColW - 4;
  const cellW = tableW / Math.max(1, columnCount);
  const cellFontSize = columnCount >= 5 ? 7.0 : 7.6;
  const cellLineH = 3.6;

  // Compact table label strip above the table
  y = ensureSpace(13, y);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.4);
  doc.setTextColor(COLOR_SLATE_600[0], COLOR_SLATE_600[1], COLOR_SLATE_600[2]);
  const leftLabel = includeLineNumbers && row.oldNumber !== undefined ? `#${row.oldNumber} Tabel Asli` : 'Tabel Asli';
  const rightLabel = includeLineNumbers && row.newNumber !== undefined ? `#${row.newNumber} Tabel Revisi` : 'Tabel Revisi';
  doc.text(leftLabel, tableXLeft, y + 3.4);
  doc.text(rightLabel, tableXRight, y + 3.4);
  y += 4.6;

  for (let rIdx = 0; rIdx < tableRows.length; rIdx++) {
    const tRow = tableRows[rIdx];
    const isHeader = rIdx === 0;
    const leftCellLines: RichLine[][] = [];
    const rightCellLines: RichLine[][] = [];
    let maxCellLines = 1;

    for (let c = 0; c < columnCount; c++) {
      const cell: TableCellDiff = tRow.cells[c] ?? { type: 'equal', oldText: '', newText: '' };
      const lLines = layoutRichLines(
        doc,
        buildCellAtoms(cell, 'split-old'),
        cellW - 2.6,
        cellFontSize,
        isHeader,
      );
      const rLines = layoutRichLines(
        doc,
        buildCellAtoms(cell, 'split-new'),
        cellW - 2.6,
        cellFontSize,
        isHeader,
      );
      leftCellLines.push(lLines);
      rightCellLines.push(rLines);
      maxCellLines = Math.max(maxCellLines, lLines.length, rLines.length, 1);
    }

    const trHeight = maxCellLines * cellLineH + 3.0;
    y = ensureSpace(trHeight + 1, y);

    for (let c = 0; c < columnCount; c++) {
      const cell: TableCellDiff = tRow.cells[c] ?? { type: 'equal', oldText: '', newText: '' };
      const cxLeft = tableXLeft + c * cellW;
      const cxRight = tableXRight + c * cellW;

      const fillLeft = getSplitCellFill(tRow.type, cell.type, 'old', isHeader);
      doc.setFillColor(fillLeft[0], fillLeft[1], fillLeft[2]);
      doc.setDrawColor(203, 213, 225);
      doc.setLineWidth(0.18);
      doc.rect(cxLeft, y, cellW, trHeight, 'FD');
      drawRichLines(
        doc,
        leftCellLines[c],
        cxLeft + 1.3,
        y + 3.8,
        cellLineH,
        cellFontSize,
        isHeader,
        tRow.type === 'insert' ? COLOR_SLATE_500 : COLOR_SLATE_900,
      );

      const fillRight = getSplitCellFill(tRow.type, cell.type, 'new', isHeader);
      doc.setFillColor(fillRight[0], fillRight[1], fillRight[2]);
      doc.setDrawColor(203, 213, 225);
      doc.rect(cxRight, y, cellW, trHeight, 'FD');
      drawRichLines(
        doc,
        rightCellLines[c],
        cxRight + 1.3,
        y + 3.8,
        cellLineH,
        cellFontSize,
        isHeader,
        tRow.type === 'delete' ? COLOR_SLATE_500 : COLOR_SLATE_900,
      );
    }

    y += trHeight;
  }

  const summaryNote = formatTableDiffSummary(row);
  if (summaryNote) {
    y = ensureSpace(5.5, y);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.1);
    doc.setTextColor(COLOR_SLATE_600[0], COLOR_SLATE_600[1], COLOR_SLATE_600[2]);
    doc.text(sanitizePdfText(summaryNote), tableXRight, y + 3.6, { maxWidth: tableW });
    y += 5;
  }

  return y + 1.8;
}

function getUnifiedCellFill(
  tRowType: TableDiffRow['type'],
  cellType: TableCellDiff['type'],
  isHeader: boolean,
): RgbColor {
  if (tRowType === 'delete') return [254, 242, 242];
  if (tRowType === 'insert') return [236, 253, 245];
  if (cellType === 'style-only') return [255, 251, 235];
  if (cellType === 'modify') return [248, 250, 252];
  if (cellType === 'delete') return [254, 242, 242];
  if (cellType === 'insert') return [236, 253, 245];
  return isHeader ? [241, 245, 249] : [255, 255, 255];
}

function renderUnifiedTableRows(
  doc: jsPDF,
  row: DiffRow,
  columnCount: number,
  tableRows: TableDiffRow[],
  marginX: number,
  contentWidth: number,
  markerW: number,
  numW: number,
  initialY: number,
  includeLineNumbers: boolean,
  ensureSpace: (neededHeight: number, currentY?: number) => number,
): number {
  let y = initialY;
  const tableX = marginX + markerW + numW + 2;
  const statusColW = 7;
  const dataW = contentWidth - markerW - numW - statusColW - 2;
  const cellW = dataW / Math.max(1, columnCount);
  const cellFontSize = columnCount >= 5 ? 7.1 : 7.8;
  const cellLineH = 3.8;

  // Header strip for table block
  y = ensureSpace(13, y);
  doc.setFont('courier', 'bold');
  doc.setFontSize(8);
  const marker =
    row.type === 'insert'
      ? '[+]'
      : row.type === 'delete'
        ? '[-]'
        : row.type === 'modify'
          ? '[~]'
          : '[=]';
  if (row.type === 'insert') doc.setTextColor(4, 120, 87);
  else if (row.type === 'delete') doc.setTextColor(185, 28, 28);
  else if (row.type === 'modify') doc.setTextColor(180, 83, 9);
  else doc.setTextColor(148, 163, 184);
  doc.text(marker, marginX + 2.4, y + 3.6);

  if (includeLineNumbers) {
    doc.setFont('courier', 'normal');
    doc.setFontSize(7.4);
    doc.setTextColor(COLOR_SLATE_500[0], COLOR_SLATE_500[1], COLOR_SLATE_500[2]);
    doc.text(`${row.oldNumber ?? '-'}/${row.newNumber ?? '-'}`, marginX + markerW + 0.8, y + 3.6);
  }
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.6);
  doc.setTextColor(COLOR_SLATE_600[0], COLOR_SLATE_600[1], COLOR_SLATE_600[2]);
  doc.text(
    row.tableDiff ? 'Perbandingan Tabel Terstruktur' : 'Tabel Dokumen',
    tableX,
    y + 3.6,
  );
  y += 5;

  for (let rIdx = 0; rIdx < tableRows.length; rIdx++) {
    const tRow = tableRows[rIdx];
    const isHeader = rIdx === 0;
    const cellLinesList: RichLine[][] = [];
    let maxCellLines = 1;

    for (let c = 0; c < columnCount; c++) {
      const cell: TableCellDiff = tRow.cells[c] ?? { type: 'equal', oldText: '', newText: '' };
      const lines = layoutRichLines(
        doc,
        buildCellAtoms(cell, 'unified'),
        cellW - 2.6,
        cellFontSize,
        isHeader,
      );
      cellLinesList.push(lines);
      maxCellLines = Math.max(maxCellLines, lines.length, 1);
    }

    const trHeight = maxCellLines * cellLineH + 3.0;
    y = ensureSpace(trHeight + 1, y);

    // Status mini-cell
    const statusFill: RgbColor =
      tRow.type === 'insert'
        ? [209, 250, 229]
        : tRow.type === 'delete'
          ? [254, 226, 226]
          : tRow.type === 'modify'
            ? [254, 243, 199]
            : [248, 250, 252];
    doc.setFillColor(statusFill[0], statusFill[1], statusFill[2]);
    doc.setDrawColor(203, 213, 225);
    doc.setLineWidth(0.18);
    doc.rect(tableX, y, statusColW, trHeight, 'FD');

    doc.setFont('courier', 'bold');
    doc.setFontSize(7.5);
    if (tRow.type === 'insert') doc.setTextColor(4, 120, 87);
    else if (tRow.type === 'delete') doc.setTextColor(185, 28, 28);
    else if (tRow.type === 'modify') doc.setTextColor(180, 83, 9);
    else doc.setTextColor(148, 163, 184);
    const sym = tRow.type === 'insert' ? '+' : tRow.type === 'delete' ? '-' : tRow.type === 'modify' ? '~' : '=';
    doc.text(sym, tableX + statusColW / 2, y + 3.9, { align: 'center' });

    for (let c = 0; c < columnCount; c++) {
      const cell: TableCellDiff = tRow.cells[c] ?? { type: 'equal', oldText: '', newText: '' };
      const cx = tableX + statusColW + c * cellW;
      const fill = getUnifiedCellFill(tRow.type, cell.type, isHeader);
      doc.setFillColor(fill[0], fill[1], fill[2]);
      doc.setDrawColor(203, 213, 225);
      doc.rect(cx, y, cellW, trHeight, 'FD');
      drawRichLines(
        doc,
        cellLinesList[c],
        cx + 1.3,
        y + 3.9,
        cellLineH,
        cellFontSize,
        isHeader,
        COLOR_SLATE_900,
      );
    }

    y += trHeight;
  }

  const summaryNote = formatTableDiffSummary(row);
  if (summaryNote) {
    y = ensureSpace(5.5, y);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.2);
    doc.setTextColor(COLOR_SLATE_600[0], COLOR_SLATE_600[1], COLOR_SLATE_600[2]);
    doc.text(sanitizePdfText(summaryNote), tableX, y + 3.6, { maxWidth: dataW + statusColW });
    y += 5;
  }

  return y + 1.8;
}

function drawVisualHighlightsOnCanvas(
  ctx: CanvasRenderingContext2D,
  width: number,
  height: number,
  regions: VisualDiffRegion[],
  side: 'left' | 'right',
): void {
  ctx.save();
  for (const r of regions) {
    const rx = r.x * width;
    const ry = r.y * height;
    const rw = r.width * width;
    const rh = r.height * height;

    const isSecondary =
      (side === 'left' && r.kind === 'added') || (side === 'right' && r.kind === 'removed');

    if (r.kind === 'removed') {
      ctx.fillStyle = isSecondary ? 'rgba(225, 29, 72, 0.06)' : 'rgba(225, 29, 72, 0.22)';
      ctx.strokeStyle = isSecondary ? 'rgba(225, 29, 72, 0.45)' : 'rgba(190, 18, 60, 0.85)';
    } else if (r.kind === 'added') {
      ctx.fillStyle = isSecondary ? 'rgba(16, 185, 129, 0.06)' : 'rgba(16, 185, 129, 0.22)';
      ctx.strokeStyle = isSecondary ? 'rgba(16, 185, 129, 0.45)' : 'rgba(4, 120, 87, 0.85)';
    } else {
      ctx.fillStyle = 'rgba(245, 158, 11, 0.22)';
      ctx.strokeStyle = 'rgba(180, 83, 9, 0.85)';
    }

    ctx.setLineDash(isSecondary ? [4, 3] : []);
    ctx.lineWidth = isSecondary ? 1.2 : 1.8;
    ctx.fillRect(rx, ry, rw, rh);
    ctx.strokeRect(rx, ry, rw, rh);
  }
  ctx.restore();
}

interface RenderedVisualExportPage {
  pageNum: number;
  hasDiff: boolean;
  changedPercent: number;
  regionCount: number;
  leftDataUrl: string | null;
  rightDataUrl: string | null;
  leftWidth: number;
  leftHeight: number;
  rightWidth: number;
  rightHeight: number;
}

/**
 * Generates an A4 Landscape visual PDF comparison report rendering actual PDF pages
 * side-by-side with rose/emerald/amber highlight overlays on visually differing regions.
 * Dynamically imports `./pdfParser` to keep PDF.js code-split out of the main bundle.
 */
export async function exportVisualPdfComparison(
  docA: ParsedDocument,
  docB: ParsedDocument,
  diff: DiffResult,
  options: PdfExportOptions,
  triggerDownload = true,
): Promise<PdfGenerationSummary> {
  if (!docA.rawPdfBytes || !docB.rawPdfBytes) {
    throw new Error(
      'Mode ekspor Halaman PDF Visual memerlukan kedua dokumen berformat PDF yang valid.',
    );
  }

  const { openPdfDocument } = await import('./pdfParser');
  const taskA = openPdfDocument(docA.rawPdfBytes);
  const taskB = openPdfDocument(docB.rawPdfBytes);

  const renderedPages: RenderedVisualExportPage[] = [];
  let totalSourcePages = 0;

  try {
    const [pdfA, pdfB] = await Promise.all([taskA.promise, taskB.promise]);
    totalSourcePages = Math.max(pdfA.numPages, pdfB.numPages);
    const renderScale = 1.35;

    for (let pageNum = 1; pageNum <= totalSourcePages; pageNum++) {
      let leftCanvas: HTMLCanvasElement | null = null;
      let rightCanvas: HTMLCanvasElement | null = null;
      let leftImgData: ImageData | null = null;
      let rightImgData: ImageData | null = null;

      if (pageNum <= pdfA.numPages) {
        const pageA = await pdfA.getPage(pageNum);
        const vp = pageA.getViewport({ scale: renderScale });
        leftCanvas = document.createElement('canvas');
        leftCanvas.width = Math.max(1, Math.floor(vp.width));
        leftCanvas.height = Math.max(1, Math.floor(vp.height));
        const ctx = leftCanvas.getContext('2d');
        if (ctx) {
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, leftCanvas.width, leftCanvas.height);
          await pageA.render({ canvasContext: ctx, viewport: vp, canvas: leftCanvas }).promise;
          leftImgData = ctx.getImageData(0, 0, leftCanvas.width, leftCanvas.height);
        }
      }

      if (pageNum <= pdfB.numPages) {
        const pageB = await pdfB.getPage(pageNum);
        const vp = pageB.getViewport({ scale: renderScale });
        rightCanvas = document.createElement('canvas');
        rightCanvas.width = Math.max(1, Math.floor(vp.width));
        rightCanvas.height = Math.max(1, Math.floor(vp.height));
        const ctx = rightCanvas.getContext('2d');
        if (ctx) {
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, rightCanvas.width, rightCanvas.height);
          await pageB.render({ canvasContext: ctx, viewport: vp, canvas: rightCanvas }).promise;
          rightImgData = ctx.getImageData(0, 0, rightCanvas.width, rightCanvas.height);
        }
      }

      const pixelDiff = computePagePixelDiff(
        leftImgData ? leftImgData.data : null,
        rightImgData ? rightImgData.data : null,
        leftImgData ? leftImgData.width : 0,
        leftImgData ? leftImgData.height : 0,
        rightImgData ? rightImgData.width : 0,
        rightImgData ? rightImgData.height : 0,
        { generateOverlayPixels: false },
      );

      if (leftCanvas && pixelDiff.hasDiff) {
        const ctx = leftCanvas.getContext('2d');
        if (ctx) {
          drawVisualHighlightsOnCanvas(
            ctx,
            leftCanvas.width,
            leftCanvas.height,
            pixelDiff.regions,
            'left',
          );
        }
      }
      if (rightCanvas && pixelDiff.hasDiff) {
        const ctx = rightCanvas.getContext('2d');
        if (ctx) {
          drawVisualHighlightsOnCanvas(
            ctx,
            rightCanvas.width,
            rightCanvas.height,
            pixelDiff.regions,
            'right',
          );
        }
      }

      renderedPages.push({
        pageNum,
        hasDiff: pixelDiff.hasDiff,
        changedPercent: pixelDiff.changedPercent,
        regionCount: pixelDiff.regions.length,
        leftDataUrl: leftCanvas ? leftCanvas.toDataURL('image/png') : null,
        rightDataUrl: rightCanvas ? rightCanvas.toDataURL('image/png') : null,
        leftWidth: leftCanvas ? leftCanvas.width : 0,
        leftHeight: leftCanvas ? leftCanvas.height : 0,
        rightWidth: rightCanvas ? rightCanvas.width : 0,
        rightHeight: rightCanvas ? rightCanvas.height : 0,
      });
    }
  } finally {
    await Promise.allSettled([taskA.destroy(), taskB.destroy()]);
  }

  const changedVisualPages = renderedPages.filter((p) => p.hasDiff);
  const pagesToExport =
    options.scope === 'changes' ? changedVisualPages : renderedPages;

  const doc = new jsPDF({
    orientation: 'landscape',
    unit: 'mm',
    format: 'a4',
    compress: true,
  });

  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const marginX = 14;
  const marginTop = 16;
  const marginBottom = 16;
  const contentWidth = pageWidth - marginX * 2;

  const coverEndY = renderReportCoverAndSummary(
    doc,
    docA,
    docB,
    diff,
    options,
    marginX,
    marginTop,
    contentWidth,
    'Halaman PDF Visual (Berdampingan)',
    true,
  );

  // Page-by-page visual overview card on Page 1
  doc.setFillColor(248, 250, 252);
  doc.setDrawColor(226, 232, 240);
  doc.setLineWidth(0.2);
  doc.rect(marginX, coverEndY + 2, contentWidth, 24, 'FD');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(COLOR_SLATE_900[0], COLOR_SLATE_900[1], COLOR_SLATE_900[2]);
  doc.text('Ringkasan Perbandingan Visual Per Halaman PDF', marginX + 4, coverEndY + 8.5);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.3);
  doc.setTextColor(COLOR_SLATE_600[0], COLOR_SLATE_600[1], COLOR_SLATE_600[2]);
  const visualSummaryLine =
    changedVisualPages.length === 0
      ? `Seluruh ${totalSourcePages} halaman PDF identik secara visual (0 area perubahan terdeteksi).`
      : `${changedVisualPages.length} dari ${totalSourcePages} halaman PDF memiliki perbedaan visual. Halaman berubah: ${changedVisualPages
          .map((p) => `Hal. ${p.pageNum} (${p.regionCount} area)`)
          .join(', ')}.`;
  doc.text(sanitizePdfText(visualSummaryLine), marginX + 4, coverEndY + 14.5, {
    maxWidth: contentWidth - 8,
  });

  doc.setFontSize(7.6);
  doc.setTextColor(COLOR_SLATE_500[0], COLOR_SLATE_500[1], COLOR_SLATE_500[2]);
  doc.text(
    pagesToExport.length > 0
      ? `Menampilkan ${pagesToExport.length} pasangan halaman ter-render pada halaman laporan berikutnya.`
      : 'Tidak ada halaman berubah yang perlu dirender sesuai cakupan yang dipilih.',
    marginX + 4,
    coverEndY + 21.5,
  );

  // Render each selected PDF page pair on its own A4 Landscape sheet
  const colGap = 5;
  const colW = (contentWidth - colGap) / 2;
  const rightX = marginX + colW + colGap;
  const headerBarY = 14.5;
  const frameTopY = 23.5;
  const maxFrameH = pageHeight - marginBottom - frameTopY - 2;

  for (const vp of pagesToExport) {
    doc.addPage();
    drawRunningHeaderBar(doc, docA, docB, marginX, pageWidth, contentWidth);

    // Page comparison strip header
    doc.setFillColor(241, 245, 249);
    doc.setDrawColor(203, 213, 225);
    doc.setLineWidth(0.2);
    doc.rect(marginX, headerBarY, contentWidth, 7.2, 'FD');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.4);
    doc.setTextColor(COLOR_SLATE_900[0], COLOR_SLATE_900[1], COLOR_SLATE_900[2]);
    doc.text(
      `Halaman PDF ${vp.pageNum} dari ${totalSourcePages}`,
      marginX + 3,
      headerBarY + 4.8,
    );

    const statusText = vp.hasDiff
      ? `Berubah · ${vp.regionCount} area sorotan (${vp.changedPercent.toFixed(2)}% piksel)`
      : 'Identik secara visual';
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8);
    if (vp.hasDiff) doc.setTextColor(COLOR_AMBER_TEXT[0], COLOR_AMBER_TEXT[1], COLOR_AMBER_TEXT[2]);
    else doc.setTextColor(4, 120, 87);
    doc.text(sanitizePdfText(statusText), pageWidth - marginX - 3, headerBarY + 4.8, {
      align: 'right',
    });

    // Draw Left (Original A) & Right (Revised B) page frames
    const drawSideFrame = (
      x: number,
      title: string,
      dataUrl: string | null,
      imgW: number,
      imgH: number,
    ) => {
      doc.setFillColor(248, 250, 252);
      doc.setDrawColor(203, 213, 225);
      doc.setLineWidth(0.2);
      doc.rect(x, frameTopY, colW, maxFrameH, 'FD');

      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.4);
      doc.setTextColor(COLOR_SLATE_600[0], COLOR_SLATE_600[1], COLOR_SLATE_600[2]);
      doc.text(sanitizePdfText(title), x + 2.5, frameTopY + 4.3, { maxWidth: colW - 5 });

      const innerTop = frameTopY + 6;
      const innerW = colW - 4;
      const innerH = maxFrameH - 8;

      if (!dataUrl || imgW <= 0 || imgH <= 0) {
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(8.5);
        doc.setTextColor(COLOR_SLATE_500[0], COLOR_SLATE_500[1], COLOR_SLATE_500[2]);
        doc.text('Halaman tidak tersedia pada dokumen ini.', x + colW / 2, innerTop + innerH / 2, {
          align: 'center',
        });
        return;
      }

      const scale = Math.min(innerW / imgW, innerH / imgH);
      const drawW = imgW * scale;
      const drawH = imgH * scale;
      const drawX = x + (colW - drawW) / 2;
      const drawY = innerTop + (innerH - drawH) / 2;

      doc.addImage(dataUrl, 'PNG', drawX, drawY, drawW, drawH, undefined, 'FAST');
      doc.setDrawColor(203, 213, 225);
      doc.setLineWidth(0.25);
      doc.rect(drawX, drawY, drawW, drawH, 'S');
    };

    drawSideFrame(
      marginX,
      `Dokumen Asli (A) · Hal. ${vp.pageNum}`,
      vp.leftDataUrl,
      vp.leftWidth,
      vp.leftHeight,
    );
    drawSideFrame(
      rightX,
      `Dokumen Revisi (B) · Hal. ${vp.pageNum}`,
      vp.rightDataUrl,
      vp.rightWidth,
      vp.rightHeight,
    );
  }

  drawRunningFooters(doc, marginX);

  const safeName = options.fileName.trim().endsWith('.pdf')
    ? options.fileName.trim()
    : `${options.fileName.trim() || 'laporan-perbandingan'}.pdf`;

  const bytes = new Uint8Array(doc.output('arraybuffer'));
  if (triggerDownload) {
    doc.save(safeName);
  }

  return {
    pageCount: doc.getNumberOfPages(),
    exportedRows: pagesToExport.length,
    fileName: safeName,
    bytes,
  };
}
