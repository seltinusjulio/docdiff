import { jsPDF } from 'jspdf';
import type { DiffResult, DiffRow, ParsedDocument, PdfExportOptions } from '../types/diff';
import { describeWhitespaceDiffNote } from '../utils/whitespaceDiff';

/**
 * Sanitizes characters outside standard WinAnsi range so jsPDF Helvetica renders crisply
 * without garbled glyphs.
 */
function sanitizePdfText(text: string): string {
  return text
    .replace(/\u00AD[ \t]*\r?\n[ \t]*/g, '')
    .replace(/\u00AD/g, '')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/\u2014/g, '--')
    .replace(/\u2013/g, '-')
    .replace(/\u2212/g, '-')
    .replace(/\u00A0/g, ' ')
    .replace(/\t/g, '    ');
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

function formatBlockPlainText(row: DiffRow, side: 'old' | 'new'): string {
  const block = side === 'old' ? row.oldBlock : row.newBlock;
  if (!block) return '';
  let content = block.text;
  if (block.kind === 'table' && block.tableRows) {
    content = block.tableRows.map((r) => '| ' + r.join(' | ') + ' |').join('\n');
  } else if (block.kind === 'image' && block.image) {
    const kb =
      block.image.byteLength < 1024
        ? `${block.image.byteLength} B`
        : `${(block.image.byteLength / 1024).toFixed(1)} KB`;
    content = `[Gambar: ${block.image.altText || block.image.fileName} (${block.image.fileName}, ${kb})]`;
  } else if (block.kind === 'list') {
    content = `- ${block.text}`;
  }
  if (side === 'new' && row.type === 'modify') {
    const wsNote = describeWhitespaceDiffNote(row.oldSpans, row.newSpans);
    if (wsNote) {
      content += `\n[Spasi & Tab: ${wsNote}]`;
    }
  }
  if (side === 'new' && row.styleChanges && row.styleChanges.length > 0) {
    content += `\n[Format & media: ${row.styleChanges.join(' | ')}]`;
  }
  return content;
}

function formatUnifiedChangeText(row: DiffRow): string {
  let content: string;
  if (row.type === 'modify' && row.unifiedSpans && row.unifiedSpans.length > 0) {
    content = row.unifiedSpans
      .map((s) => {
        const display = s.type === 'equal' ? s.text : s.text.replace(/\t/g, '[TAB]');
        if (s.type === 'delete') return `[-${display}-]`;
        if (s.type === 'insert') return `[+${display}+]`;
        return display;
      })
      .join('');
    const wsNote = describeWhitespaceDiffNote(row.oldSpans, row.newSpans);
    if (wsNote) {
      content += `\n[Spasi & Tab: ${wsNote}]`;
    }
    if (row.styleChanges && row.styleChanges.length > 0) {
      content += `\n[Format & media: ${row.styleChanges.join(' | ')}]`;
    }
    return content;
  }
  if (row.type === 'delete') return formatBlockPlainText(row, 'old');
  return formatBlockPlainText(row, 'new');
}

export interface PdfGenerationSummary {
  pageCount: number;
  exportedRows: number;
  fileName: string;
  bytes: Uint8Array;
}

/**
 * Generates a publication-grade offline PDF comparison report directly in the browser.
 * Returns the jsPDF instance (and triggers download when `triggerDownload` is true).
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
  const generatedAt = formatDateIndonesian(new Date());

  const rowsToExport =
    options.scope === 'changes'
      ? diff.rows.filter((r) => r.type !== 'equal')
      : diff.rows;

  let y = marginTop;

  const drawRunningHeader = () => {
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8);
    doc.setTextColor(71, 85, 105);
    doc.text('DocDiff — Laporan Perbandingan Dokumen DOCX', marginX, 9.5);
    doc.setFont('helvetica', 'normal');
    doc.text(
      sanitizePdfText(`${docA.fileName} vs ${docB.fileName}`),
      pageWidth - marginX,
      9.5,
      { align: 'right', maxWidth: contentWidth * 0.55 },
    );
    doc.setDrawColor(226, 232, 240);
    doc.setLineWidth(0.25);
    doc.line(marginX, 11.5, pageWidth - marginX, 11.5);
  };

  const ensureSpace = (neededHeight: number) => {
    if (y + neededHeight > pageHeight - marginBottom) {
      doc.addPage();
      drawRunningHeader();
      y = marginTop + 2;
      if (options.layout === 'split') {
        drawSplitColumnHeader();
      }
    }
  };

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
    doc.setFontSize(8.5);
    doc.setTextColor(15, 23, 42);
    doc.text(sanitizePdfText(`Dokumen Asli (A): ${docA.fileName}`), marginX + 2.5, y + 4.7, {
      maxWidth: colW - 5,
    });
    doc.text(
      sanitizePdfText(`Dokumen Revisi (B): ${docB.fileName}`),
      marginX + colW + colGap + 2.5,
      y + 4.7,
      { maxWidth: colW - 5 },
    );
    y += 9;
  };

  // --- Cover / Executive Header on Page 1 ---
  doc.setFillColor(15, 23, 42);
  doc.rect(marginX, y, contentWidth, 18, 'F');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(14);
  doc.setTextColor(255, 255, 255);
  doc.text('LAPORAN PERBANDINGAN DOKUMEN', marginX + 5, y + 7.5);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.5);
  doc.setTextColor(203, 213, 225);
  doc.text(
    sanitizePdfText(
      `Dibuat secara lokal (offline) oleh DocDiff · ${generatedAt} · Cakupan: ${
        options.scope === 'changes' ? 'Hanya Perubahan' : 'Semua Paragraf'
      }`,
    ),
    marginX + 5,
    y + 13.5,
  );
  y += 22;

  // Document pair metadata box
  const halfW = (contentWidth - 4) / 2;
  doc.setDrawColor(226, 232, 240);
  doc.setFillColor(248, 250, 252);
  doc.rect(marginX, y, halfW, 17, 'FD');
  doc.rect(marginX + halfW + 4, y, halfW, 17, 'FD');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8);
  doc.setTextColor(100, 116, 139);
  doc.text('DOKUMEN ASLI (A)', marginX + 3, y + 4.5);
  doc.text('DOKUMEN REVISI (B)', marginX + halfW + 7, y + 4.5);

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(9.5);
  doc.setTextColor(15, 23, 42);
  doc.text(sanitizePdfText(docA.fileName), marginX + 3, y + 9.5, { maxWidth: halfW - 6 });
  doc.text(sanitizePdfText(docB.fileName), marginX + halfW + 7, y + 9.5, { maxWidth: halfW - 6 });

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8);
  doc.setTextColor(71, 85, 105);
  doc.text(
    `${docA.blocks.length} bagian · ${docA.wordCount.toLocaleString('id-ID')} kata · ${docA.tableCount} tabel${docA.imageCount > 0 ? ` · ${docA.imageCount} gambar` : ''}`,
    marginX + 3,
    y + 14.2,
  );
  doc.text(
    `${docB.blocks.length} bagian · ${docB.wordCount.toLocaleString('id-ID')} kata · ${docB.tableCount} tabel${docB.imageCount > 0 ? ` · ${docB.imageCount} gambar` : ''}`,
    marginX + halfW + 7,
    y + 14.2,
  );
  y += 21;

  // Optional Executive Summary Metrics Strip
  if (options.includeSummary) {
    const metrics = [
      { label: 'Kemiripan', value: `${diff.stats.similarityPercent}%`, color: [15, 23, 42] as const },
      { label: 'Ditambahkan [+]', value: `+${diff.stats.addedCount}`, color: [4, 120, 87] as const },
      { label: 'Dihapus [-]', value: `-${diff.stats.removedCount}`, color: [185, 28, 28] as const },
      { label: 'Diubah [~]', value: `${diff.stats.modifiedCount}`, color: [180, 83, 9] as const },
      { label: 'Tidak Berubah', value: `${diff.stats.equalCount}`, color: [71, 85, 105] as const },
    ];
    const boxW = contentWidth / metrics.length;
    doc.setDrawColor(226, 232, 240);
    doc.setFillColor(255, 255, 255);
    doc.rect(marginX, y, contentWidth, 14, 'FD');

    metrics.forEach((m, idx) => {
      const x = marginX + idx * boxW;
      if (idx > 0) {
        doc.setDrawColor(226, 232, 240);
        doc.line(x, y + 2, x, y + 12);
      }
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.5);
      doc.setTextColor(100, 116, 139);
      doc.text(m.label, x + 3, y + 5);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(11);
      doc.setTextColor(m.color[0], m.color[1], m.color[2]);
      doc.text(m.value, x + 3, y + 11);
    });
    y += 17;

    // Color & Marker Legend
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.5);
    doc.setTextColor(71, 85, 105);
    doc.text(
      'Legenda Penandaan:   [+] Bagian Ditambahkan   |   [-] Bagian Dihapus   |   [~] Bagian Diubah (teks [-dihapus-] dan [+ditambah+])',
      marginX,
      y + 2,
    );
    y += 7;
  }

  // Empty-changes notice if scope === 'changes' and docs are identical
  if (rowsToExport.length === 0) {
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(226, 232, 240);
    doc.rect(marginX, y, contentWidth, 16, 'FD');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10);
    doc.setTextColor(15, 23, 42);
    doc.text('Tidak ditemukan perbedaan antara kedua dokumen.', marginX + 5, y + 9.5);
  } else if (options.layout === 'split') {
    drawSplitColumnHeader();
    const colGap = 4;
    const colW = (contentWidth - colGap) / 2;
    const numColW = options.includeLineNumbers ? 10 : 0;
    const textW = colW - numColW - 5;
    const lineH = 4.2;

    for (const row of rowsToExport) {
      const leftText = sanitizePdfText(formatBlockPlainText(row, 'old'));
      const rightText = sanitizePdfText(formatBlockPlainText(row, 'new'));

      const isHeading =
        row.oldBlock?.kind.startsWith('heading') || row.newBlock?.kind.startsWith('heading');
      doc.setFont('helvetica', isHeading ? 'bold' : 'normal');
      doc.setFontSize(isHeading ? 9.5 : 8.5);

      const leftLines: string[] = leftText ? doc.splitTextToSize(leftText, textW) : [];
      const rightLines: string[] = rightText ? doc.splitTextToSize(rightText, textW) : [];
      const maxLines = Math.max(leftLines.length, rightLines.length, 1);
      const rowHeight = maxLines * lineH + 4;

      // Chunk extremely tall blocks if needed, otherwise paginate cleanly
      if (rowHeight > pageHeight - marginTop - marginBottom - 16) {
        // Render paragraph line-by-line across pages for huge single paragraphs
        const maxPerPage = Math.floor((pageHeight - marginTop - marginBottom - 20) / lineH);
        let offset = 0;
        while (offset < maxLines) {
          const sliceCount = Math.min(maxPerPage, maxLines - offset);
          const sliceH = sliceCount * lineH + 4;
          ensureSpace(sliceH);
          renderSplitSlice(
            doc,
            row,
            leftLines.slice(offset, offset + sliceCount),
            rightLines.slice(offset, offset + sliceCount),
            marginX,
            y,
            colW,
            colGap,
            numColW,
            sliceH,
            lineH,
            offset === 0 && options.includeLineNumbers,
            isHeading,
          );
          y += sliceH + 1;
          offset += sliceCount;
        }
      } else {
        ensureSpace(rowHeight + 1);
        renderSplitSlice(
          doc,
          row,
          leftLines,
          rightLines,
          marginX,
          y,
          colW,
          colGap,
          numColW,
          rowHeight,
          lineH,
          options.includeLineNumbers,
          isHeading,
        );
        y += rowHeight + 1;
      }
    }
  } else {
    // Unified Portrait Layout
    const markerW = 11;
    const numW = options.includeLineNumbers ? 14 : 0;
    const textW = contentWidth - markerW - numW - 6;
    const lineH = 4.5;

    for (const row of rowsToExport) {
      const isHeading =
        row.oldBlock?.kind.startsWith('heading') || row.newBlock?.kind.startsWith('heading');
      doc.setFont('helvetica', isHeading ? 'bold' : 'normal');
      doc.setFontSize(isHeading ? 10 : 8.8);

      const contentText = sanitizePdfText(formatUnifiedChangeText(row));
      const lines: string[] = contentText ? doc.splitTextToSize(contentText, textW) : [''];
      const maxPerPage = Math.floor((pageHeight - marginTop - marginBottom - 14) / lineH);

      let offset = 0;
      while (offset < lines.length) {
        const sliceCount = Math.min(maxPerPage, lines.length - offset);
        const sliceLines = lines.slice(offset, offset + sliceCount);
        const boxH = sliceLines.length * lineH + 4.5;
        ensureSpace(boxH + 1);

        // Background tint
        if (row.type === 'insert') {
          doc.setFillColor(236, 253, 245);
          doc.setDrawColor(167, 243, 208);
        } else if (row.type === 'delete') {
          doc.setFillColor(254, 242, 242);
          doc.setDrawColor(254, 202, 202);
        } else if (row.type === 'modify') {
          doc.setFillColor(255, 251, 235);
          doc.setDrawColor(253, 230, 138);
        } else {
          doc.setFillColor(255, 255, 255);
          doc.setDrawColor(241, 245, 249);
        }
        doc.setLineWidth(0.2);
        doc.rect(marginX, y, contentWidth, boxH, 'FD');

        // Marker badge text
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
          doc.text(marker, marginX + 2.5, y + 5);
        }

        if (offset === 0 && options.includeLineNumbers) {
          doc.setFont('courier', 'normal');
          doc.setFontSize(7.5);
          doc.setTextColor(100, 116, 139);
          const numLabel = `${row.oldNumber ?? '-'}/${row.newNumber ?? '-'}`;
          doc.text(numLabel, marginX + markerW + 1, y + 5);
        }

        // Body text
        doc.setFont('helvetica', isHeading ? 'bold' : 'normal');
        doc.setFontSize(isHeading ? 10 : 8.8);
        if (row.type === 'insert') doc.setTextColor(6, 95, 70);
        else if (row.type === 'delete') doc.setTextColor(153, 27, 27);
        else doc.setTextColor(15, 23, 42);

        doc.text(sliceLines, marginX + markerW + numW + 3, y + 5, { lineHeightFactor: 1.32 });

        y += boxH + 1.2;
        offset += sliceCount;
      }
    }
  }

  // Running footer with page numbers on every page
  const totalPages = doc.getNumberOfPages();
  for (let p = 1; p <= totalPages; p++) {
    doc.setPage(p);
    doc.setDrawColor(226, 232, 240);
    doc.setLineWidth(0.2);
    doc.line(marginX, pageHeight - 11.5, pageWidth - marginX, pageHeight - 11.5);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.5);
    doc.setTextColor(100, 116, 139);
    doc.text(
      'Diproses 100% secara offline — Privasi dokumen terjaga di perangkat lokal',
      marginX,
      pageHeight - 7.5,
    );
    doc.text(`Halaman ${p} dari ${totalPages}`, pageWidth - marginX, pageHeight - 7.5, {
      align: 'right',
    });
  }

  const safeName = options.fileName.trim().endsWith('.pdf')
    ? options.fileName.trim()
    : `${options.fileName.trim() || 'laporan-perbandingan'}.pdf`;

  const bytes = new Uint8Array(doc.output('arraybuffer'));

  if (triggerDownload) {
    doc.save(safeName);
  }

  return {
    pageCount: totalPages,
    exportedRows: rowsToExport.length,
    fileName: safeName,
    bytes,
  };
}

function renderSplitSlice(
  doc: jsPDF,
  row: DiffRow,
  leftLines: string[],
  rightLines: string[],
  marginX: number,
  y: number,
  colW: number,
  colGap: number,
  numColW: number,
  boxH: number,
  _lineH: number,
  showNumbers: boolean,
  isHeading: boolean | undefined,
): void {
  const rightX = marginX + colW + colGap;

  // Left cell background
  if (row.type === 'delete' || row.type === 'modify') {
    doc.setFillColor(254, 242, 242);
    doc.setDrawColor(254, 202, 202);
  } else if (row.type === 'insert') {
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(226, 232, 240);
  } else {
    doc.setFillColor(255, 255, 255);
    doc.setDrawColor(241, 245, 249);
  }
  doc.setLineWidth(0.2);
  doc.rect(marginX, y, colW, boxH, 'FD');

  // Right cell background
  if (row.type === 'insert' || row.type === 'modify') {
    doc.setFillColor(236, 253, 245);
    doc.setDrawColor(167, 243, 208);
  } else if (row.type === 'delete') {
    doc.setFillColor(248, 250, 252);
    doc.setDrawColor(226, 232, 240);
  } else {
    doc.setFillColor(255, 255, 255);
    doc.setDrawColor(241, 245, 249);
  }
  doc.rect(rightX, y, colW, boxH, 'FD');

  if (showNumbers) {
    doc.setFont('courier', 'normal');
    doc.setFontSize(7.5);
    doc.setTextColor(100, 116, 139);
    if (row.oldNumber !== undefined) {
      const prefix = row.type === 'delete' ? '-' : row.type === 'modify' ? '~' : '';
      doc.text(`${prefix}${row.oldNumber}`, marginX + 2, y + 4.8);
    }
    if (row.newNumber !== undefined) {
      const prefix = row.type === 'insert' ? '+' : row.type === 'modify' ? '~' : '';
      doc.text(`${prefix}${row.newNumber}`, rightX + 2, y + 4.8);
    }
  }

  doc.setFont('helvetica', isHeading ? 'bold' : 'normal');
  doc.setFontSize(isHeading ? 9.5 : 8.5);

  if (leftLines.length > 0) {
    if (row.type === 'delete' || row.type === 'modify') doc.setTextColor(153, 27, 27);
    else doc.setTextColor(15, 23, 42);
    doc.text(leftLines, marginX + numColW + 2.5, y + 4.8, { lineHeightFactor: 1.3 });
  }

  if (rightLines.length > 0) {
    if (row.type === 'insert' || row.type === 'modify') doc.setTextColor(6, 95, 70);
    else doc.setTextColor(15, 23, 42);
    doc.text(rightLines, rightX + numColW + 2.5, y + 4.8, { lineHeightFactor: 1.3 });
  }
}
