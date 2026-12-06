import assert from 'node:assert/strict';
import { jsPDF } from 'jspdf';
import { test } from 'vitest';
import { computeDocumentDiff } from './diffAlgorithm';
import { detectDocumentFormat, parseDocumentAsync } from './diffService';
import { buildDocxBuffer } from './docxParser';
import { buildBlocksFromPdfPages, isPdfSignature, parsePdfBuffer } from './pdfParser';

function createSimplePdfBytes(lines: Array<{ text: string; size?: number; bold?: boolean; y: number; x?: number }>): Uint8Array {
  const doc = new jsPDF({ unit: 'pt', format: 'a4' });
  doc.setProperties({ title: 'Dokumen Uji PDF', author: 'Tim QA' });
  for (const item of lines) {
    doc.setFont('helvetica', item.bold ? 'bold' : 'normal');
    doc.setFontSize(item.size ?? 11);
    doc.text(item.text, item.x ?? 48, item.y);
  }
  return new Uint8Array(doc.output('arraybuffer'));
}

test('isPdfSignature and detectDocumentFormat identify PDF and DOCX reliably', () => {
  const pdfBytes = createSimplePdfBytes([{ text: 'Halo PDF', y: 60 }]);
  const docxBytes = buildDocxBuffer([{ kind: 'paragraph', text: 'Halo DOCX' }]);
  const garbage = new TextEncoder().encode('plain text file');

  assert.equal(isPdfSignature(pdfBytes), true);
  assert.equal(isPdfSignature(docxBytes), false);

  assert.equal(detectDocumentFormat(pdfBytes, 'dokumen.pdf'), 'pdf');
  assert.equal(detectDocumentFormat(pdfBytes, 'tanpa-ekstensi'), 'pdf');
  assert.equal(detectDocumentFormat(docxBytes, 'dokumen.docx'), 'docx');
  assert.equal(detectDocumentFormat(docxBytes, 'tanpa-ekstensi'), 'docx');
  assert.equal(detectDocumentFormat(garbage, 'catatan.txt'), 'unknown');
});

test('parsePdfBuffer extracts headings, wrapped paragraphs, lists, tables, and metadata', async () => {
  const pdfBytes = createSimplePdfBytes([
    { text: 'JUDUL LAPORAN UTAMA', size: 16, bold: true, y: 60 },
    { text: 'Paragraf pembuka menjelaskan ruang lingkup pemeriksaan dokumen.', size: 11, y: 95 },
    { text: '- Butir pemeriksaan pertama selesai diverifikasi.', size: 11, y: 130 },
    { text: 'Item', size: 10.5, bold: true, x: 48, y: 170 },
    { text: 'Nilai', size: 10.5, bold: true, x: 260, y: 170 },
    { text: 'Server Utama', size: 10.5, x: 48, y: 190 },
    { text: 'Rp 50.000.000', size: 10.5, x: 260, y: 190 },
  ]);

  const parsed = await parsePdfBuffer(pdfBytes, 'laporan.pdf');
  assert.equal(parsed.format, 'pdf');
  assert.equal(parsed.pageCount, 1);
  assert.equal(parsed.metadata.title, 'Dokumen Uji PDF');
  assert.equal(parsed.metadata.creator, 'Tim QA');
  assert.equal(parsed.blocks[0]?.kind, 'heading1');
  assert.ok(parsed.blocks.some((b) => b.kind === 'list'));
  assert.ok(parsed.blocks.some((b) => b.kind === 'table' && b.tableRows?.length === 2));
});

test('supports cross-format DOCX vs PDF comparison via parseDocumentAsync', async () => {
  const docxBytes = buildDocxBuffer([
    { kind: 'heading1', text: 'SURAT PERNYATAAN RESMI' },
    { kind: 'paragraph', text: 'Nilai kontrak disepakati sebesar Rp 100.000.000.' },
  ]);
  const pdfBytes = createSimplePdfBytes([
    { text: 'SURAT PERNYATAAN RESMI', size: 16, bold: true, y: 60 },
    { text: 'Nilai kontrak disepakati sebesar Rp 125.000.000.', size: 11, y: 96 },
  ]);

  const [docA, docB] = await Promise.all([
    parseDocumentAsync(new Uint8Array(docxBytes).buffer, 'surat.docx', docxBytes.byteLength),
    parseDocumentAsync(new Uint8Array(pdfBytes).buffer, 'surat.pdf', pdfBytes.byteLength),
  ]);

  const diff = computeDocumentDiff(docA.blocks, docB.blocks, {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  assert.equal(diff.stats.equalCount, 1);
  assert.equal(diff.stats.modifiedCount, 1);
  assert.equal(diff.stats.totalChanges, 1);
});

test('parsePdfBuffer rejects invalid binaries and image-only blank PDFs with clear Indonesian errors', async () => {
  const invalid = new TextEncoder().encode('not a pdf');
  await assert.rejects(
    () => parsePdfBuffer(invalid, 'rusak.pdf'),
    /bukan dokumen PDF yang valid/i,
  );

  // Blank PDF with no text layer simulates a scanned image-only PDF
  const blankPdf = new jsPDF({ unit: 'pt', format: 'a4' });
  const blankBytes = new Uint8Array(blankPdf.output('arraybuffer'));
  await assert.rejects(
    () => parsePdfBuffer(blankBytes, 'scan.pdf'),
    /tidak memiliki lapisan teks/i,
  );
});

test('buildBlocksFromPdfPages merges soft-wrapped lines and splits distinct paragraphs', () => {
  const blocks = buildBlocksFromPdfPages([
    [
      { str: 'Baris pertama paragraf', x: 48, y: 700, width: 140, height: 11, fontName: 'Helvetica' },
      { str: 'lanjutan baris kedua.', x: 48, y: 686, width: 130, height: 11, fontName: 'Helvetica' },
      { str: 'Paragraf kedua terpisah jarak.', x: 48, y: 650, width: 180, height: 11, fontName: 'Helvetica' },
    ],
  ]);

  assert.equal(blocks.length, 2);
  assert.equal(blocks[0].text, 'Baris pertama paragraf lanjutan baris kedua.');
  assert.equal(blocks[1].text, 'Paragraf kedua terpisah jarak.');
});
