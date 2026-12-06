import { test } from 'vitest';
import assert from 'node:assert/strict';
import { computeDocumentDiff } from './diffAlgorithm';
import { parseDocxBuffer } from './docxParser';
import { exportComparisonToPdf } from './pdfExporter';
import { parsePdfBuffer } from './pdfParser';
import { generateSampleDocxPair } from './sampleDocuments';

async function extractAllPdfText(bytes: Uint8Array): Promise<string> {
  const parsed = await parsePdfBuffer(bytes, 'exported.pdf');
  return parsed.blocks.map((b) => b.text).join('\n');
}

test('exports PKS comparison (full mode with styles, tables & images) with updated stats and highlights', async () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('pks');
  const docA = parseDocxBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const docB = parseDocxBuffer(new Uint8Array(newBuffer), meta.revisedName);
  const diff = computeDocumentDiff(docA.blocks, docB.blocks, {
    mode: 'full',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  const splitSummary = exportComparisonToPdf(
    docA,
    docB,
    diff,
    {
      scope: 'changes',
      layout: 'split',
      includeSummary: true,
      includeLineNumbers: true,
      fileName: 'laporan-split',
    },
    false,
  );

  assert.ok(splitSummary.pageCount >= 2);
  assert.equal(splitSummary.exportedRows, diff.stats.totalChanges);
  assert.equal(splitSummary.fileName, 'laporan-split.pdf');

  const splitText = await extractAllPdfText(splitSummary.bytes);
  assert.match(splitText, /Paragraf Berubah/);
  assert.match(splitText, /Selisih Karakter/);
  assert.match(splitText, /Selisih Kata/);
  assert.match(splitText, /Format & Gaya/);
  assert.match(splitText, /Perubahan Gambar/);
  assert.match(splitText, /Ringkasan tabel:/);
  assert.match(splitText, /\[Format & media:/);
  assert.match(splitText, /DocDiff -- Laporan Perbandingan Dokumen/);
  assert.doesNotMatch(splitText, /Laporan Perbandingan Dokumen DOCX/);

  const unifiedSummary = exportComparisonToPdf(
    docA,
    docB,
    diff,
    {
      scope: 'all',
      layout: 'unified',
      includeSummary: true,
      includeLineNumbers: true,
      fileName: 'laporan-unified.pdf',
    },
    false,
  );

  assert.ok(unifiedSummary.pageCount >= 2);
  assert.equal(unifiedSummary.exportedRows, diff.stats.totalRows);
  assert.equal(unifiedSummary.fileName, 'laporan-unified.pdf');

  const unifiedText = await extractAllPdfText(unifiedSummary.bytes);
  assert.match(unifiedText, /Perbandingan Tabel Terstruktur/);
  assert.match(unifiedText, /Ringkasan tabel:/);
  // Inline unified report should not fall back to raw ASCII [-...-] markers
  assert.doesNotMatch(unifiedText, /\[-[^\]]+-\]/);
});

test('exports whitespace/tab preset preserving explicit [TAB] markers and whitespace notes', async () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('whitespace');
  const docA = parseDocxBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const docB = parseDocxBuffer(new Uint8Array(newBuffer), meta.revisedName);
  const diff = computeDocumentDiff(docA.blocks, docB.blocks, {
    mode: 'full',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  const splitSummary = exportComparisonToPdf(
    docA,
    docB,
    diff,
    {
      scope: 'changes',
      layout: 'split',
      includeSummary: true,
      includeLineNumbers: true,
      fileName: 'laporan-spasi-tab.pdf',
    },
    false,
  );

  assert.ok(splitSummary.pageCount >= 1);
  assert.ok(splitSummary.exportedRows > 0);
  const splitText = await extractAllPdfText(splitSummary.bytes);
  assert.match(splitText, /\[TAB\]/);
  assert.match(splitText, /\[Spasi & Tab:/);
});

test('exports style-only preset with format change notes and summary counts', async () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('style-only');
  const docA = parseDocxBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const docB = parseDocxBuffer(new Uint8Array(newBuffer), meta.revisedName);
  const diff = computeDocumentDiff(docA.blocks, docB.blocks, {
    mode: 'full',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  assert.ok(diff.stats.styleOnlyCount > 0);

  const unifiedSummary = exportComparisonToPdf(
    docA,
    docB,
    diff,
    {
      scope: 'changes',
      layout: 'unified',
      includeSummary: true,
      includeLineNumbers: true,
      fileName: 'laporan-gaya.pdf',
    },
    false,
  );

  const text = await extractAllPdfText(unifiedSummary.bytes);
  assert.match(text, /\[Format & media:/);
  assert.match(text, /Ubah Format/);
});

test('exports PDF vs PDF comparison with PDF format badges and page counts in metadata', async () => {
  const { meta, oldBuffer, newBuffer } = generateSampleDocxPair('pdf-kontrak');
  const docA = await parsePdfBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const docB = await parsePdfBuffer(new Uint8Array(newBuffer), meta.revisedName);
  const diff = computeDocumentDiff(docA.blocks, docB.blocks, {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  const summary = exportComparisonToPdf(
    docA,
    docB,
    diff,
    {
      scope: 'changes',
      layout: 'split',
      includeSummary: true,
      includeLineNumbers: true,
      fileName: 'laporan-pdf-kontrak.pdf',
    },
    false,
  );

  assert.ok(summary.pageCount >= 1);
  assert.ok(summary.exportedRows > 0);
  const text = await extractAllPdfText(summary.bytes);
  assert.match(text, /DOKUMEN ASLI \(A\).*PDF/);
  assert.match(text, /DOKUMEN REVISI \(B\).*PDF/);
  assert.match(text, /2 halaman/);
});

test('exports clean 1-page PDF when comparing identical documents with changes-only scope', async () => {
  const { meta, oldBuffer } = generateSampleDocxPair('sop');
  const docA = parseDocxBuffer(new Uint8Array(oldBuffer), meta.originalName);
  const diff = computeDocumentDiff(docA.blocks, docA.blocks, {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  const summary = exportComparisonToPdf(
    docA,
    docA,
    diff,
    {
      scope: 'changes',
      layout: 'split',
      includeSummary: true,
      includeLineNumbers: false,
      fileName: 'identik.pdf',
    },
    false,
  );

  assert.equal(summary.pageCount, 1);
  assert.equal(summary.exportedRows, 0);
  const text = await extractAllPdfText(summary.bytes);
  assert.match(text, /Tidak ditemukan perbedaan antara kedua dokumen\./);
});
