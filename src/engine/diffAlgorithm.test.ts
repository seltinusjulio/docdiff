import { test } from 'vitest';
import assert from 'node:assert/strict';
import { computeDocumentDiff, computeWordDiff, fnv1aHash } from './diffAlgorithm';
import type { DocBlock } from '../types/diff';

function makeBlocks(texts: string[]): DocBlock[] {
  return texts.map((text, id) => ({ id, kind: 'paragraph', text }));
}

test('fnv1aHash is deterministic and separates distinct inputs', () => {
  assert.equal(fnv1aHash('Pasal 1'), fnv1aHash('Pasal 1'));
  assert.notEqual(fnv1aHash('Pasal 1'), fnv1aHash('Pasal 2'));
});

test('identical documents report 100% similarity and zero changes', () => {
  const blocks = makeBlocks(['Judul Dokumen', 'Paragraf pertama.', 'Paragraf kedua.']);
  const result = computeDocumentDiff(blocks, blocks);

  assert.equal(result.stats.totalChanges, 0);
  assert.equal(result.stats.equalCount, 3);
  assert.equal(result.stats.similarityPercent, 100);
  assert.equal(result.changeRowIndices.length, 0);
});

test('detects additions, deletions, and word-level modifications accurately', () => {
  const oldDocs = makeBlocks([
    'Pasal 1 — Ketentuan Umum',
    'Biaya layanan adalah Rp 85.000.000 per bulan.',
    'Klausul lama yang harus dihapus sepenuhnya.',
    'Penutup perjanjian ini berlaku sah.',
  ]);
  const newDocs = makeBlocks([
    'Pasal 1 — Ketentuan Umum',
    'Biaya layanan adalah Rp 98.500.000 per bulan.',
    'Klausul baru tentang perlindungan data pribadi.',
    'Penutup perjanjian ini berlaku sah.',
  ]);

  const result = computeDocumentDiff(oldDocs, newDocs);

  assert.equal(result.stats.equalCount, 2);
  assert.equal(result.stats.modifiedCount, 1);
  assert.equal(result.stats.removedCount, 1);
  assert.equal(result.stats.addedCount, 1);

  const modRow = result.rows.find((r) => r.type === 'modify');
  assert.ok(modRow, 'Expected a modified row for the fee paragraph');
  assert.ok(modRow.oldSpans?.some((s) => s.type === 'delete' && s.text.includes('85')));
  assert.ok(modRow.newSpans?.some((s) => s.type === 'insert' && s.text.includes('98')));
});

test('respects ignoreWhitespace and ignoreCase diff options', () => {
  const oldDocs = makeBlocks(['Pasal   1   Ruang Lingkup']);
  const newDocs = makeBlocks(['pasal 1 ruang lingkup']);

  const strict = computeDocumentDiff(oldDocs, newDocs, {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });
  assert.equal(strict.stats.totalChanges, 1);

  const relaxed = computeDocumentDiff(oldDocs, newDocs, {
    mode: 'text',
    ignoreWhitespace: true,
    ignoreCase: true,
    ignoreSoftHyphen: false,
  });
  assert.equal(relaxed.stats.totalChanges, 0);
  assert.equal(relaxed.stats.similarityPercent, 100);
});

test('respects ignoreSoftHyphen at paragraph, table, and word-diff levels without inserting spaces', () => {
  const oldDocs: DocBlock[] = [
    { id: 0, kind: 'paragraph', text: 'Ketentuan per\u00ADjanjian ini berlaku penuh.' },
    { id: 1, kind: 'paragraph', text: 'Dokumen ke\u00AD\nsepakatan versi lama.' },
    {
      id: 2,
      kind: 'table',
      text: 'per\u00ADjanjian | aktif',
      tableRows: [['per\u00ADjanjian', 'aktif']],
    },
  ];
  const newDocs: DocBlock[] = [
    { id: 0, kind: 'paragraph', text: 'Ketentuan perjanjian ini berlaku penuh.' },
    { id: 1, kind: 'paragraph', text: 'Dokumen kesepakatan versi baru.' },
    {
      id: 2,
      kind: 'table',
      text: 'perjanjian | aktif',
      tableRows: [['perjanjian', 'aktif']],
    },
  ];

  const strict = computeDocumentDiff(oldDocs, newDocs, {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });
  assert.equal(strict.stats.totalChanges, 3);

  const ignored = computeDocumentDiff(oldDocs, newDocs, {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: true,
  });
  assert.equal(ignored.stats.equalCount, 2);
  assert.equal(ignored.stats.modifiedCount, 1);
  assert.equal(ignored.stats.totalChanges, 1);

  // Equal paragraph & table rows must render clean joined words (no stray U+00AD or spaces)
  assert.equal(ignored.rows[0].type, 'equal');
  assert.equal(ignored.rows[0].oldBlock?.text, 'Ketentuan perjanjian ini berlaku penuh.');
  assert.equal(ignored.rows[0].oldBlock?.text.includes('\u00AD'), false);
  assert.equal(ignored.rows[2].type, 'equal');
  assert.deepEqual(ignored.rows[2].oldBlock?.tableRows, [['perjanjian', 'aktif']]);

  // Modified row with soft-hyphen + newline must rejoin into "kesepakatan" (not "ke sepakatan")
  const modRow = ignored.rows.find((r) => r.type === 'modify');
  assert.ok(modRow);
  assert.equal(modRow.oldBlock?.text, 'Dokumen kesepakatan versi lama.');
  assert.ok(modRow.oldSpans?.some((s) => s.type === 'equal' && s.text.includes('kesepakatan')));
  assert.ok(modRow.oldSpans?.some((s) => s.type === 'delete' && s.text === 'lama'));
  assert.ok(modRow.newSpans?.some((s) => s.type === 'insert' && s.text === 'baru'));

  // Original input blocks must remain unmutated so unchecking restores strict detection
  assert.equal(oldDocs[0].text, 'Ketentuan per\u00ADjanjian ini berlaku penuh.');
});

test('computeWordDiff highlights exact inserted and deleted words and coalesces multi-word phrases', () => {
  const { unifiedSpans, oldSpans, newSpans } = computeWordDiff(
    'Pembayaran dilakukan dalam 14 hari kalender.',
    'Pembayaran dilakukan dalam 30 hari kerja.',
    { ignoreWhitespace: false, ignoreCase: false, ignoreSoftHyphen: false },
  );

  assert.ok(unifiedSpans.some((s) => s.type === 'delete' && s.text === '14'));
  assert.ok(unifiedSpans.some((s) => s.type === 'insert' && s.text === '30'));
  assert.ok(unifiedSpans.some((s) => s.type === 'delete' && s.text === 'kalender'));
  assert.ok(unifiedSpans.some((s) => s.type === 'insert' && s.text === 'kerja'));

  // Multi-word edits should coalesce into continuous phrases rather than fragmented word chips
  const phrase = computeWordDiff(
    'Dukungan melalui surat elektronik pada jam kerja operasional.',
    'Dukungan melalui telepon siaga dan kanal koordinasi langsung.',
    { ignoreWhitespace: false, ignoreCase: false, ignoreSoftHyphen: false },
  );
  assert.ok(
    phrase.oldSpans.some(
      (s) => s.type === 'delete' && s.text.includes('surat elektronik pada jam kerja operasional'),
    ),
  );
  assert.ok(
    phrase.newSpans.some(
      (s) => s.type === 'insert' && s.text.includes('telepon siaga dan kanal koordinasi langsung'),
    ),
  );
  assert.ok(oldSpans.length > 0 && newSpans.length > 0);
});

test('handles large-scale 2,500-paragraph documents in under 250ms', () => {
  const oldTexts: string[] = [];
  const newTexts: string[] = [];

  for (let i = 0; i < 2500; i++) {
    const base = `Paragraf operasional nomor ${i} membahas kepatuhan infrastruktur dan pencatatan log audit harian.`;
    oldTexts.push(base);
    if (i % 100 === 15) {
      newTexts.push(
        `Paragraf operasional nomor ${i} membahas kepatuhan infrastruktur terenkripsi dan pencatatan log audit otomatis.`,
      );
    } else if (i % 100 === 50) {
      // deleted in new
      continue;
    } else if (i % 100 === 80) {
      newTexts.push(base);
      newTexts.push(`Paragraf tambahan baru setelah item ${i} untuk verifikasi regulasi 2026.`);
    } else {
      newTexts.push(base);
    }
  }

  const start = performance.now();
  const res = computeDocumentDiff(makeBlocks(oldTexts), makeBlocks(newTexts));
  const elapsed = performance.now() - start;

  assert.equal(res.stats.modifiedCount, 25);
  assert.equal(res.stats.removedCount, 25);
  assert.equal(res.stats.addedCount, 25);
  assert.ok(elapsed < 250, `Expected < 250ms for 2,500 paragraphs, got ${elapsed.toFixed(1)}ms`);
});

test('text mode ignores style-only diffs and standalone images, while full mode detects both', () => {
  const oldBlocks: DocBlock[] = [
    {
      id: 0,
      kind: 'paragraph',
      text: 'Klausul musyawarah berlaku 30 hari kalender.',
      style: { fontSizePt: 11, color: '#0F172A' },
    },
    {
      id: 1,
      kind: 'image',
      text: '[Gambar: Topologi Cloud]',
      image: {
        fileName: 'topologi.svg',
        mimeType: 'image/svg+xml',
        byteLength: 1024,
        hash: 'aaaa1111',
        altText: 'Topologi Cloud',
      },
    },
  ];

  const newBlocks: DocBlock[] = [
    {
      id: 0,
      kind: 'paragraph',
      text: 'Klausul musyawarah berlaku 30 hari kalender.',
      style: { bold: true, fontSizePt: 12, color: '#B91C1C' },
    },
    {
      id: 1,
      kind: 'image',
      text: '[Gambar: Topologi Cloud]',
      image: {
        fileName: 'topologi.svg',
        mimeType: 'image/svg+xml',
        byteLength: 1536,
        hash: 'bbbb2222',
        altText: 'Topologi Cloud',
      },
    },
  ];

  const textRes = computeDocumentDiff(oldBlocks, newBlocks, {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });
  assert.equal(textRes.rows.length, 1);
  assert.equal(textRes.stats.totalChanges, 0);
  assert.equal(textRes.stats.styleOnlyCount, 0);
  assert.equal(textRes.stats.imageChangeCount, 0);

  const fullRes = computeDocumentDiff(oldBlocks, newBlocks, {
    mode: 'full',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });
  assert.equal(fullRes.rows.length, 2);
  assert.equal(fullRes.stats.totalChanges, 2);
  assert.equal(fullRes.stats.styleOnlyCount, 1);
  assert.equal(fullRes.stats.imageChangeCount, 1);
  assert.equal(fullRes.rows[0].isStyleOnlyChange, true);
  assert.ok(fullRes.rows[0].styleChanges?.some((n) => n.includes('Tebal ditambahkan')));
  assert.ok(fullRes.rows[0].styleChanges?.some((n) => n.includes('#B91C1C')));
  assert.equal(fullRes.rows[1].type, 'modify');
  assert.ok(fullRes.rows[1].styleChanges?.some((n) => n.includes('Gambar diperbarui')));
});
