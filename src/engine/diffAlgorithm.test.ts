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

test('full mode detects inline partial-word style changes, named style changes, strike/highlight, and table cell style changes without false positives on split runs', async () => {
  const { extractBlocksFromDocumentXml, parseStylesFontContext } = await import('./docxParser');

  const stylesXml = `
    <w:styles>
      <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
      <w:style w:type="paragraph" w:styleId="Heading1">
        <w:name w:val="Heading 1"/>
        <w:rPr><w:b/><w:sz w:val="32"/></w:rPr>
      </w:style>
    </w:styles>
  `;
  const ctx = parseStylesFontContext(stylesXml);

  const xmlA = `
    <w:document><w:body>
      <w:p><w:r><w:t>Perjanjian ini berlaku efektif untuk seluruh pihak terkait.</w:t></w:r></w:p>
      <w:p><w:r><w:t>Ringkasan Eksekutif</w:t></w:r></w:p>
      <w:p><w:r><w:t>Catatan revisi lama.</w:t></w:r></w:p>
      <w:p><w:r><w:t>Kalimat identik </w:t></w:r><w:r><w:t>yang terpecah run.</w:t></w:r></w:p>
      <w:tbl><w:tr>
        <w:tc><w:p><w:r><w:t>Komponen</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Rp 10.000.000</w:t></w:r></w:p></w:tc>
      </w:tr></w:tbl>
    </w:body></w:document>
  `;

  const xmlB = `
    <w:document><w:body>
      <w:p>
        <w:r><w:t>Perjanjian ini berlaku efektif untuk </w:t></w:r>
        <w:r><w:rPr><w:b/><w:color w:val="DC2626"/><w:highlight w:val="yellow"/></w:rPr><w:t>seluruh</w:t></w:r>
        <w:r><w:t> pihak terkait.</w:t></w:r>
      </w:p>
      <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Ringkasan Eksekutif</w:t></w:r></w:p>
      <w:p><w:r><w:rPr><w:strike/><w:highlight w:val="cyan"/></w:rPr><w:t>Catatan revisi lama.</w:t></w:r></w:p>
      <w:p><w:r><w:t>Kalimat identik yang terpecah run.</w:t></w:r></w:p>
      <w:tbl><w:tr>
        <w:tc><w:p><w:r><w:rPr><w:b/><w:color w:val="1D4ED8"/></w:rPr><w:t>Komponen</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Rp 10.000.000</w:t></w:r></w:p></w:tc>
      </w:tr></w:tbl>
    </w:body></w:document>
  `;

  const blocksA = extractBlocksFromDocumentXml(xmlA, new Map(), undefined, ctx);
  const blocksB = extractBlocksFromDocumentXml(xmlB, new Map(), undefined, ctx);

  const res = computeDocumentDiff(blocksA, blocksB, {
    mode: 'full',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  assert.equal(res.stats.equalCount, 1, 'Split identical-style runs must remain equal');
  assert.equal(res.stats.styleOnlyCount, 4, 'All 4 style-only blocks must be detected');
  assert.equal(res.stats.totalChanges, 4);

  // 1. Inline single-word style change
  assert.equal(res.rows[0].type, 'modify');
  assert.equal(res.rows[0].isStyleOnlyChange, true);
  assert.ok(res.rows[0].styleChanges?.some((n) => n.includes('Tebal pada sebagian teks')));
  assert.ok(res.rows[0].styleChanges?.some((n) => n.includes('Warna pada sebagian teks')));
  assert.ok(res.rows[0].styleChanges?.some((n) => n.includes('Sorotan pada sebagian teks')));

  // 2. Named Word style change (Normal -> Heading 1)
  assert.equal(res.rows[1].type, 'modify');
  assert.equal(res.rows[1].isStyleOnlyChange, true);
  assert.ok(res.rows[1].styleChanges?.some((n) => n.includes('Gaya paragraf Normal → Heading 1')));

  // 3. Paragraph-level strike + highlight change
  assert.equal(res.rows[2].type, 'modify');
  assert.equal(res.rows[2].isStyleOnlyChange, true);
  assert.ok(res.rows[2].styleChanges?.some((n) => n.includes('Coret ditambahkan')));
  assert.ok(res.rows[2].styleChanges?.some((n) => n.includes('Sorotan Tanpa sorotan → Sian')));

  // 4. Split identical runs must produce zero false positives
  assert.equal(res.rows[3].type, 'equal');

  // 5. Table cell style-only change
  assert.equal(res.rows[4].type, 'modify');
  assert.equal(res.rows[4].isStyleOnlyChange, true);
  assert.ok(res.rows[4].styleChanges?.some((n) => n.includes('Format 1 sel tabel berubah')));
});

test('detects leading tab additions/removals and distinguishes tabs from spaces with exact spans', () => {
  const oldBlocks: DocBlock[] = [
    { id: 0, kind: 'paragraph', text: 'Paragraf tanpa tab.' },
    { id: 1, kind: 'paragraph', text: '\tParagraf dengan tab.' },
    { id: 2, kind: 'paragraph', text: '\t\tParagraf dua tab.' },
    { id: 3, kind: 'paragraph', text: 'Nama:\tBudi Santoso' },
  ];
  const newBlocks: DocBlock[] = [
    { id: 0, kind: 'paragraph', text: '\tParagraf tanpa tab.' },
    { id: 1, kind: 'paragraph', text: '    Paragraf dengan tab.' },
    { id: 2, kind: 'paragraph', text: '\tParagraf dua tab.' },
    { id: 3, kind: 'paragraph', text: 'Nama: Budi Santoso' },
  ];

  const strict = computeDocumentDiff(oldBlocks, newBlocks, {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  assert.equal(strict.stats.totalChanges, 4);
  assert.equal(strict.stats.modifiedCount, 4);

  // 1. Leading tab added
  assert.deepEqual(strict.rows[0].newSpans, [
    { type: 'insert', text: '\t' },
    { type: 'equal', text: 'Paragraf tanpa tab.' },
  ]);

  // 2. Leading tab replaced by 4 spaces
  assert.deepEqual(strict.rows[1].oldSpans, [
    { type: 'delete', text: '\t' },
    { type: 'equal', text: 'Paragraf dengan tab.' },
  ]);
  assert.deepEqual(strict.rows[1].newSpans, [
    { type: 'insert', text: '    ' },
    { type: 'equal', text: 'Paragraf dengan tab.' },
  ]);

  // 3. Double leading tab reduced to single tab — keeps 1 equal tab and marks 1 deleted tab
  assert.equal(strict.rows[2].oldSpans?.some((s) => s.type === 'equal' && s.text.includes('\t')), true);
  assert.equal(strict.rows[2].oldSpans?.some((s) => s.type === 'delete' && s.text === '\t'), true);

  // 4. Mid-paragraph tab replaced by single space
  assert.deepEqual(strict.rows[3].oldSpans, [
    { type: 'equal', text: 'Nama:' },
    { type: 'delete', text: '\t' },
    { type: 'equal', text: 'Budi Santoso' },
  ]);
  assert.deepEqual(strict.rows[3].newSpans, [
    { type: 'equal', text: 'Nama:' },
    { type: 'insert', text: ' ' },
    { type: 'equal', text: 'Budi Santoso' },
  ]);

  // When ignoreWhitespace is enabled, all 4 tab/space-only diffs are treated as equal
  const ignored = computeDocumentDiff(oldBlocks, newBlocks, {
    mode: 'text',
    ignoreWhitespace: true,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });
  assert.equal(ignored.stats.totalChanges, 0);
  assert.equal(ignored.stats.equalCount, 4);
});

test('computes row-, cell-, word-, whitespace-, and style-level diffs inside tables', () => {
  const oldTable: DocBlock = {
    id: 0,
    kind: 'table',
    text: 'Item | Harga | Status\nHosting | Rp 1.000.000 | Aktif\nDomain | \tRp 200.000 | Aktif\nLama | Rp 50.000 | Nonaktif',
    tableRows: [
      ['Item', 'Harga', 'Status'],
      ['Hosting', 'Rp 1.000.000', 'Aktif'],
      ['Domain', '\tRp 200.000', 'Aktif'],
      ['Lama', 'Rp 50.000', 'Nonaktif'],
    ],
    tableCellStyles: [
      [{ bold: true }, { bold: true }, { bold: true }],
      [{}, {}, { color: '#0F172A' }],
      [{}, {}, {}],
      [{}, {}, {}],
    ],
  };

  const newTable: DocBlock = {
    id: 0,
    kind: 'table',
    text: 'Item | Harga | Status\nHosting | Rp 1.500.000 | Aktif\nDomain |     Rp 200.000 | Aktif\nSSL | Rp 300.000 | Baru',
    tableRows: [
      ['Item', 'Harga', 'Status'],
      ['Hosting', 'Rp 1.500.000', 'Aktif'],
      ['Domain', '    Rp 200.000', 'Aktif'],
      ['SSL', 'Rp 300.000', 'Baru'],
    ],
    tableCellStyles: [
      [{ bold: true }, { bold: true }, { bold: true }],
      [{}, {}, { bold: true, color: '#B91C1C' }],
      [{}, {}, {}],
      [{}, {}, {}],
    ],
  };

  const result = computeDocumentDiff([oldTable], [newTable], {
    mode: 'full',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });

  assert.equal(result.rows.length, 1);
  assert.equal(result.rows[0].type, 'modify');
  const td = result.rows[0].tableDiff;
  assert.ok(td, 'Expected structured tableDiff on modified table row');
  assert.equal(td.columnCount, 3);

  // Header row unchanged
  assert.equal(td.rows[0].type, 'equal');

  // Row 1 ("Hosting"): col 1 text modified (word diff), col 2 style-only changed (Tebal, Warna)
  assert.equal(td.rows[1].type, 'modify');
  assert.equal(td.rows[1].cells[0].type, 'equal');
  assert.equal(td.rows[1].cells[1].type, 'modify');
  assert.ok(
    td.rows[1].cells[1].oldSpans?.some((s) => s.type === 'delete' && s.text === '000'),
  );
  assert.ok(
    td.rows[1].cells[1].newSpans?.some((s) => s.type === 'insert' && s.text === '500'),
  );
  assert.equal(td.rows[1].cells[2].type, 'style-only');
  assert.deepEqual(td.rows[1].cells[2].styleChanges, ['Tebal', 'Warna']);

  // Row 2 ("Domain"): col 1 leading tab replaced by 4 spaces
  assert.equal(td.rows[2].type, 'modify');
  assert.equal(td.rows[2].cells[1].type, 'modify');
  assert.equal(td.rows[2].cells[1].hasWhitespaceDiff, true);
  assert.ok(td.rows[2].cells[1].oldSpans?.some((s) => s.type === 'delete' && s.text === '\t'));
  assert.ok(td.rows[2].cells[1].newSpans?.some((s) => s.type === 'insert' && s.text === '    '));

  assert.ok(td.stats.modifiedCells >= 2);
  assert.equal(td.stats.styleChangedCells, 1);
});

test('marks added and deleted table rows cleanly and supports style-only table diffs', () => {
  const oldTable: DocBlock = {
    id: 0,
    kind: 'table',
    text: 'A | B\n1 | 2\n3 | 4',
    tableRows: [
      ['A', 'B'],
      ['1', '2'],
      ['3', '4'],
    ],
    tableCellStyles: [
      [{}, {}],
      [{}, { bold: false }],
      [{}, {}],
    ],
  };

  const newRowsTable: DocBlock = {
    id: 0,
    kind: 'table',
    text: 'A | B\n1 | 2\nBaru | X\n3 | 4',
    tableRows: [
      ['A', 'B'],
      ['1', '2'],
      ['Baru', 'X'],
      ['3', '4'],
    ],
  };

  const insRes = computeDocumentDiff([oldTable], [newRowsTable], {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });
  const insTd = insRes.rows[0].tableDiff;
  assert.ok(insTd);
  assert.equal(insTd.stats.addedRows, 1);
  assert.equal(insTd.rows[2].type, 'insert');
  assert.equal(insTd.rows[2].cells[0].newText, 'Baru');

  const styleOnlyTable: DocBlock = {
    ...oldTable,
    tableCellStyles: [
      [{}, {}],
      [{}, { bold: true, color: '#1D4ED8' }],
      [{}, {}],
    ],
  };
  const styleRes = computeDocumentDiff([oldTable], [styleOnlyTable], {
    mode: 'full',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  });
  assert.equal(styleRes.rows[0].type, 'modify');
  assert.equal(styleRes.rows[0].isStyleOnlyChange, true);
  assert.equal(styleRes.rows[0].tableDiff?.rows[1].cells[1].type, 'style-only');
  assert.deepEqual(styleRes.rows[0].tableDiff?.rows[1].cells[1].styleChanges, ['Tebal', 'Warna']);
});


