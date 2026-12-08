import { test } from 'vitest';
import assert from 'node:assert/strict';
import { computeDocumentDiff, fnv1aHash } from './diffAlgorithm';
import {
  computeBlockTextSimilarity,
  findHistogramAnchors,
  findMyersMiddleSnake,
  refineRawOps,
  type RawOp,
} from './diffAlignment';
import type { DiffResult, DocBlock } from '../types/diff';

function makeBlocks(texts: string[]): DocBlock[] {
  return texts.map((text, id) => ({ id, kind: 'paragraph', text }));
}

/**
 * Verifies fundamental structural invariants on every diff result:
 * 1. Every old block 1..oldCount appears exactly once in strictly increasing oldNumber order.
 * 2. Every new block 1..newCount appears exactly once in strictly increasing newNumber order.
 * 3. Row counts and changeRowIndices match stats accurately.
 */
function assertValidDiffInvariants(
  result: DiffResult,
  oldCount: number,
  newCount: number,
): void {
  const seenOld: number[] = [];
  const seenNew: number[] = [];

  for (const row of result.rows) {
    if (row.oldNumber !== undefined) {
      if (seenOld.length > 0) {
        assert.ok(
          row.oldNumber > seenOld[seenOld.length - 1],
          `oldNumber must be strictly increasing, saw ${row.oldNumber} after ${seenOld[seenOld.length - 1]}`,
        );
      }
      seenOld.push(row.oldNumber);
    }
    if (row.newNumber !== undefined) {
      if (seenNew.length > 0) {
        assert.ok(
          row.newNumber > seenNew[seenNew.length - 1],
          `newNumber must be strictly increasing, saw ${row.newNumber} after ${seenNew[seenNew.length - 1]}`,
        );
      }
      seenNew.push(row.newNumber);
    }
  }

  assert.equal(seenOld.length, oldCount, 'All old blocks must be accounted for exactly once');
  assert.equal(seenNew.length, newCount, 'All new blocks must be accounted for exactly once');
  if (oldCount > 0) {
    assert.equal(seenOld[0], 1);
    assert.equal(seenOld[seenOld.length - 1], oldCount);
  }
  if (newCount > 0) {
    assert.equal(seenNew[0], 1);
    assert.equal(seenNew[seenNew.length - 1], newCount);
  }
  assert.equal(result.changeRowIndices.length, result.stats.totalChanges);
}

test('tracks a modified line shifted by a deletion above it as modify rather than insert + delete', () => {
  const oldBlocks = makeBlocks([
    'Pembukaan perayaan malam Paskah di gereja.',
    'Baris pengantar lama yang dihapus pada revisi terbaru.',
    'Rubrik tambahan lama yang juga dihilangkan.',
    'I.  Semoga cahaya Kristus, yang telah bangkit mulia, menghalau kegelapan hati dan budi.',
    'U.  Syukur kepada Allah.',
  ]);
  const newBlocks = makeBlocks([
    'Pembukaan perayaan malam Paskah di gereja.',
    'I.  Semoga cahaya Kristus, yang telah bangkit dengan mulia, menghalau kegelapan hati dan budi.',
    'Catatan pastoral singkat ditambahkan sesudahnya.',
    'U.  Syukur kepada Allah.',
  ]);

  const result = computeDocumentDiff(oldBlocks, newBlocks);
  assertValidDiffInvariants(result, oldBlocks.length, newBlocks.length);

  const cahayaRows = result.rows.filter(
    (r) =>
      r.oldBlock?.text.includes('Semoga cahaya Kristus') ||
      r.newBlock?.text.includes('Semoga cahaya Kristus'),
  );
  assert.equal(cahayaRows.length, 1, 'Shifted modified sentence must stay paired in a single row');
  assert.equal(cahayaRows[0].type, 'modify');
  assert.equal(cahayaRows[0].oldNumber, 4);
  assert.equal(cahayaRows[0].newNumber, 2);
  assert.ok(cahayaRows[0].newSpans?.some((s) => s.type === 'insert' && s.text.includes('dengan')));
});

test('tracks multiple shifted modified lines when new intro paragraphs are inserted above them', () => {
  const oldBlocks = makeBlocks([
    'Judul Bagian Pertama',
    'Pasal 1 mengatur kewajiban penyedia layanan selama dua belas bulan.',
    'Pasal 2 mengatur pembayaran termin pertama sebesar dua puluh persen.',
    'Penutup Dokumen',
  ]);
  const newBlocks = makeBlocks([
    'Judul Bagian Pertama',
    'Catatan pengantar baru yang disisipkan sebelum Pasal 1.',
    'Lampiran ringkasan eksekutif tambahan untuk versi revisi.',
    'Pasal 1 mengatur kewajiban penyedia layanan selama dua puluh empat bulan.',
    'Pasal 2 mengatur pembayaran termin pertama sebesar tiga puluh persen.',
    'Penutup Dokumen',
  ]);

  const result = computeDocumentDiff(oldBlocks, newBlocks);
  assertValidDiffInvariants(result, oldBlocks.length, newBlocks.length);

  assert.equal(result.stats.equalCount, 2);
  assert.equal(result.stats.addedCount, 2);
  assert.equal(result.stats.modifiedCount, 2);
  assert.equal(result.stats.removedCount, 0);

  const modRows = result.rows.filter((r) => r.type === 'modify');
  assert.equal(modRows.length, 2);
  assert.ok(modRows[0].oldBlock?.text.startsWith('Pasal 1'));
  assert.ok(modRows[0].newBlock?.text.startsWith('Pasal 1'));
  assert.ok(modRows[1].oldBlock?.text.startsWith('Pasal 2'));
  assert.ok(modRows[1].newBlock?.text.startsWith('Pasal 2'));
});

test('re-anchors an identical long paragraph falsely split across a short boilerplate equal line', () => {
  const longSentence =
    'I.  Semoga cahaya Kristus, yang telah bangkit mulia, menghalau kegelapan hati dan budi.';
  const oldBlocks = makeBlocks([
    'Ritus Cahaya',
    'U. Amin.',
    longSentence,
    'Perarakan lilin Paskah.',
  ]);
  const newBlocks = makeBlocks([
    'Ritus Cahaya',
    longSentence,
    'U. Amin.',
    'Perarakan lilin Paskah.',
  ]);

  const result = computeDocumentDiff(oldBlocks, newBlocks);
  assertValidDiffInvariants(result, oldBlocks.length, newBlocks.length);

  const longRows = result.rows.filter(
    (r) => r.oldBlock?.text === longSentence || r.newBlock?.text === longSentence,
  );
  assert.equal(longRows.length, 1, 'Long identical sentence must not split into insert + delete');
  assert.equal(longRows[0].type, 'equal');
  assert.equal(longRows[0].oldNumber, 3);
  assert.equal(longRows[0].newNumber, 2);
});

test('re-anchors a near-identical edited long paragraph across a short boilerplate equal line', () => {
  const oldLong =
    'I.  Semoga cahaya Kristus, yang telah bangkit mulia, menghalau kegelapan hati dan budi.';
  const newLong =
    'I.  Semoga cahaya Kristus, yang telah bangkit mulia, menghalau segala kegelapan hati dan budi.';
  const oldBlocks = makeBlocks([
    'Ritus Cahaya',
    'U. Amin.',
    oldLong,
    'Perarakan lilin Paskah.',
  ]);
  const newBlocks = makeBlocks([
    'Ritus Cahaya',
    newLong,
    'U. Amin.',
    'Perarakan lilin Paskah.',
  ]);

  const result = computeDocumentDiff(oldBlocks, newBlocks);
  assertValidDiffInvariants(result, oldBlocks.length, newBlocks.length);

  const longRows = result.rows.filter(
    (r) =>
      r.oldBlock?.text.includes('Semoga cahaya Kristus') ||
      r.newBlock?.text.includes('Semoga cahaya Kristus'),
  );
  assert.equal(longRows.length, 1, 'Edited long sentence must be paired as modify, not split');
  assert.equal(longRows[0].type, 'modify');
  assert.ok(longRows[0].newSpans?.some((s) => s.type === 'insert' && s.text.includes('segala')));
});

test('refineRawOps preserves exact monotonicity when bridging across multi-line short islands', () => {
  const longLine =
    'I.  Semoga cahaya Kristus, yang telah bangkit mulia, menghalau kegelapan hati dan budi.';
  const oldKeys = ['A', 'U. Amin.', 'Hening.', longLine, 'Z'];
  const newKeys = ['A', longLine, 'U. Amin.', 'Hening.', 'Z'];

  // Simulate Myers picking the 2-line short island ("U. Amin.", "Hening.") as equal
  const rawOps: RawOp[] = [
    { type: 'equal', oldIdx: 0, newIdx: 0 },
    { type: 'insert', oldIdx: -1, newIdx: 1 },
    { type: 'equal', oldIdx: 1, newIdx: 2 },
    { type: 'equal', oldIdx: 2, newIdx: 3 },
    { type: 'delete', oldIdx: 3, newIdx: -1 },
    { type: 'equal', oldIdx: 4, newIdx: 4 },
  ];

  const refined = refineRawOps(rawOps, oldKeys, newKeys, 4);
  const matchedLong = refined.find((op) => op.type === 'equal' && op.oldIdx === 3 && op.newIdx === 1);
  assert.ok(matchedLong, 'Expected long sentence to be promoted to equal over 2 short lines');

  const oldSeen = refined.filter((op) => op.oldIdx >= 0).map((op) => op.oldIdx);
  const newSeen = refined.filter((op) => op.newIdx >= 0).map((op) => op.newIdx);
  assert.deepEqual(oldSeen, [0, 1, 2, 3, 4]);
  assert.deepEqual(newSeen, [0, 1, 2, 3, 4]);
});

test('handles 5,500-paragraph repeated liturgical documents with shifted lines accurately and quickly', () => {
  const targetLine =
    'I.  Semoga cahaya Kristus, yang telah bangkit mulia, menghalau kegelapan hati dan budi.';

  // Build two large documents with heavy repetition (each section repeated multiple times so
  // strict frequency-1 Patience anchors are absent inside repeated sections, exercising
  // Histogram anchors and linear-space Myers middle-snake).
  const sectionTemplate: string[] = [];
  for (let k = 0; k < 250; k++) {
    if (k % 10 === 0) {
      sectionTemplate.push('U. Amin.');
    } else if (k % 10 === 1) {
      sectionTemplate.push('I. Tuhan bersamamu.');
    } else if (k % 10 === 2) {
      sectionTemplate.push('U. Dan bersama rohmu.');
    } else {
      sectionTemplate.push(
        `Doa liturgi bagian ${k} memohon rahmat kedamaian dan terang bagi seluruh umat beriman.`,
      );
    }
  }

  const oldTexts: string[] = [];
  const newTexts: string[] = [];

  for (let rep = 0; rep < 22; rep++) {
    for (let k = 0; k < sectionTemplate.length; k++) {
      // Around line ~5080 (rep === 20, k === 80): simulate 2 deleted lines right before targetLine
      if (rep === 20 && k === 79) {
        oldTexts.push('Rubrik lama baris satu yang dihapus sebelum pemberkatan cahaya.');
        oldTexts.push('Rubrik lama baris dua yang dihapus sebelum pemberkatan cahaya.');
        oldTexts.push(targetLine);
        newTexts.push(targetLine);
        continue;
      }
      // Around line ~5120: simulate a shifted modified line
      if (rep === 20 && k === 120) {
        oldTexts.push('Catatan lama yang dihapus tepat sebelum doa penutup.');
        oldTexts.push('I. Marilah kita berdoa bersama demi keselamatan dunia dan gereja.');
        newTexts.push('I. Marilah kita berdoa bersama demi keselamatan seluruh dunia dan gereja.');
        continue;
      }
      oldTexts.push(sectionTemplate[k]);
      newTexts.push(sectionTemplate[k]);
    }
  }

  const oldBlocks = makeBlocks(oldTexts);
  const newBlocks = makeBlocks(newTexts);

  const start = performance.now();
  const result = computeDocumentDiff(oldBlocks, newBlocks);
  const elapsed = performance.now() - start;

  assertValidDiffInvariants(result, oldBlocks.length, newBlocks.length);

  // Target identical shifted line around ~5080 must be matched as equal (zero false delete/insert!)
  const targetRows = result.rows.filter(
    (r) => r.oldBlock?.text === targetLine || r.newBlock?.text === targetLine,
  );
  assert.equal(targetRows.length, 1, 'Shifted identical line at ~5080 must not split');
  assert.equal(targetRows[0].type, 'equal');

  // Shifted modified prayer must be matched as modify
  const prayerRows = result.rows.filter(
    (r) =>
      r.oldBlock?.text.includes('Marilah kita berdoa bersama') ||
      r.newBlock?.text.includes('Marilah kita berdoa bersama'),
  );
  assert.equal(prayerRows.length, 1);
  assert.equal(prayerRows[0].type, 'modify');

  // Only the 3 genuinely deleted lines + 1 modified prayer should be changes
  assert.equal(result.stats.removedCount, 3);
  assert.equal(result.stats.addedCount, 0);
  assert.equal(result.stats.modifiedCount, 1);
  assert.ok(elapsed < 600, `Expected < 600ms on 5,500 repeated paragraphs, got ${elapsed.toFixed(1)}ms`);
});

test('findMyersMiddleSnake returns valid in-bounds snakes for odd and even deltas', () => {
  const cases: Array<{ a: string[]; b: string[] }> = [
    {
      a: ['X', 'A', 'B', 'C', 'Y'],
      b: ['P', 'A', 'B', 'C', 'Q', 'R'], // odd delta (-1)
    },
    {
      a: ['X', 'M', 'N', 'Y'],
      b: ['P', 'M', 'N', 'Q'], // even delta (0)
    },
    {
      a: ['D1', 'D2', 'KEEP1', 'KEEP2', 'D3', 'D4'],
      b: ['I1', 'KEEP1', 'KEEP2', 'I2'], // even delta (+2)
    },
  ];

  for (const { a, b } of cases) {
    const ha = new Uint32Array(a.map(fnv1aHash));
    const hb = new Uint32Array(b.map(fnv1aHash));
    const snake = findMyersMiddleSnake(a, b, ha, hb, 0, a.length, 0, b.length, 64);
    assert.ok(snake !== null, 'Expected a middle snake');
    assert.ok(snake.x >= 0 && snake.x <= snake.u && snake.u <= a.length);
    assert.ok(snake.y >= 0 && snake.y <= snake.v && snake.v <= b.length);
    for (let t = 0; t < snake.u - snake.x; t++) {
      assert.equal(a[snake.x + t], b[snake.y + t]);
    }
  }
});

test('findHistogramAnchors recovers monotonic anchors when every line is duplicated', () => {
  const repeatedA = ['U. Amin.', 'Baris penting satu yang panjang.', 'U. Amin.', 'Baris penting satu yang panjang.'];
  const repeatedB = ['Pengantar baru.', 'U. Amin.', 'Baris penting satu yang panjang.', 'U. Amin.', 'Baris penting satu yang panjang.'];
  const ha = new Uint32Array(repeatedA.map(fnv1aHash));
  const hb = new Uint32Array(repeatedB.map(fnv1aHash));

  const anchors = findHistogramAnchors(
    repeatedA,
    repeatedB,
    ha,
    hb,
    0,
    repeatedA.length,
    0,
    repeatedB.length,
  );
  assert.ok(anchors.length >= 2, 'Should recover repeated distinctive anchors');
  for (let i = 0; i < anchors.length; i++) {
    const [ai, bi] = anchors[i];
    assert.equal(repeatedA[ai], repeatedB[bi]);
    if (i > 0) {
      assert.ok(ai > anchors[i - 1][0] && bi > anchors[i - 1][1]);
    }
  }
});

test('keeps modified table rows aligned when new rows are inserted above them', () => {
  const oldTable: DocBlock = {
    id: 0,
    kind: 'table',
    text: 'Layanan | Biaya | Status\nCloud Server | Rp 5.000.000 | Aktif\nBackup Harian | Rp 1.200.000 | Aktif\nSupport 24/7 | Rp 2.000.000 | Aktif',
    tableRows: [
      ['Layanan', 'Biaya', 'Status'],
      ['Cloud Server', 'Rp 5.000.000', 'Aktif'],
      ['Backup Harian', 'Rp 1.200.000', 'Aktif'],
      ['Support 24/7', 'Rp 2.000.000', 'Aktif'],
    ],
  };

  const newTable: DocBlock = {
    id: 0,
    kind: 'table',
    text: 'Layanan | Biaya | Status\nAudit Keamanan | Rp 3.500.000 | Baru\nCloud Server | Rp 5.750.000 | Aktif\nBackup Harian | Rp 1.200.000 | Aktif\nSupport 24/7 | Rp 2.000.000 | Aktif',
    tableRows: [
      ['Layanan', 'Biaya', 'Status'],
      ['Audit Keamanan', 'Rp 3.500.000', 'Baru'],
      ['Cloud Server', 'Rp 5.750.000', 'Aktif'],
      ['Backup Harian', 'Rp 1.200.000', 'Aktif'],
      ['Support 24/7', 'Rp 2.000.000', 'Aktif'],
    ],
  };

  const result = computeDocumentDiff([oldTable], [newTable]);
  assertValidDiffInvariants(result, 1, 1);

  const td = result.rows[0].tableDiff;
  assert.ok(td);
  assert.equal(td.stats.addedRows, 1);
  assert.equal(td.stats.removedRows, 0);
  assert.equal(td.stats.modifiedRows, 1);

  const insertedRow = td.rows.find((r) => r.type === 'insert');
  assert.equal(insertedRow?.cells[0].newText, 'Audit Keamanan');

  const modifiedRow = td.rows.find((r) => r.type === 'modify');
  assert.equal(modifiedRow?.cells[0].oldText, 'Cloud Server');
  assert.equal(modifiedRow?.cells[0].newText, 'Cloud Server');
  assert.equal(modifiedRow?.cells[1].type, 'modify');
});

test('computeBlockTextSimilarity handles word edits, repeated words, and short headings', () => {
  assert.equal(
    computeBlockTextSimilarity('Pasal 10 Ketentuan Umum', 'Pasal 10 Ketentuan Umum'),
    1,
  );
  assert.ok(
    computeBlockTextSimilarity(
      'I. Semoga cahaya Kristus yang telah bangkit mulia',
      'I. Semoga cahaya Kristus yang telah bangkit dengan mulia',
    ) > 0.85,
  );
  assert.ok(
    computeBlockTextSimilarity('Bab IV', 'Bab IV.') > 0.8,
  );
  assert.ok(
    computeBlockTextSimilarity(
      'Ketentuan pembayaran layanan bulanan.',
      'Daftar lampiran gambar arsitektur jaringan.',
    ) < 0.2,
  );
});
