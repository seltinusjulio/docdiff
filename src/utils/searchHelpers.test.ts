import { test } from 'vitest';
import assert from 'node:assert/strict';
import { findSearchMatches, stepSearchMatchIndex } from './searchHelpers';
import type { DiffRow } from '../types/diff';

const SAMPLE_ROWS: DiffRow[] = [
  {
    id: 0,
    type: 'equal',
    oldBlock: { id: 0, kind: 'heading1', text: 'Perjanjian Layanan Cloud' },
    newBlock: { id: 0, kind: 'heading1', text: 'Perjanjian Layanan Cloud' },
    oldNumber: 1,
    newNumber: 1,
    changeIndex: -1,
  },
  {
    id: 1,
    type: 'modify',
    oldBlock: { id: 1, kind: 'paragraph', text: 'Biaya bulanan Rp 85.000.000 per bulan.' },
    newBlock: { id: 1, kind: 'paragraph', text: 'Biaya bulanan Rp 98.500.000 per bulan.' },
    oldNumber: 2,
    newNumber: 2,
    changeIndex: 0,
  },
  {
    id: 2,
    type: 'insert',
    newBlock: { id: 2, kind: 'paragraph', text: 'Notifikasi insiden dalam 24 jam.' },
    newNumber: 3,
    changeIndex: 1,
  },
  {
    id: 3,
    type: 'delete',
    oldBlock: { id: 2, kind: 'paragraph', text: 'Denda keterlambatan berlaku setiap bulan.' },
    oldNumber: 3,
    changeIndex: 2,
  },
];

test('findSearchMatches returns empty result for blank queries', () => {
  const res = findSearchMatches(SAMPLE_ROWS, '   ');
  assert.deepEqual(res.matchingRowIndices, []);
  assert.equal(res.totalOccurrences, 0);
});

test('findSearchMatches matches case-insensitively across equal, modify, insert, and delete rows', () => {
  const res = findSearchMatches(SAMPLE_ROWS, 'BULAN');
  assert.deepEqual(res.matchingRowIndices, [1, 3]);
  // Row 1 has "bulanan"+"bulan" on old (2) and "bulanan"+"bulan" on new (2), Row 3 has "bulan" (1)
  assert.equal(res.totalOccurrences, 5);

  const insertOnly = findSearchMatches(SAMPLE_ROWS, 'notifikasi');
  assert.deepEqual(insertOnly.matchingRowIndices, [2]);
  assert.equal(insertOnly.totalOccurrences, 1);

  const equalOnly = findSearchMatches(SAMPLE_ROWS, 'cloud');
  assert.deepEqual(equalOnly.matchingRowIndices, [0]);
  assert.equal(equalOnly.totalOccurrences, 1);
});

test('stepSearchMatchIndex wraps around cleanly in both directions', () => {
  assert.equal(stepSearchMatchIndex(0, 1, 3), 1);
  assert.equal(stepSearchMatchIndex(2, 1, 3), 0);
  assert.equal(stepSearchMatchIndex(0, -1, 3), 2);
  assert.equal(stepSearchMatchIndex(-1, 1, 3), 0);
  assert.equal(stepSearchMatchIndex(-1, -1, 3), 2);
  assert.equal(stepSearchMatchIndex(0, 1, 0), -1);
});
