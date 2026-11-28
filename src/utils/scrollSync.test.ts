import { test } from 'vitest';
import assert from 'node:assert/strict';
import {
  computeSyncedScrollTop,
  computeVisibleSlice,
  createScrollSyncGuard,
  findAnchorRowIndex,
  resolveAnchorRowInList,
} from './scrollSync';

test('computeSyncedScrollTop maps 1:1 when pane scroll heights match', () => {
  assert.equal(computeSyncedScrollTop(420, 2000, 2000), 420);
  assert.equal(computeSyncedScrollTop(0, 2000, 2000), 0);
  assert.equal(computeSyncedScrollTop(2500, 2000, 2000), 2000);
});

test('computeSyncedScrollTop maps proportionally when pane heights differ', () => {
  assert.equal(computeSyncedScrollTop(500, 1000, 2000), 1000);
  assert.equal(computeSyncedScrollTop(250, 1000, 400), 100);
  assert.equal(computeSyncedScrollTop(100, 1000, 0), 0);
});

test('computeVisibleSlice finds exact visible window with overscan', () => {
  // 100 rows of 50px each
  const offsets = new Float64Array(101);
  for (let i = 0; i <= 100; i++) offsets[i] = i * 50;

  const slice = computeVisibleSlice(offsets, 100, 1000, 300, 2);
  // Row 20 starts at 1000px; viewport ends at 1300px (row 26)
  assert.equal(slice.startIdx, 18);
  assert.equal(slice.endIdx, 29);
});

test('createScrollSyncGuard suppresses follower echo and releases cleanly', () => {
  const guard = createScrollSyncGuard();

  // Left pane user scroll propagates to right
  assert.equal(guard.shouldPropagate('left'), true);
  assert.equal(guard.getLeader(), 'left');

  // Programmatic scroll event on right pane is suppressed (no ping-pong loop)
  assert.equal(guard.shouldPropagate('right'), false);

  // Release after frame
  guard.release();
  assert.equal(guard.getLeader(), null);

  // Now right pane user scroll propagates to left
  assert.equal(guard.shouldPropagate('right'), true);
  assert.equal(guard.shouldPropagate('left'), false);
});

test('findAnchorRowIndex locates the main visible row near the top of the viewport', () => {
  const offsets = new Float64Array([0, 60, 140, 200, 300]);
  assert.equal(findAnchorRowIndex(offsets, 4, 0, 48), 0);
  // ScrollTop 55 + probe 48 = 103 -> inside row 1 [60, 140)
  assert.equal(findAnchorRowIndex(offsets, 4, 55, 48), 1);
  // Past end clamps safely to last row
  assert.equal(findAnchorRowIndex(offsets, 4, 500, 48), 3);
  assert.equal(findAnchorRowIndex(new Float64Array([0]), 0, 0, 48), -1);
});

test('resolveAnchorRowInList finds exact row id or nearest neighbor when switching filters', () => {
  const allRows = [{ id: 0 }, { id: 1 }, { id: 2 }, { id: 3 }, { id: 4 }, { id: 5 }];
  const changesOnly = [{ id: 1 }, { id: 4 }];

  // Switching from "Perubahan" (row id 4) -> "Semua" lands on exact index 4
  assert.equal(resolveAnchorRowInList(allRows, 4), 4);
  // Switching from "Semua" (row id 3) -> "Perubahan" lands on nearest change (id 4, index 1)
  assert.equal(resolveAnchorRowInList(changesOnly, 3), 1);
  // Switching from "Semua" (row id 2) -> "Perubahan" lands on nearest change (id 1, index 0)
  assert.equal(resolveAnchorRowInList(changesOnly, 2), 0);
  // Empty list returns -1
  assert.equal(resolveAnchorRowInList([], 4), -1);
});

