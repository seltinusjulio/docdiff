import { test } from 'vitest';
import assert from 'node:assert/strict';
import {
  computeSyncedScrollTop,
  computeVisibleSlice,
  createScrollSyncGuard,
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
