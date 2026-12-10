import assert from 'node:assert/strict';
import { test } from 'vitest';
import {
  CancelableRenderQueue,
  computeLockedSheetDimensions,
  LruResourceCache,
  RenderCancelledError,
  RenderTimeoutError,
  SingleFlightCoordinator,
} from './pdfVisualCache';

test('LruResourceCache evicts least-recently-used entries and invokes onEvict', () => {
  const evicted: Array<[string, number]> = [];
  const cache = new LruResourceCache<string, number>(2, (val, key) => {
    evicted.push([key, val]);
  });

  cache.set('p1', 1);
  cache.set('p2', 2);
  // Access p1 so p2 becomes least-recently-used
  assert.equal(cache.get('p1'), 1);

  cache.set('p3', 3);
  assert.equal(cache.size, 2);
  assert.equal(cache.has('p2'), false);
  assert.equal(cache.has('p1'), true);
  assert.equal(cache.has('p3'), true);
  assert.deepEqual(evicted, [['p2', 2]]);

  cache.clear();
  assert.equal(cache.size, 0);
  assert.equal(evicted.length, 3);
});

test('LruResourceCache never evicts pinned entries and trims once unpinned', () => {
  const evicted: string[] = [];
  const cache = new LruResourceCache<string, number>(2, (_val, key) => {
    evicted.push(key);
  });

  cache.set('p1', 1);
  cache.pin('p1');
  cache.set('p2', 2);
  // p1 is oldest, but pinned — inserting p3 must evict p2 instead of p1
  cache.set('p3', 3);

  assert.equal(cache.has('p1'), true);
  assert.equal(cache.has('p2'), false);
  assert.equal(cache.has('p3'), true);
  assert.deepEqual(evicted, ['p2']);

  // Pin p3 as well, then insert p4: all previous keys are pinned so cache temporarily holds 3
  cache.pin('p3');
  cache.set('p4', 4);
  assert.equal(cache.size, 3);
  assert.equal(cache.has('p1'), true);
  assert.equal(cache.has('p3'), true);
  assert.equal(cache.has('p4'), true);

  // Unpinning p1 trims the oldest unpinned entry (p1) immediately
  cache.unpin('p1');
  assert.equal(cache.size, 2);
  assert.equal(cache.has('p1'), false);
  assert.deepEqual(evicted, ['p2', 'p1']);
});

test('SingleFlightCoordinator deduplicates concurrent tasks and only aborts when all waiters cancel', async () => {
  const coord = new SingleFlightCoordinator<string, string>();
  let executions = 0;
  let aborted = false;
  let finishTask!: (val: string) => void;

  const factory = (signal: AbortSignal) => {
    executions++;
    signal.addEventListener('abort', () => {
      aborted = true;
    });
    return new Promise<string>((resolve) => {
      finishTask = resolve;
    });
  };

  const w1 = coord.run('page-1', factory);
  const w2 = coord.run('page-1', factory);

  assert.equal(executions, 1);
  assert.equal(coord.activeCount, 1);

  // Cancelling w1 alone must NOT abort the shared execution while w2 still awaits
  w1.cancel();
  await assert.rejects(w1.promise, RenderCancelledError);
  assert.equal(aborted, false);

  finishTask('rendered-ok');
  assert.equal(await w2.promise, 'rendered-ok');
  assert.equal(coord.activeCount, 0);

  // When the sole waiter cancels, underlying signal aborts
  const w3 = coord.run('page-2', factory);
  w3.cancel();
  await assert.rejects(w3.promise, RenderCancelledError);
  assert.equal(aborted, true);
});

test('CancelableRenderQueue enforces concurrency limit, cancels pending jobs, and times out hung jobs', async () => {
  const queue = new CancelableRenderQueue(1);
  let active = 0;
  let maxObservedActive = 0;
  const started: string[] = [];

  let releaseFirst!: () => void;
  const firstGate = new Promise<void>((r) => {
    releaseFirst = r;
  });

  const job1 = queue.enqueue(async () => {
    started.push('job1');
    active++;
    maxObservedActive = Math.max(maxObservedActive, active);
    await firstGate;
    active--;
    return 'one';
  });

  const job2 = queue.enqueue(async () => {
    started.push('job2');
    active++;
    maxObservedActive = Math.max(maxObservedActive, active);
    active--;
    return 'two';
  });

  const job3 = queue.enqueue(async () => {
    started.push('job3');
    active++;
    maxObservedActive = Math.max(maxObservedActive, active);
    active--;
    return 'three';
  });

  // Cancel job2 while it is still queued (simulating scrolling past a page)
  job2.cancel();
  await assert.rejects(job2.promise, RenderCancelledError);

  releaseFirst();
  const [res1, res3] = await Promise.all([job1.promise, job3.promise]);
  assert.equal(res1, 'one');
  assert.equal(res3, 'three');
  assert.equal(maxObservedActive, 1);
  assert.deepEqual(started, ['job1', 'job3']);

  // Verify watchdog timeout frees slot when a render stalls
  const hungJob = queue.enqueue(
    () => new Promise<string>(() => {}),
    0,
    30,
  );
  await assert.rejects(hungJob.promise, RenderTimeoutError);
  assert.equal(queue.runningCount, 0);
});

test('computeLockedSheetDimensions returns stable integer dimensions and guards invalid inputs', () => {
  const a4 = computeLockedSheetDimensions(595.28, 841.89, 1.25);
  assert.equal(a4.widthPx, 744);
  assert.equal(a4.heightPx, 1052);
  assert.equal(a4.aspectRatio, '744 / 1052');

  const fallback = computeLockedSheetDimensions(0, Number.NaN, 1);
  assert.equal(fallback.widthPx, 595);
  assert.equal(fallback.heightPx, 842);
});
