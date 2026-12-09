import assert from 'node:assert/strict';
import { test } from 'vitest';
import {
  CancelableRenderQueue,
  LruResourceCache,
  RenderCancelledError,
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

test('CancelableRenderQueue enforces concurrency limit and cancels pending offscreen jobs', async () => {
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
});
