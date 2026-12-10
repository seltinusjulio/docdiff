/**
 * Pin-aware LRU cache for GPU/bitmap resources (such as ImageBitmap snapshots)
 * with deterministic eviction callbacks and ref-counted pinning so currently
 * visible PDF pages are NEVER evicted while displayed on screen.
 */
export class LruResourceCache<K, V> {
  private readonly maxEntries: number;
  private readonly onEvict?: (value: V, key: K) => void;
  private readonly store = new Map<K, V>();
  private readonly pinCounts = new Map<K, number>();

  constructor(maxEntries: number, onEvict?: (value: V, key: K) => void) {
    this.maxEntries = Math.max(1, maxEntries);
    this.onEvict = onEvict;
  }

  get size(): number {
    return this.store.size;
  }

  has(key: K): boolean {
    return this.store.has(key);
  }

  isPinned(key: K): boolean {
    return (this.pinCounts.get(key) ?? 0) > 0;
  }

  /** Pin a key so it cannot be evicted while displayed in the viewport. */
  pin(key: K): void {
    this.pinCounts.set(key, (this.pinCounts.get(key) ?? 0) + 1);
  }

  /** Release one pin reference and trim excess unpinned entries if over capacity. */
  unpin(key: K): void {
    const count = this.pinCounts.get(key) ?? 0;
    if (count <= 1) {
      this.pinCounts.delete(key);
      this.evictUnpinnedOverflow();
    } else {
      this.pinCounts.set(key, count - 1);
    }
  }

  /** Read entry without mutating LRU order (safe during React render). */
  peek(key: K): V | undefined {
    return this.store.get(key);
  }

  get(key: K): V | undefined {
    const value = this.store.get(key);
    if (value === undefined) return undefined;
    // Refresh recency
    this.store.delete(key);
    this.store.set(key, value);
    return value;
  }

  set(key: K, value: V): void {
    const existing = this.store.get(key);
    if (existing !== undefined) {
      this.store.delete(key);
      if (existing !== value) {
        this.onEvict?.(existing, key);
      }
    }
    this.store.set(key, value);
    this.evictUnpinnedOverflow(key);
  }

  delete(key: K): boolean {
    const existing = this.store.get(key);
    if (existing === undefined) return false;
    this.store.delete(key);
    this.pinCounts.delete(key);
    this.onEvict?.(existing, key);
    return true;
  }

  clear(): void {
    this.pinCounts.clear();
    if (this.onEvict) {
      for (const [key, value] of this.store.entries()) {
        this.onEvict(value, key);
      }
    }
    this.store.clear();
  }

  private evictUnpinnedOverflow(protectedKey?: K): void {
    if (this.store.size <= this.maxEntries) return;
    for (const [evictKey, evictVal] of Array.from(this.store.entries())) {
      if (this.store.size <= this.maxEntries) break;
      if (evictKey === protectedKey || this.isPinned(evictKey)) continue;
      this.store.delete(evictKey);
      this.onEvict?.(evictVal, evictKey);
    }
  }
}

export class RenderCancelledError extends Error {
  constructor() {
    super('Render task cancelled');
    this.name = 'RenderCancelledError';
  }
}

export class RenderTimeoutError extends Error {
  constructor(message = 'Render halaman melebihi batas waktu') {
    super(message);
    this.name = 'RenderTimeoutError';
  }
}

/**
 * Single-truth integer CSS pixel geometry for a PDF sheet at a given zoom level.
 * Shared across locked skeletons, retained snapshots, and crisp bitmaps so
 * placeholder -> loaded transitions and zoom changes never cause 1-2px height jitter.
 */
export function computeLockedSheetDimensions(
  baseWidth: number,
  baseHeight: number,
  zoom: number,
): { widthPx: number; heightPx: number; aspectRatio: string } {
  const safeW = Number.isFinite(baseWidth) && baseWidth > 50 ? baseWidth : 595;
  const safeH = Number.isFinite(baseHeight) && baseHeight > 50 ? baseHeight : 842;
  const safeZoom = Number.isFinite(zoom) && zoom > 0 ? zoom : 1;
  const widthPx = Math.max(1, Math.round(safeW * safeZoom));
  const heightPx = Math.max(1, Math.round(safeH * safeZoom));
  return {
    widthPx,
    heightPx,
    aspectRatio: `${widthPx} / ${heightPx}`,
  };
}

/**
 * Deduplicates concurrent async operations keyed by `K` (single-flight).
 * Multiple callers waiting on the same key share one underlying execution;
 * the underlying AbortController is only aborted when ALL callers cancel.
 */
export class SingleFlightCoordinator<K, T> {
  private readonly flights = new Map<
    K,
    {
      controller: AbortController;
      waiters: number;
      promise: Promise<T>;
    }
  >();

  get activeCount(): number {
    return this.flights.size;
  }

  run(
    key: K,
    task: (signal: AbortSignal) => Promise<T>,
  ): { promise: Promise<T>; cancel: () => void } {
    let flight = this.flights.get(key);
    if (!flight) {
      const controller = new AbortController();
      let started: Promise<T>;
      try {
        started = Promise.resolve(task(controller.signal));
      } catch (err) {
        started = Promise.reject(err);
      }
      const basePromise = started.finally(() => {
        if (this.flights.get(key)?.controller === controller) {
          this.flights.delete(key);
        }
      });
      // Prevent unhandled rejection if all waiters detach before failure settles
      basePromise.catch(() => {});
      flight = { controller, waiters: 0, promise: basePromise };
      this.flights.set(key, flight);
    }

    const currentFlight = flight;
    currentFlight.waiters += 1;

    let waiterCancelled = false;
    let rejectWaiter: ((err: unknown) => void) | null = null;

    const promise = new Promise<T>((resolve, reject) => {
      rejectWaiter = reject;
      currentFlight.promise.then(
        (val) => {
          if (!waiterCancelled) resolve(val);
        },
        (err) => {
          if (!waiterCancelled) reject(err);
        },
      );
    });

    const cancel = () => {
      if (waiterCancelled) return;
      waiterCancelled = true;
      currentFlight.waiters = Math.max(0, currentFlight.waiters - 1);
      if (currentFlight.waiters === 0) {
        currentFlight.controller.abort();
      }
      rejectWaiter?.(new RenderCancelledError());
    };

    return { promise, cancel };
  }

  abortAll(): void {
    for (const flight of this.flights.values()) {
      flight.controller.abort();
    }
    this.flights.clear();
  }
}

interface QueuedEntry<T> {
  id: number;
  priority: number;
  timeoutMs: number;
  controller: AbortController;
  cancelled: boolean;
  task: (signal: AbortSignal) => Promise<T>;
  resolve: (value: T) => void;
  reject: (reason: unknown) => void;
}

/**
 * Concurrency-limited, priority-ordered, cancelable task queue with optional
 * per-task watchdog timeout so no stalled PDF render can block the queue forever.
 */
export class CancelableRenderQueue {
  private readonly concurrency: number;
  private activeCount = 0;
  private nextId = 1;
  private readonly queue: Array<QueuedEntry<unknown>> = [];

  constructor(concurrency = 2) {
    this.concurrency = Math.max(1, concurrency);
  }

  get pendingCount(): number {
    return this.queue.length;
  }

  get runningCount(): number {
    return this.activeCount;
  }

  enqueue<T>(
    task: (signal: AbortSignal) => Promise<T>,
    priority = 0,
    timeoutMs = 0,
  ): { promise: Promise<T>; cancel: () => void } {
    const controller = new AbortController();
    let entryRef: QueuedEntry<T> | null = null;

    const promise = new Promise<T>((resolve, reject) => {
      const entry: QueuedEntry<T> = {
        id: this.nextId++,
        priority,
        timeoutMs: Math.max(0, timeoutMs),
        controller,
        cancelled: false,
        task,
        resolve,
        reject,
      };
      entryRef = entry;
      this.queue.push(entry as QueuedEntry<unknown>);
      this.pump();
    });

    const cancel = () => {
      if (!entryRef || entryRef.cancelled) return;
      entryRef.cancelled = true;
      entryRef.controller.abort();

      const idx = this.queue.indexOf(entryRef as QueuedEntry<unknown>);
      if (idx !== -1) {
        this.queue.splice(idx, 1);
        entryRef.reject(new RenderCancelledError());
      }
    };

    return { promise, cancel };
  }

  clearPending(): void {
    const remaining = this.queue.splice(0, this.queue.length);
    for (const entry of remaining) {
      entry.cancelled = true;
      entry.controller.abort();
      entry.reject(new RenderCancelledError());
    }
  }

  private pump(): void {
    while (this.activeCount < this.concurrency && this.queue.length > 0) {
      // Pick highest priority entry (most recent ties win so newly scrolled-to pages render first)
      let bestIdx = 0;
      for (let i = 1; i < this.queue.length; i++) {
        const curr = this.queue[i];
        const best = this.queue[bestIdx];
        if (curr.priority > best.priority || (curr.priority === best.priority && curr.id > best.id)) {
          bestIdx = i;
        }
      }

      const [entry] = this.queue.splice(bestIdx, 1);
      if (entry.cancelled) {
        entry.reject(new RenderCancelledError());
        continue;
      }

      this.activeCount++;
      let settled = false;
      let timedOut = false;
      let timer: ReturnType<typeof setTimeout> | null = null;

      const finish = (cb: () => void) => {
        if (settled) return;
        settled = true;
        if (timer !== null) {
          clearTimeout(timer);
          timer = null;
        }
        cb();
        this.activeCount--;
        this.pump();
      };

      if (entry.timeoutMs > 0) {
        timer = setTimeout(() => {
          timedOut = true;
          entry.controller.abort();
          finish(() => entry.reject(new RenderTimeoutError()));
        }, entry.timeoutMs);
      }

      Promise.resolve()
        .then(() => entry.task(entry.controller.signal))
        .then(
          (result) => {
            finish(() => {
              if (timedOut) return;
              if (entry.cancelled || entry.controller.signal.aborted) {
                entry.reject(new RenderCancelledError());
              } else {
                entry.resolve(result);
              }
            });
          },
          (err) => {
            finish(() => {
              if (timedOut) return;
              entry.reject(entry.cancelled ? new RenderCancelledError() : err);
            });
          },
        );
    }
  }
}
