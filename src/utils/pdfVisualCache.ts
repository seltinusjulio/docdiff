/**
 * Lightweight LRU cache for GPU/bitmap resources (such as ImageBitmap snapshots)
 * with deterministic eviction callbacks (e.g. `bitmap.close()`) so multi-page
 * PDF inspection keeps memory strictly bounded.
 */
export class LruResourceCache<K, V> {
  private readonly maxEntries: number;
  private readonly onEvict?: (value: V, key: K) => void;
  private readonly store = new Map<K, V>();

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

    while (this.store.size > this.maxEntries) {
      const oldest = this.store.entries().next().value;
      if (!oldest) break;
      const [evictKey, evictVal] = oldest;
      this.store.delete(evictKey);
      this.onEvict?.(evictVal, evictKey);
    }
  }

  delete(key: K): boolean {
    const existing = this.store.get(key);
    if (existing === undefined) return false;
    this.store.delete(key);
    this.onEvict?.(existing, key);
    return true;
  }

  clear(): void {
    if (this.onEvict) {
      for (const [key, value] of this.store.entries()) {
        this.onEvict(value, key);
      }
    }
    this.store.clear();
  }
}

export class RenderCancelledError extends Error {
  constructor() {
    super('Render task cancelled');
    this.name = 'RenderCancelledError';
  }
}

interface QueuedEntry<T> {
  id: number;
  priority: number;
  controller: AbortController;
  cancelled: boolean;
  task: (signal: AbortSignal) => Promise<T>;
  resolve: (value: T) => void;
  reject: (reason: unknown) => void;
}

/**
 * Concurrency-limited, priority-ordered, cancelable task queue.
 * Prevents scrolling through large PDFs from flooding the browser with
 * dozens of simultaneous page.render() + pixel-diff jobs.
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
  ): { promise: Promise<T>; cancel: () => void } {
    const controller = new AbortController();
    let entryRef: QueuedEntry<T> | null = null;

    const promise = new Promise<T>((resolve, reject) => {
      const entry: QueuedEntry<T> = {
        id: this.nextId++,
        priority,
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
      Promise.resolve()
        .then(() => entry.task(entry.controller.signal))
        .then(
          (result) => {
            if (entry.cancelled || entry.controller.signal.aborted) {
              entry.reject(new RenderCancelledError());
            } else {
              entry.resolve(result);
            }
          },
          (err) => {
            entry.reject(entry.cancelled ? new RenderCancelledError() : err);
          },
        )
        .finally(() => {
          this.activeCount--;
          this.pump();
        });
    }
  }
}
