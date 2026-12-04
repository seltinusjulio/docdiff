import type { DiffRow, ViewMode } from '../types/diff';
import type { ScrollPaneSide } from './scrollSync';
import { hasWhitespaceOrTabDiff } from './whitespaceDiff';

export const MIN_SPLIT_ROW_HEIGHT = 32;

export interface RowHeightCache {
  scope: string;
  single: Map<number, number>;
  left: Map<number, number>;
  right: Map<number, number>;
}

export type PendingHeightUpdate = [scope: string, id: number, height: number];

export interface PendingHeightQueues {
  single: PendingHeightUpdate[];
  left: PendingHeightUpdate[];
  right: PendingHeightUpdate[];
}

export function createRowHeightCache(scope: string): RowHeightCache {
  return {
    scope,
    single: new Map(),
    left: new Map(),
    right: new Map(),
  };
}

/**
 * Estimates initial row height before DOM measurement arrives.
 * Kept intentionally close to measured heights to minimize scroll jump on unmounted rows.
 */
export function estimateRowHeight(row: DiffRow, viewMode: ViewMode): number {
  const isImage = row.oldBlock?.kind === 'image' || row.newBlock?.kind === 'image';
  if (isImage) {
    return viewMode === 'unified' && row.type === 'modify' ? 420 : 230;
  }

  const oldLen = row.oldBlock?.text.length ?? 0;
  const newLen = row.newBlock?.text.length ?? 0;
  const maxLen = Math.max(oldLen, newLen);

  const isTable = row.oldBlock?.kind === 'table' || row.newBlock?.kind === 'table';
  if (isTable) {
    const tableRowCount = Math.max(
      row.tableDiff?.rows.length ?? 0,
      row.oldBlock?.tableRows?.length ?? 0,
      row.newBlock?.tableRows?.length ?? 0,
    );
    return Math.max(84, tableRowCount * 36 + 28);
  }

  const charsPerLine = viewMode === 'split' ? 72 : 130;
  const lines = Math.max(1, Math.ceil(maxLen / charsPerLine));
  const styleExtra = row.styleChanges && row.styleChanges.length > 0 ? 20 : 0;
  const wsExtra =
    row.type === 'modify' && hasWhitespaceOrTabDiff(row.oldSpans, row.newSpans) ? 20 : 0;
  return Math.max(36, lines * 21 + 18 + styleExtra + wsExtra);
}

/**
 * Converts a split-pane inner wrapper's CSS border-box height to the outer row's height.
 * Adds 1px for the outer `border-b` (which sits outside `innerRef`).
 * Intentionally ignores `scrollHeight` so custom notation fonts with tall ink-box metrics
 * (e.g. Parnumation) cannot bloat rows with phantom vertical whitespace.
 */
export function measureSplitRowBorderBoxHeight(rectHeight: number): number {
  if (!Number.isFinite(rectHeight) || rectHeight <= 0) return 0;
  return Math.ceil(rectHeight) + 1;
}

/**
 * Converts a single-stream row's CSS border-box height to an integer pixel measurement.
 */
export function measureSingleRowBorderBoxHeight(rectHeight: number): number {
  if (!Number.isFinite(rectHeight) || rectHeight <= 0) return 0;
  return Math.ceil(rectHeight);
}

/**
 * Merges a batch of scope-tagged height measurements into the active cache.
 * - Resets maps cleanly when `prev.scope !== targetScope`
 * - Discards stale updates whose scope does not match `targetScope`
 * - Returns `prev` by reference when nothing actually changed (avoids redundant renders)
 */
export function applyPendingHeightUpdates(
  prev: RowHeightCache,
  targetScope: string,
  updates: PendingHeightQueues,
): RowHeightCache {
  const isSameScope = prev.scope === targetScope;
  let single = isSameScope ? prev.single : new Map<number, number>();
  let left = isSameScope ? prev.left : new Map<number, number>();
  let right = isSameScope ? prev.right : new Map<number, number>();
  let changed = !isSameScope;

  for (const [scope, id, h] of updates.single) {
    if (scope !== targetScope) continue;
    if (single.get(id) !== h) {
      if (single === prev.single) single = new Map(single);
      single.set(id, h);
      changed = true;
    }
  }
  for (const [scope, id, h] of updates.left) {
    if (scope !== targetScope) continue;
    if (left.get(id) !== h) {
      if (left === prev.left) left = new Map(left);
      left.set(id, h);
      changed = true;
    }
  }
  for (const [scope, id, h] of updates.right) {
    if (scope !== targetScope) continue;
    if (right.get(id) !== h) {
      if (right === prev.right) right = new Map(right);
      right.set(id, h);
      changed = true;
    }
  }

  return changed ? { scope: targetScope, single, left, right } : prev;
}

/**
 * Computes aligned row heights and cumulative vertical offsets for the virtualized stream.
 * In dual-pane split view, both panes share `max(leftH, rightH, MIN_SPLIT_ROW_HEIGHT)` so
 * corresponding rows remain perfectly aligned horizontally.
 */
export function computeRowLayoutMetrics(
  rows: DiffRow[],
  viewMode: ViewMode,
  isDualPane: boolean,
  heightCache: RowHeightCache,
  layoutScope: string,
): { offsets: Float64Array; rowHeights: Float64Array; totalHeight: number } {
  const activeCache = heightCache.scope === layoutScope ? heightCache : null;
  const off = new Float64Array(rows.length + 1);
  const heights = new Float64Array(rows.length);
  let acc = 0;

  for (let i = 0; i < rows.length; i++) {
    off[i] = acc;
    const id = rows[i].id;
    let h: number;
    if (isDualPane) {
      const leftH = activeCache?.left.get(id);
      const rightH = activeCache?.right.get(id);
      if (leftH !== undefined || rightH !== undefined) {
        h = Math.max(leftH ?? 0, rightH ?? 0, MIN_SPLIT_ROW_HEIGHT);
      } else {
        h = estimateRowHeight(rows[i], 'split');
      }
    } else {
      h = activeCache?.single.get(id) ?? estimateRowHeight(rows[i], viewMode);
    }
    heights[i] = h;
    acc += h;
  }

  off[rows.length] = acc;
  return { offsets: off, rowHeights: heights, totalHeight: acc };
}

export interface HeightFlushController {
  enqueueSingle: (scope: string, id: number, height: number) => void;
  enqueueSplit: (scope: string, side: ScrollPaneSide, id: number, height: number) => void;
  resumeIfPending: () => void;
  cancel: () => void;
  hasPending: () => boolean;
}

/**
 * StrictMode-safe animation-frame batching controller for DOM height measurements.
 * Guarantees `cancel()` always resets the scheduled RAF handle so simulated unmounts
 * in React `<StrictMode>` never permanently stall future flushes.
 */
export function createHeightFlushController(
  onFlush: (drained: PendingHeightQueues) => void,
  scheduleFrame: (cb: FrameRequestCallback) => number = (cb) => requestAnimationFrame(cb),
  cancelFrame: (id: number) => void = (id) => cancelAnimationFrame(id),
): HeightFlushController {
  const queues: PendingHeightQueues = { single: [], left: [], right: [] };
  let scheduledId: number | null = null;

  const hasPending = () =>
    queues.single.length > 0 || queues.left.length > 0 || queues.right.length > 0;

  const schedule = () => {
    if (scheduledId !== null) return;
    scheduledId = scheduleFrame(() => {
      scheduledId = null;
      if (!hasPending()) return;
      const drained: PendingHeightQueues = {
        single: queues.single.splice(0),
        left: queues.left.splice(0),
        right: queues.right.splice(0),
      };
      onFlush(drained);
    });
  };

  return {
    enqueueSingle(scope, id, height) {
      queues.single.push([scope, id, height]);
      schedule();
    },
    enqueueSplit(scope, side, id, height) {
      if (side === 'left') queues.left.push([scope, id, height]);
      else queues.right.push([scope, id, height]);
      schedule();
    },
    resumeIfPending() {
      if (hasPending()) {
        schedule();
      }
    },
    cancel() {
      if (scheduledId !== null) {
        cancelFrame(scheduledId);
        scheduledId = null;
      }
    },
    hasPending,
  };
}
