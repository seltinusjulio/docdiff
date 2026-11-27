export type ScrollPaneSide = 'left' | 'right';

export interface VisibleSlice {
  startIdx: number;
  endIdx: number;
}

/**
 * Computes the synchronized scrollTop for the follower panel.
 * When both panels share identical scrollable heights (aligned diff rows), this returns
 * an exact 1:1 scrollTop; if heights differ slightly, it maps proportionally and clamps safely.
 */
export function computeSyncedScrollTop(
  sourceScrollTop: number,
  sourceMaxScroll: number,
  targetMaxScroll: number,
): number {
  if (targetMaxScroll <= 0 || sourceScrollTop <= 0) return 0;
  if (sourceMaxScroll <= 0) return 0;
  if (Math.abs(sourceMaxScroll - targetMaxScroll) <= 1) {
    return Math.min(Math.max(0, sourceScrollTop), targetMaxScroll);
  }
  const ratio = Math.min(1, Math.max(0, sourceScrollTop / sourceMaxScroll));
  return Math.round(ratio * targetMaxScroll);
}

/**
 * Binary-searches prefix-sum row offsets to determine the visible slice + overscan buffer.
 */
export function computeVisibleSlice(
  offsets: Float64Array,
  rowCount: number,
  scrollTop: number,
  viewportHeight: number,
  overscan = 8,
): VisibleSlice {
  if (rowCount <= 0) return { startIdx: 0, endIdx: 0 };

  let lo = 0;
  let hi = rowCount - 1;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (offsets[mid + 1] <= scrollTop) {
      lo = mid + 1;
    } else {
      hi = mid;
    }
  }
  const startIdx = Math.max(0, lo - overscan);

  const bottomEdge = scrollTop + viewportHeight;
  let lo2 = startIdx;
  let hi2 = rowCount - 1;
  while (lo2 < hi2) {
    const mid = (lo2 + hi2) >>> 1;
    if (offsets[mid] < bottomEdge) {
      lo2 = mid + 1;
    } else {
      hi2 = mid;
    }
  }
  const endIdx = Math.min(rowCount, lo2 + overscan + 1);
  return { startIdx, endIdx };
}

/**
 * Stateful scroll-leader guard that prevents infinite bidirectional scroll ping-pong
 * when programmatically updating the follower panel's scrollTop.
 */
export function createScrollSyncGuard() {
  let activeLeader: ScrollPaneSide | null = null;
  let ignoreSide: ScrollPaneSide | null = null;

  return {
    /**
     * Call at the start of a scroll event on `side`.
     * Returns `true` if this pane should drive the opposite pane, or `false` if this event
     * is a programmatic echo triggered by the other pane.
     */
    shouldPropagate(side: ScrollPaneSide): boolean {
      if (ignoreSide === side) {
        ignoreSide = null;
        return false;
      }
      if (activeLeader && activeLeader !== side) {
        return false;
      }
      activeLeader = side;
      ignoreSide = side === 'left' ? 'right' : 'left';
      return true;
    },

    /** Clears leader lock once the browser frame settles. */
    release() {
      activeLeader = null;
      ignoreSide = null;
    },

    getLeader(): ScrollPaneSide | null {
      return activeLeader;
    },
  };
}
