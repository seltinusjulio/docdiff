import { describe, expect, test } from 'vitest';
import type { DiffRow, DocBlock } from '../types/diff';
import {
  MIN_SPLIT_ROW_HEIGHT,
  applyPendingHeightUpdates,
  computeRowLayoutMetrics,
  createHeightFlushController,
  createRowHeightCache,
  estimateRowHeight,
  measureSingleRowBorderBoxHeight,
  measureSplitRowBorderBoxHeight,
} from './rowHeightManager';

function makeBlock(id: number, text: string, extra?: Partial<DocBlock>): DocBlock {
  return {
    id,
    kind: 'paragraph',
    text,
    ...extra,
  };
}

function makeRow(id: number, partial?: Partial<DiffRow>): DiffRow {
  return {
    id,
    type: 'equal',
    changeIndex: -1,
    oldNumber: id + 1,
    newNumber: id + 1,
    oldBlock: makeBlock(id, 'Baris contoh'),
    newBlock: makeBlock(id, 'Baris contoh'),
    ...partial,
  };
}

describe('estimateRowHeight', () => {
  test('keeps short single-line rows compact and adds room for whitespace or style captions', () => {
    const plain = makeRow(0);
    const plainEst = estimateRowHeight(plain, 'split');
    expect(plainEst).toBeGreaterThanOrEqual(36);
    expect(plainEst).toBeLessThanOrEqual(48);

    const wsRow = makeRow(1, {
      type: 'modify',
      oldSpans: [
        { type: 'equal', text: '1 . . .' },
        { type: 'delete', text: '    ' },
        { type: 'equal', text: '1' },
      ],
      newSpans: [
        { type: 'equal', text: '1 . . .' },
        { type: 'insert', text: '       ' },
        { type: 'equal', text: '1' },
      ],
    });
    expect(estimateRowHeight(wsRow, 'split')).toBe(plainEst + 20);

    const styleRow = makeRow(2, {
      type: 'modify',
      styleChanges: ['Font: Calibri → Parnumation'],
    });
    expect(estimateRowHeight(styleRow, 'split')).toBe(plainEst + 20);
  });

  test('estimates images and tables according to view mode and row count', () => {
    const imgModify = makeRow(3, {
      type: 'modify',
      oldBlock: makeBlock(3, '[Gambar]', {
        kind: 'image',
        image: { fileName: 'a.png', mimeType: 'image/png', byteLength: 100, hash: '1' },
      }),
      newBlock: makeBlock(3, '[Gambar]', {
        kind: 'image',
        image: { fileName: 'b.png', mimeType: 'image/png', byteLength: 100, hash: '2' },
      }),
    });
    expect(estimateRowHeight(imgModify, 'split')).toBe(230);
    expect(estimateRowHeight(imgModify, 'unified')).toBe(420);

    const tableRow = makeRow(4, {
      oldBlock: makeBlock(4, 'A | B', {
        kind: 'table',
        tableRows: [
          ['H1', 'H2'],
          ['R1', 'R2'],
          ['R3', 'R4'],
          ['R5', 'R6'],
        ],
      }),
    });
    expect(estimateRowHeight(tableRow, 'split')).toBe(4 * 36 + 28);
  });
});

describe('border-box measurement helpers', () => {
  test('rounds subpixel border-box height up and adds 1px border buffer for split panes', () => {
    expect(measureSplitRowBorderBoxHeight(57.2)).toBe(59);
    expect(measureSplitRowBorderBoxHeight(38)).toBe(39);
    expect(measureSplitRowBorderBoxHeight(0)).toBe(0);
    expect(measureSplitRowBorderBoxHeight(Number.NaN)).toBe(0);

    expect(measureSingleRowBorderBoxHeight(57.2)).toBe(58);
    expect(measureSingleRowBorderBoxHeight(0)).toBe(0);
    expect(measureSingleRowBorderBoxHeight(-5)).toBe(0);
  });
});

describe('applyPendingHeightUpdates & computeRowLayoutMetrics', () => {
  test('aligns left and right split panes to max natural height without clipping captions', () => {
    const rows = [
      makeRow(10, { type: 'modify' }),
      makeRow(11, {
        type: 'modify',
        oldBlock: makeBlock(11, 'A'.repeat(1000)),
        newBlock: makeBlock(11, 'B'.repeat(1000)),
      }),
    ];
    const scope = 'split:1:full:1:2:0';
    let cache = createRowHeightCache(scope);

    // Row 10: left has no caption (38px), right has Spasi & Tab caption (63px)
    // Row 11: 1,000-char paragraph whose estimate is ~333px, but actual rendered height is 215px
    cache = applyPendingHeightUpdates(cache, scope, {
      single: [],
      left: [
        [scope, 10, 38],
        [scope, 11, 145],
      ],
      right: [
        [scope, 10, 63],
        [scope, 11, 215],
      ],
    });

    const layout = computeRowLayoutMetrics(rows, 'split', true, cache, scope);
    expect(layout.rowHeights[0]).toBe(63);
    expect(layout.rowHeights[1]).toBe(215);
    expect(layout.offsets[0]).toBe(0);
    expect(layout.offsets[1]).toBe(63);
    expect(layout.offsets[2]).toBe(278);
    expect(layout.totalHeight).toBe(278);
  });

  test('enforces MIN_SPLIT_ROW_HEIGHT floor while allowing rows to shrink when pane widens', () => {
    const rows = [makeRow(0), makeRow(1)];
    const scope = 'split:1:text:1:2:0';
    let cache = createRowHeightCache(scope);

    // Tiny row (18px) respects MIN_SPLIT_ROW_HEIGHT; wrapped row starts at 320px
    cache = applyPendingHeightUpdates(cache, scope, {
      single: [],
      left: [
        [scope, 0, 18],
        [scope, 1, 200],
      ],
      right: [
        [scope, 0, 20],
        [scope, 1, 320],
      ],
    });
    let layout = computeRowLayoutMetrics(rows, 'split', true, cache, scope);
    expect(layout.rowHeights[0]).toBe(MIN_SPLIT_ROW_HEIGHT);
    expect(layout.rowHeights[1]).toBe(320);

    // Pane widens -> row 1 shrinks to 190px
    cache = applyPendingHeightUpdates(cache, scope, {
      single: [],
      left: [[scope, 1, 130]],
      right: [[scope, 1, 190]],
    });
    layout = computeRowLayoutMetrics(rows, 'split', true, cache, scope);
    expect(layout.rowHeights[1]).toBe(190);
  });

  test('discards stale-scope measurements and resets maps cleanly on scope transition', () => {
    const scopeA = 'split:1:text:1:2:0';
    const scopeB = 'split:1:full:1:2:0';
    let cache = createRowHeightCache(scopeA);

    cache = applyPendingHeightUpdates(cache, scopeA, {
      single: [],
      left: [[scopeA, 5, 40]],
      right: [[scopeA, 5, 42]],
    });
    expect(cache.right.get(5)).toBe(42);

    // Transition to scopeB with a mix of stale scopeA and fresh scopeB measurements
    cache = applyPendingHeightUpdates(cache, scopeB, {
      single: [],
      left: [
        [scopeA, 5, 999],
        [scopeB, 5, 44],
      ],
      right: [
        [scopeA, 5, 888],
        [scopeB, 5, 68],
      ],
    });
    expect(cache.scope).toBe(scopeB);
    expect(cache.left.get(5)).toBe(44);
    expect(cache.right.get(5)).toBe(68);
  });

  test('preserves cache object identity when incoming heights match cached values', () => {
    const scope = 'unified:1:full:1:1:0';
    const initial = applyPendingHeightUpdates(createRowHeightCache(scope), scope, {
      single: [[scope, 1, 74]],
      left: [],
      right: [],
    });
    const unchanged = applyPendingHeightUpdates(initial, scope, {
      single: [[scope, 1, 74]],
      left: [],
      right: [],
    });
    expect(unchanged).toBe(initial);
  });

  test('falls back to estimateRowHeight when cache scope lags behind current layoutScope', () => {
    const rows = [makeRow(0)];
    const staleCache = applyPendingHeightUpdates(createRowHeightCache('old-scope'), 'old-scope', {
      single: [],
      left: [[ 'old-scope', 0, 500 ]],
      right: [[ 'old-scope', 0, 500 ]],
    });
    const layout = computeRowLayoutMetrics(rows, 'split', true, staleCache, 'new-scope');
    expect(layout.rowHeights[0]).toBe(estimateRowHeight(rows[0], 'split'));
  });
});

describe('createHeightFlushController (React StrictMode regression guard)', () => {
  test('never stalls after cancel() during React StrictMode simulated unmount/remount', () => {
    const frames = new Map<number, FrameRequestCallback>();
    let nextFrameId = 1;
    let cancelCalls = 0;

    const scheduleFrame = (cb: FrameRequestCallback) => {
      const id = nextFrameId++;
      frames.set(id, cb);
      return id;
    };
    const cancelFrame = (id: number) => {
      cancelCalls++;
      frames.delete(id);
    };

    const flushedBatches: Array<{ left: number; right: number; single: number }> = [];
    const controller = createHeightFlushController(
      (drained) => {
        flushedBatches.push({
          left: drained.left.length,
          right: drained.right.length,
          single: drained.single.length,
        });
      },
      scheduleFrame,
      cancelFrame,
    );

    // StrictMode Mount #1: child enqueues measurements, scheduling RAF #1
    controller.enqueueSplit('scope-1', 'left', 10, 140);
    controller.enqueueSplit('scope-1', 'right', 10, 210);
    expect(frames.size).toBe(1);

    // StrictMode Simulated Unmount: cleanup cancels RAF #1
    controller.cancel();
    expect(cancelCalls).toBe(1);
    expect(frames.size).toBe(0);
    expect(controller.hasPending()).toBe(true);

    // StrictMode Mount #2: effect resumes any pending queue AND new measurements enqueue cleanly
    controller.resumeIfPending();
    expect(frames.size).toBe(1);

    // Run RAF #2 — must flush all queued items!
    for (const [id, cb] of Array.from(frames.entries())) {
      frames.delete(id);
      cb(16);
    }
    expect(flushedBatches).toEqual([{ left: 1, right: 1, single: 0 }]);
    expect(controller.hasPending()).toBe(false);

    // Subsequent enqueues after flush must keep scheduling fresh frames normally
    controller.enqueueSplit('scope-1', 'right', 10, 195);
    expect(frames.size).toBe(1);
    for (const [id, cb] of Array.from(frames.entries())) {
      frames.delete(id);
      cb(32);
    }
    expect(flushedBatches).toEqual([
      { left: 1, right: 1, single: 0 },
      { left: 0, right: 1, single: 0 },
    ]);
  });

  test('coalesces multiple updates into a single animation frame', () => {
    const frames: FrameRequestCallback[] = [];
    let flushCount = 0;
    const controller = createHeightFlushController(
      () => {
        flushCount++;
      },
      (cb) => {
        frames.push(cb);
        return frames.length;
      },
      () => {},
    );

    controller.enqueueSingle('s', 1, 50);
    controller.enqueueSingle('s', 2, 60);
    controller.enqueueSingle('s', 3, 70);
    expect(frames.length).toBe(1);

    frames[0](16);
    expect(flushCount).toBe(1);
  });
});
