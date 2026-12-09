// @vitest-environment jsdom
import { StrictMode, act } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import type { CompareMode, DiffRow, DocBlock, ViewMode } from '../types/diff';
import { computeDocumentDiff } from '../engine/diffAlgorithm';
import { VirtualizedDiffViewport } from './VirtualizedDiffViewport';

declare global {
  var IS_REACT_ACT_ENVIRONMENT: boolean | undefined;
}

interface MockResizeObserverInstance {
  callback: ResizeObserverCallback;
  targets: Set<Element>;
}

let activeResizeObservers: MockResizeObserverInstance[] = [];
let rafQueue = new Map<number, FrameRequestCallback>();
let nextRafId = 1;
let fontListeners = new Set<EventListener>();
let fontReadyResolve: (() => void) | null = null;

function flushAnimationFrames() {
  const entries = Array.from(rafQueue.entries());
  rafQueue.clear();
  for (const [, cb] of entries) {
    cb(performance.now());
  }
}

function triggerResizeObservers() {
  for (const ro of activeResizeObservers) {
    if (ro.targets.size > 0) {
      ro.callback([], ro as unknown as ResizeObserver);
    }
  }
}

function fireFontsLoadingDone() {
  const evt = new Event('loadingdone');
  for (const listener of Array.from(fontListeners)) {
    listener(evt);
  }
}

function makeRect(height: number): DOMRect {
  return {
    x: 0,
    y: 0,
    width: 600,
    height,
    top: 0,
    left: 0,
    right: 600,
    bottom: height,
    toJSON: () => ({}),
  } as DOMRect;
}

function createLongModifyRow(id: number): DiffRow {
  const longTextA =
    'Panggilan Tuhan sering kali dipahami hanya sebagai panggilan menjadi imam, biarawan, atau biarawati. '.repeat(
      6,
    );
  const longTextB =
    'Panggilan Tuhan sering kali dipahami hanya sebagai panggilan menjadi imam, biarawan, atau biarawati. Hal ini menunjukkan bahwa panggilan Tuhan hadir dalam kehidupan biasa setiap orang. '.repeat(
      6,
    );
  return {
    id,
    type: 'modify',
    changeIndex: 0,
    oldNumber: 1132,
    newNumber: 1134,
    oldBlock: { id, kind: 'paragraph', text: longTextA },
    newBlock: { id, kind: 'paragraph', text: longTextB },
    oldSpans: [{ type: 'delete', text: longTextA }],
    newSpans: [{ type: 'insert', text: longTextB }],
    unifiedSpans: [
      { type: 'delete', text: longTextA },
      { type: 'insert', text: longTextB },
    ],
  };
}

function createWhitespaceModifyRow(id: number): DiffRow {
  return {
    id,
    type: 'modify',
    changeIndex: 1,
    oldNumber: 635,
    newNumber: 635,
    oldBlock: {
      id,
      kind: 'paragraph',
      text: '1 . . .\t\t\t\t    1',
      style: { fontFamily: 'Parnumation', fontSizePt: 16 },
    },
    newBlock: {
      id,
      kind: 'paragraph',
      text: '1 . . .\t\t\t\t       1',
      style: { fontFamily: 'Parnumation', fontSizePt: 16 },
    },
    oldSpans: [
      { type: 'equal', text: '1 . . .\t\t\t\t' },
      { type: 'delete', text: '    ' },
      { type: 'equal', text: '1' },
    ],
    newSpans: [
      { type: 'equal', text: '1 . . .\t\t\t\t' },
      { type: 'insert', text: '       ' },
      { type: 'equal', text: '1' },
    ],
    unifiedSpans: [
      { type: 'equal', text: '1 . . .\t\t\t\t' },
      { type: 'delete', text: '    ' },
      { type: 'insert', text: '       ' },
      { type: 'equal', text: '1' },
    ],
  };
}

describe('VirtualizedDiffViewport height measurement stability (React StrictMode)', () => {
  let container: HTMLDivElement;
  let root: Root;
  let origMatchMedia: typeof window.matchMedia;
  let origResizeObserver: typeof globalThis.ResizeObserver;
  let origRaf: typeof window.requestAnimationFrame;
  let origCancelRaf: typeof window.cancelAnimationFrame;
  let origGetBCR: typeof Element.prototype.getBoundingClientRect;
  let origScrollHeightDesc: PropertyDescriptor | undefined;
  let origFontsDesc: PropertyDescriptor | undefined;

  // Dynamic height resolver used by mocked getBoundingClientRect / scrollHeight
  let heightResolver: (el: Element) => { rectHeight: number; scrollHeight?: number };

  beforeEach(() => {
    globalThis.IS_REACT_ACT_ENVIRONMENT = true;
    activeResizeObservers = [];
    rafQueue = new Map();
    nextRafId = 1;
    fontListeners = new Set();
    fontReadyResolve = null;

    heightResolver = () => ({ rectHeight: 40 });

    origMatchMedia = window.matchMedia;
    Object.defineProperty(window, 'matchMedia', {
      configurable: true,
      writable: true,
      value: (query: string) => ({
        matches: true,
        media: query,
        onchange: null,
        addEventListener: () => {},
        removeEventListener: () => {},
        addListener: () => {},
        removeListener: () => {},
        dispatchEvent: () => false,
      }),
    });

    Object.defineProperty(window, 'innerWidth', {
      configurable: true,
      writable: true,
      value: 1440,
    });

    origResizeObserver = globalThis.ResizeObserver;
    class MockResizeObserver {
      private record: MockResizeObserverInstance;
      constructor(cb: ResizeObserverCallback) {
        this.record = { callback: cb, targets: new Set() };
        activeResizeObservers.push(this.record);
      }
      observe(target: Element) {
        this.record.targets.add(target);
      }
      unobserve(target: Element) {
        this.record.targets.delete(target);
      }
      disconnect() {
        this.record.targets.clear();
      }
    }
    globalThis.ResizeObserver = MockResizeObserver as unknown as typeof ResizeObserver;

    origRaf = window.requestAnimationFrame;
    origCancelRaf = window.cancelAnimationFrame;
    window.requestAnimationFrame = (cb: FrameRequestCallback) => {
      const id = nextRafId++;
      rafQueue.set(id, cb);
      return id;
    };
    window.cancelAnimationFrame = (id: number) => {
      rafQueue.delete(id);
    };

    origGetBCR = Element.prototype.getBoundingClientRect;
    Element.prototype.getBoundingClientRect = function mockGetBCR(this: Element) {
      return makeRect(heightResolver(this).rectHeight);
    };

    origScrollHeightDesc = Object.getOwnPropertyDescriptor(HTMLElement.prototype, 'scrollHeight');
    Object.defineProperty(HTMLElement.prototype, 'scrollHeight', {
      configurable: true,
      get(this: HTMLElement) {
        const res = heightResolver(this);
        return res.scrollHeight ?? res.rectHeight;
      },
    });

    origFontsDesc = Object.getOwnPropertyDescriptor(document, 'fonts');
    const readyPromise = new Promise<void>((resolve) => {
      fontReadyResolve = resolve;
    });
    Object.defineProperty(document, 'fonts', {
      configurable: true,
      value: {
        ready: readyPromise,
        addEventListener: (_type: string, fn: EventListener) => {
          fontListeners.add(fn);
        },
        removeEventListener: (_type: string, fn: EventListener) => {
          fontListeners.delete(fn);
        },
      },
    });

    container = document.createElement('div');
    document.body.appendChild(container);
    root = createRoot(container);
  });

  afterEach(() => {
    act(() => {
      root.unmount();
    });
    container.remove();
    window.matchMedia = origMatchMedia;
    globalThis.ResizeObserver = origResizeObserver;
    window.requestAnimationFrame = origRaf;
    window.cancelAnimationFrame = origCancelRaf;
    Element.prototype.getBoundingClientRect = origGetBCR;
    if (origScrollHeightDesc) {
      Object.defineProperty(HTMLElement.prototype, 'scrollHeight', origScrollHeightDesc);
    }
    if (origFontsDesc) {
      Object.defineProperty(document, 'fonts', origFontsDesc);
    } else {
      delete (document as unknown as Record<string, unknown>).fonts;
    }
  });

  function renderViewport(props: {
    rows: DiffRow[];
    viewMode?: ViewMode;
    compareMode?: CompareMode;
  }) {
    act(() => {
      root.render(
        <StrictMode>
          <VirtualizedDiffViewport
            rows={props.rows}
            viewMode={props.viewMode ?? 'split'}
            compareMode={props.compareMode ?? 'full'}
            syncScroll={true}
            docAName="Asli.docx"
            docBName="Revisi.docx"
            activeRowId={null}
            searchQuery=""
            onSelectRow={() => {}}
            onResetFilters={() => {}}
          />
        </StrictMode>,
      );
    });
  }

  test('StrictMode double-mount flushes real height for long paragraphs (no huge empty gap)', () => {
    const longRow = createLongModifyRow(1132);
    const nextRow: DiffRow = {
      id: 1358,
      type: 'modify',
      changeIndex: 1,
      oldNumber: 1358,
      newNumber: 1360,
      oldBlock: { id: 1358, kind: 'paragraph', text: 'I - a memberikan nyanyian baru' },
      newBlock: { id: 1358, kind: 'paragraph', text: 'I - a memberikan nyanyian baru' },
    };

    heightResolver = (el) => {
      const rowEl = el.closest('[data-diff-row]');
      const rowId = rowEl?.getAttribute('data-diff-row');
      const side = rowEl?.getAttribute('data-diff-side');
      if (rowId === '1132') {
        return { rectHeight: side === 'left' ? 140 : 210 };
      }
      return { rectHeight: 38 };
    };

    renderViewport({ rows: [longRow, nextRow], viewMode: 'split', compareMode: 'full' });

    // Flush the RAF scheduled during StrictMode mount #2
    act(() => {
      flushAnimationFrames();
    });

    const leftLong = container.querySelector<HTMLElement>(
      '[data-diff-row="1132"][data-diff-side="left"]',
    );
    const rightLong = container.querySelector<HTMLElement>(
      '[data-diff-row="1132"][data-diff-side="right"]',
    );
    const leftNext = container.querySelector<HTMLElement>(
      '[data-diff-row="1358"][data-diff-side="left"]',
    );

    // Must snap to actual measured height (210 + 1px border = 211px), NOT stay stuck at ~340px estimate
    expect(leftLong?.style.height).toBe('211px');
    expect(rightLong?.style.height).toBe('211px');
    expect(leftNext?.style.transform).toBe('translateY(211px)');
  });

  test('aligns both split panes to include Spasi & Tab caption and ignores inflated scrollHeight', () => {
    const wsRow = createWhitespaceModifyRow(635);

    heightResolver = (el) => {
      const rowEl = el.closest('[data-diff-row]');
      const side = rowEl?.getAttribute('data-diff-side');
      if (side === 'left') {
        // Simulates Parnumation's huge invisible ink-box scrollHeight (190px) vs real CSS height (38px)
        return { rectHeight: 38, scrollHeight: 190 };
      }
      // Right side renders Spasi & Tab caption -> real CSS height 62px, huge scrollHeight 210px
      return { rectHeight: 62, scrollHeight: 210 };
    };

    renderViewport({ rows: [wsRow], viewMode: 'split', compareMode: 'full' });
    act(() => {
      flushAnimationFrames();
    });

    const leftRow = container.querySelector<HTMLElement>(
      '[data-diff-row="635"][data-diff-side="left"]',
    );
    const rightRow = container.querySelector<HTMLElement>(
      '[data-diff-row="635"][data-diff-side="right"]',
    );
    const wsCaption = container.querySelector('[data-testid="whitespace-change-note"]');

    expect(wsCaption?.textContent).toContain('Spasi & Tab:');
    // Exact border-box height (62 + 1 = 63px): never clipped at 48px AND never bloated to 210px
    expect(leftRow?.style.height).toBe('63px');
    expect(rightRow?.style.height).toBe('63px');
  });

  test('re-measures already-mounted rows when compareMode or filtered rows array changes', () => {
    const wsRow = createWhitespaceModifyRow(635);
    let currentRightHeight = 56;

    heightResolver = (el) => {
      const side = el.closest('[data-diff-row]')?.getAttribute('data-diff-side');
      return { rectHeight: side === 'left' ? 38 : currentRightHeight };
    };

    renderViewport({ rows: [wsRow], viewMode: 'split', compareMode: 'text' });
    act(() => {
      flushAnimationFrames();
    });

    let rightRow = container.querySelector<HTMLElement>(
      '[data-diff-row="635"][data-diff-side="right"]',
    );
    expect(rightRow?.style.height).toBe('57px');

    // Switch compareMode text -> full while row.id 635 stays mounted (e.g. Parnumation + style note added)
    currentRightHeight = 84;
    renderViewport({ rows: [wsRow], viewMode: 'split', compareMode: 'full' });
    act(() => {
      flushAnimationFrames();
    });

    rightRow = container.querySelector<HTMLElement>(
      '[data-diff-row="635"][data-diff-side="right"]',
    );
    expect(rightRow?.style.height).toBe('85px');

    // Switch rows to a new filtered array reference still containing row.id 635 with different height
    currentRightHeight = 64;
    renderViewport({ rows: [wsRow], viewMode: 'split', compareMode: 'full' });
    act(() => {
      flushAnimationFrames();
    });

    rightRow = container.querySelector<HTMLElement>(
      '[data-diff-row="635"][data-diff-side="right"]',
    );
    expect(rightRow?.style.height).toBe('65px');
  });

  test('re-measures automatically when custom fonts finish loading or ResizeObserver fires', async () => {
    const wsRow = createWhitespaceModifyRow(635);
    let currentRightHeight = 52;

    heightResolver = (el) => {
      const side = el.closest('[data-diff-row]')?.getAttribute('data-diff-side');
      return { rectHeight: side === 'left' ? 38 : currentRightHeight };
    };

    renderViewport({ rows: [wsRow], viewMode: 'split', compareMode: 'full' });
    act(() => {
      flushAnimationFrames();
    });

    expect(
      container.querySelector<HTMLElement>('[data-diff-row="635"][data-diff-side="right"]')?.style
        .height,
    ).toBe('53px');

    // Custom font finishes loading and increases natural height to 70px
    currentRightHeight = 70;
    await act(async () => {
      fontReadyResolve?.();
      fireFontsLoadingDone();
      await Promise.resolve();
    });
    act(() => {
      flushAnimationFrames();
    });
    expect(
      container.querySelector<HTMLElement>('[data-diff-row="635"][data-diff-side="right"]')?.style
        .height,
    ).toBe('71px');

    // User widens window / closes sidebar -> ResizeObserver fires and row shrinks to 58px
    currentRightHeight = 58;
    act(() => {
      triggerResizeObservers();
      flushAnimationFrames();
    });
    expect(
      container.querySelector<HTMLElement>('[data-diff-row="635"][data-diff-side="right"]')?.style
        .height,
    ).toBe('59px');
  });

  test('measures single-stream unified rows and survives split <-> unified transitions under StrictMode', () => {
    const row1 = createLongModifyRow(1);
    const row2 = createWhitespaceModifyRow(2);

    heightResolver = (el) => {
      const rowEl = el.closest('[data-diff-row]');
      const rowId = rowEl?.getAttribute('data-diff-row');
      const side = rowEl?.getAttribute('data-diff-side');
      if (side) {
        if (rowId === '1') return { rectHeight: side === 'left' ? 120 : 185 };
        return { rectHeight: side === 'left' ? 38 : 60 };
      }
      return { rectHeight: rowId === '1' ? 164 : 60 };
    };

    // Start in unified mode
    renderViewport({ rows: [row1, row2], viewMode: 'unified', compareMode: 'full' });
    act(() => {
      flushAnimationFrames();
    });

    expect(container.querySelector<HTMLElement>('[data-diff-row="1"]')?.style.transform).toBe(
      'translateY(0px)',
    );
    expect(container.querySelector<HTMLElement>('[data-diff-row="2"]')?.style.transform).toBe(
      'translateY(164px)',
    );

    // Switch to split mode -> must re-measure both panes accurately
    renderViewport({ rows: [row1, row2], viewMode: 'split', compareMode: 'full' });
    act(() => {
      flushAnimationFrames();
    });

    expect(
      container.querySelector<HTMLElement>('[data-diff-row="1"][data-diff-side="right"]')?.style
        .height,
    ).toBe('186px');
    expect(
      container.querySelector<HTMLElement>('[data-diff-row="2"][data-diff-side="right"]')?.style
        .transform,
    ).toBe('translateY(186px)');
  });

  test('highlights table row, cell, word, whitespace/tab, and style diffs in Split and Unified views', () => {
    const oldTable: DocBlock = {
      id: 0,
      kind: 'table',
      text: 'Kolom | Nilai | Catatan\nBiaya | Rp 100 | Normal\nIndent | \tTeks | Tetap\nHapus | Lama | X',
      tableRows: [
        ['Kolom', 'Nilai', 'Catatan'],
        ['Biaya', 'Rp 100', 'Normal'],
        ['Indent', '\tTeks', 'Tetap'],
        ['Hapus', 'Lama', 'X'],
      ],
      tableCellStyles: [
        [{ bold: true }, { bold: true }, { bold: true }],
        [{}, {}, { color: '#0F172A' }],
        [{}, {}, {}],
        [{}, {}, {}],
      ],
    };
    const newTable: DocBlock = {
      id: 0,
      kind: 'table',
      text: 'Kolom | Nilai | Catatan\nBiaya | Rp 250 | Normal\nIndent |    Teks | Tetap\nBaru | Tambah | Y',
      tableRows: [
        ['Kolom', 'Nilai', 'Catatan'],
        ['Biaya', 'Rp 250', 'Normal'],
        ['Indent', '   Teks', 'Tetap'],
        ['Hapus', 'Lama', 'X'],
        ['Baru', 'Tambah', 'Y'],
      ],
      tableCellStyles: [
        [{ bold: true }, { bold: true }, { bold: true }],
        [{}, {}, { bold: true, color: '#B91C1C' }],
        [{}, {}, {}],
        [{}, {}, {}],
        [{}, {}, {}],
      ],
    };

    const diff = computeDocumentDiff([oldTable], [newTable], {
      mode: 'full',
      ignoreWhitespace: false,
      ignoreCase: false,
      ignoreSoftHyphen: false,
    });

    // 1. Split View
    renderViewport({ rows: diff.rows, viewMode: 'split', compareMode: 'full' });
    act(() => {
      flushAnimationFrames();
    });

    const leftTable = container.querySelector('[data-diff-side="left"] [data-testid="diff-table"]');
    const rightTable = container.querySelector('[data-diff-side="right"] [data-testid="diff-table"]');
    expect(leftTable?.getAttribute('data-table-mode')).toBe('old');
    expect(rightTable?.getAttribute('data-table-mode')).toBe('new');

    // Word-level <del> on left and <ins> on right inside modified cell
    expect(leftTable?.querySelector('del')?.textContent).toContain('100');
    expect(rightTable?.querySelector('ins')?.textContent).toContain('250');

    // Tab vs space markers inside table cell
    expect(leftTable?.querySelector('[data-ws-marker="tab"]')?.textContent).toContain('→ Tab');
    expect(rightTable?.querySelectorAll('[data-ws-marker="space"]').length).toBe(3);
    expect(rightTable?.querySelector('[data-testid="table-cell-ws-note"]')?.textContent).toContain(
      'diganti spasi (1 tab → 3 spasi)',
    );

    // Style-only cell highlighted with Format note on right pane
    expect(rightTable?.querySelector('[data-table-cell-diff="style-only"]')).not.toBeNull();
    expect(rightTable?.querySelector('[data-testid="table-cell-style-note"]')?.textContent).toContain(
      'Tebal, Warna',
    );

    // Added row is ghost placeholder on left and emerald insert row on right
    expect(leftTable?.querySelector('[data-table-row-diff="insert"][data-table-row-ghost="true"]')).not.toBeNull();
    expect(rightTable?.querySelector('[data-table-row-diff="insert"]')?.textContent).toContain('Tambah');

    // Summary shown on right pane
    expect(container.querySelector('[data-testid="table-diff-summary"]')?.textContent).toContain(
      '1 baris ditambah',
    );

    // 2. Unified View
    renderViewport({ rows: diff.rows, viewMode: 'unified', compareMode: 'full' });
    act(() => {
      flushAnimationFrames();
    });

    const unifiedTable = container.querySelector('[data-testid="diff-table"]');
    expect(unifiedTable?.getAttribute('data-table-mode')).toBe('unified');
    expect(unifiedTable?.querySelector('del')?.textContent).toContain('100');
    expect(unifiedTable?.querySelector('ins')?.textContent).toContain('250');
    expect(unifiedTable?.querySelector('[data-ws-marker="tab"]')).not.toBeNull();
    expect(unifiedTable?.querySelector('[data-table-cell-diff="style-only"]')).not.toBeNull();
    expect(unifiedTable?.querySelector('[data-table-row-diff="insert"]')?.textContent).toContain(
      'Tambah',
    );
  });

  test('shows loading skeleton placeholder until first height measurement flush settles', () => {
    const longRow = createLongModifyRow(900);
    heightResolver = () => ({ rectHeight: 120 });

    renderViewport({ rows: [longRow], viewMode: 'split', compareMode: 'full' });

    // Before the first RAF measurement flush, skeleton placeholder shields unmeasured rows
    expect(container.querySelector('[data-testid="diff-rows-loading-skeleton"]')).not.toBeNull();
    expect(
      container.querySelector('[data-testid="pane-scroll-left"]')?.className,
    ).toContain('opacity-0');

    // After measurement flush settles, skeleton disappears and rows reveal cleanly
    act(() => {
      flushAnimationFrames();
    });

    expect(container.querySelector('[data-testid="diff-rows-loading-skeleton"]')).toBeNull();
    expect(
      container.querySelector('[data-testid="pane-scroll-left"]')?.className,
    ).toContain('opacity-100');
  });
});
