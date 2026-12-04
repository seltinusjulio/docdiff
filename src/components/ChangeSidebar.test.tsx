// @vitest-environment jsdom
import { act, useState } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { computeDocumentDiff } from '../engine/diffAlgorithm';
import type { DiffOptions, DiffResult, DocBlock } from '../types/diff';
import { ChangeSidebar } from './ChangeSidebar';

declare global {
  var IS_REACT_ACT_ENVIRONMENT: boolean | undefined;
}

const DEFAULT_OPTS: DiffOptions = {
  mode: 'full',
  ignoreWhitespace: false,
  ignoreCase: false,
  ignoreSoftHyphen: false,
};

function makeBlocks(texts: string[]): DocBlock[] {
  return texts.map((text, idx) => ({
    id: idx,
    kind: 'paragraph',
    text,
  }));
}

describe('ChangeSidebar statistics & collapsible behavior', () => {
  let container: HTMLDivElement;
  let root: Root;

  beforeEach(() => {
    globalThis.IS_REACT_ACT_ENVIRONMENT = true;
    container = document.createElement('div');
    document.body.appendChild(container);
    root = createRoot(container);
  });

  afterEach(() => {
    act(() => {
      root.unmount();
    });
    container.remove();
  });

  test('computes and displays paragraphs changed, additions vs removals, and character/word count differences', () => {
    const oldBlocks = makeBlocks([
      'Paragraf tetap sama.',
      'Harga lama 100 ribu.',
      'Klausul lama yang dicabut.',
      'Penutup kontrak.',
    ]);
    const newBlocks = makeBlocks([
      'Paragraf tetap sama.',
      'Harga baru 250000 rupiah.',
      'Penutup kontrak.',
      'Lampiran tambahan terbaru untuk versi revisi.',
    ]);

    const diff = computeDocumentDiff(oldBlocks, newBlocks, DEFAULT_OPTS);

    expect(diff.stats.totalChanges).toBe(3); // 1 modify, 1 delete, 1 insert
    expect(diff.stats.addedCount).toBe(1);
    expect(diff.stats.removedCount).toBe(1);
    expect(diff.stats.modifiedCount).toBe(1);
    expect(diff.stats.charDiffDelta).toBe(diff.stats.newCharCount - diff.stats.oldCharCount);
    expect(diff.stats.charsAdded).toBeGreaterThan(0);
    expect(diff.stats.charsRemoved).toBeGreaterThan(0);
    expect(diff.stats.wordDiffDelta).toBe(diff.stats.newWordCount - diff.stats.oldWordCount);

    act(() => {
      root.render(
        <ChangeSidebar
          diff={diff}
          activeChangeIndex={0}
          options={DEFAULT_OPTS}
          onChangeOptions={() => {}}
          onSelectChange={() => {}}
          desktopCollapsed={false}
          onToggleDesktopCollapse={() => {}}
          mobileOpen={false}
          onCloseMobile={() => {}}
        />,
      );
    });

    expect(container.querySelector('[data-testid="stat-paragraphs-changed"]')?.textContent).toContain(
      '3',
    );
    expect(container.querySelector('[data-testid="stat-added-count"]')?.textContent).toBe('+1');
    expect(container.querySelector('[data-testid="stat-removed-count"]')?.textContent).toBe('−1');
    expect(container.querySelector('[data-testid="stat-modified-count"]')?.textContent).toBe('~1');
    expect(container.querySelector('[data-testid="stat-char-delta"]')?.textContent).toBe(
      `+${diff.stats.charDiffDelta}`,
    );
    expect(container.querySelector('[data-testid="stat-char-add-remove"]')?.textContent).toContain(
      `+${diff.stats.charsAdded}`,
    );
    expect(container.querySelector('[data-testid="stat-char-add-remove"]')?.textContent).toContain(
      `−${diff.stats.charsRemoved}`,
    );
  });

  test('collapses and expands both the Statistik section and the desktop sidebar panel', () => {
    const blocks = makeBlocks(['Kalimat awal', 'Kalimat kedua']);
    const diff: DiffResult = computeDocumentDiff(blocks, makeBlocks(['Kalimat awal', 'Kalimat berubah']), DEFAULT_OPTS);

    function Harness() {
      const [collapsed, setCollapsed] = useState(false);
      return (
        <div>
          <button
            type="button"
            data-testid="external-expand-btn"
            onClick={() => setCollapsed(false)}
          >
            Expand
          </button>
          <ChangeSidebar
            diff={diff}
            activeChangeIndex={0}
            options={DEFAULT_OPTS}
            onChangeOptions={() => {}}
            onSelectChange={() => {}}
            desktopCollapsed={collapsed}
            onToggleDesktopCollapse={() => setCollapsed((v) => !v)}
            mobileOpen={false}
            onCloseMobile={() => {}}
          />
        </div>
      );
    }

    act(() => {
      root.render(<Harness />);
    });

    // Initially sidebar and statistics body are both expanded
    expect(container.querySelector('[data-testid="desktop-summary-sidebar"]')).not.toBeNull();
    expect(container.querySelector('#ringkasan-statistik-body')).not.toBeNull();

    // Collapse the Statistik section inside the sidebar
    const statsToggle = container.querySelector('button[aria-controls="ringkasan-statistik-body"]') as HTMLButtonElement;
    expect(statsToggle).not.toBeNull();
    expect(statsToggle.getAttribute('aria-expanded')).toBe('true');

    act(() => {
      statsToggle.click();
    });

    expect(statsToggle.getAttribute('aria-expanded')).toBe('false');
    expect(container.querySelector('#ringkasan-statistik-body')).toBeNull();

    // Expand Statistik back
    act(() => {
      statsToggle.click();
    });
    expect(container.querySelector('#ringkasan-statistik-body')).not.toBeNull();

    // Collapse the entire desktop sidebar via its header collapse button
    const sidebarCollapseBtn = container.querySelector(
      'button[aria-label="Ciutkan panel ringkasan"]',
    ) as HTMLButtonElement;
    expect(sidebarCollapseBtn).not.toBeNull();

    act(() => {
      sidebarCollapseBtn.click();
    });
    expect(container.querySelector('[data-testid="desktop-summary-sidebar"]')).toBeNull();

    // Expand desktop sidebar again
    const expandBtn = container.querySelector('[data-testid="external-expand-btn"]') as HTMLButtonElement;
    act(() => {
      expandBtn.click();
    });
    expect(container.querySelector('[data-testid="desktop-summary-sidebar"]')).not.toBeNull();
  });
});
