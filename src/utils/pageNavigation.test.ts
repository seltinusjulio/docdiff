import { describe, expect, it } from 'vitest';
import {
  buildPdfNavigablePages,
  getAdjacentNavigablePage,
  resolveActiveNavigablePage,
} from './pageNavigation';

describe('pageNavigation', () => {
  it('buildPdfNavigablePages returns all pages when onlyChangedPages is false', () => {
    const pages = buildPdfNavigablePages(5, false, {
      1: { hasDiff: true, regions: 2 },
      2: { hasDiff: false, regions: 0 },
      3: { hasDiff: false, regions: 0 },
      4: { hasDiff: true, regions: 1 },
    });
    expect(pages).toEqual([1, 2, 3, 4, 5]);
  });

  it('buildPdfNavigablePages excludes measured identical pages when onlyChangedPages is true', () => {
    const pages = buildPdfNavigablePages(5, true, {
      1: { hasDiff: true, regions: 2 },
      2: { hasDiff: false, regions: 0 },
      3: { hasDiff: false, regions: 0 },
      4: { hasDiff: true, regions: 1 },
      5: { hasDiff: false, regions: 0 },
    });
    expect(pages).toEqual([1, 4]);
  });

  it('getAdjacentNavigablePage skips identical pages and jumps directly to next/previous changed page', () => {
    const changedPages = [2, 5, 9];
    // On first changed page (2): prev is null, next jumps to 5
    expect(getAdjacentNavigablePage(2, changedPages, -1)).toBeNull();
    expect(getAdjacentNavigablePage(2, changedPages, 1)).toBe(5);

    // On middle changed page (5): prev jumps to 2, next jumps to 9
    expect(getAdjacentNavigablePage(5, changedPages, -1)).toBe(2);
    expect(getAdjacentNavigablePage(5, changedPages, 1)).toBe(9);

    // On last changed page (9): prev jumps to 5, next is null
    expect(getAdjacentNavigablePage(9, changedPages, -1)).toBe(5);
    expect(getAdjacentNavigablePage(9, changedPages, 1)).toBeNull();
  });

  it('resolveActiveNavigablePage keeps visible page or snaps to nearest upcoming changed page', () => {
    const changedPages = [2, 5, 9];
    expect(resolveActiveNavigablePage(5, changedPages)).toBe(5);
    expect(resolveActiveNavigablePage(1, changedPages)).toBe(2);
    expect(resolveActiveNavigablePage(3, changedPages)).toBe(5);
    expect(resolveActiveNavigablePage(10, changedPages)).toBe(9);
    expect(resolveActiveNavigablePage(1, [])).toBe(0);
  });
});
