/**
 * Pure page-stepper navigation helpers shared by PDF Visual and DOCX Print viewports.
 * Ensures Prev/Next page buttons navigate strictly across changed pages when
 * "Hanya halaman berubah" / "Halaman Berubah" filtering is active.
 */

export interface MeasuredPageDiffEntry {
  hasDiff: boolean;
  regions: number;
}

/**
 * Builds the sorted ascending list of navigable page numbers for PDF visual comparison.
 * When `onlyChangedPages` is true, omits every page already measured as identical.
 */
export function buildPdfNavigablePages(
  totalPages: number,
  onlyChangedPages: boolean,
  pageDiffMap: Record<number, MeasuredPageDiffEntry | undefined>,
): number[] {
  const list: number[] = [];
  for (let p = 1; p <= totalPages; p++) {
    if (onlyChangedPages) {
      const measured = pageDiffMap[p];
      if (measured && !measured.hasDiff) continue;
    }
    list.push(p);
  }
  return list;
}

/**
 * Resolves the effective current page from a sorted ascending list of navigable pages.
 * Keeps `currentPage` if it is still navigable; otherwise snaps to the nearest following
 * navigable page (or the last navigable page if none follow). Returns 0 when empty.
 */
export function resolveActiveNavigablePage(
  currentPage: number,
  navigablePages: readonly number[],
): number {
  if (navigablePages.length === 0) return 0;
  if (navigablePages.includes(currentPage)) return currentPage;
  const next = navigablePages.find((p) => p > currentPage);
  if (next !== undefined) return next;
  return navigablePages[navigablePages.length - 1];
}

/**
 * Finds the next (`direction = 1`) or previous (`direction = -1`) navigable page
 * strictly after/before `currentPage` within the sorted ascending `navigablePages`.
 * Returns `null` when already at or beyond the boundary.
 */
export function getAdjacentNavigablePage(
  currentPage: number,
  navigablePages: readonly number[],
  direction: -1 | 1,
): number | null {
  if (navigablePages.length === 0) return null;
  if (direction === 1) {
    for (let i = 0; i < navigablePages.length; i++) {
      if (navigablePages[i] > currentPage) return navigablePages[i];
    }
    return null;
  }
  for (let i = navigablePages.length - 1; i >= 0; i--) {
    if (navigablePages[i] < currentPage) return navigablePages[i];
  }
  return null;
}
