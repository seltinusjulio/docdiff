import type { DiffRow } from '../types/diff';

export interface SearchMatchSummary {
  /** Indices within the provided `rows` array that contain at least one match */
  matchingRowIndices: number[];
  /** Total case-insensitive text occurrences across both sides of matching rows */
  totalOccurrences: number;
}

function countOccurrences(text: string, lowerQuery: string): number {
  if (!text || !lowerQuery) return 0;
  const hay = text.toLowerCase();
  let count = 0;
  let pos = 0;
  while (true) {
    const idx = hay.indexOf(lowerQuery, pos);
    if (idx === -1) break;
    count++;
    pos = idx + lowerQuery.length;
  }
  return count;
}

/**
 * Finds all matching row indices and total term occurrences within a list of DiffRows.
 */
export function findSearchMatches(rows: DiffRow[], query: string): SearchMatchSummary {
  const lowerQuery = query.trim().toLowerCase();
  if (!lowerQuery) {
    return { matchingRowIndices: [], totalOccurrences: 0 };
  }

  const matchingRowIndices: number[] = [];
  let totalOccurrences = 0;

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const oldHits = row.oldBlock ? countOccurrences(row.oldBlock.text, lowerQuery) : 0;
    const newHits =
      row.type === 'equal'
        ? 0
        : row.newBlock
          ? countOccurrences(row.newBlock.text, lowerQuery)
          : 0;
    const rowHits = oldHits + newHits;

    if (rowHits > 0) {
      matchingRowIndices.push(i);
      totalOccurrences += rowHits;
    }
  }

  return { matchingRowIndices, totalOccurrences };
}

/**
 * Circularly steps the active search match index (wraps around ends cleanly).
 */
export function stepSearchMatchIndex(current: number, delta: number, total: number): number {
  if (total <= 0) return -1;
  if (current < 0) return delta >= 0 ? 0 : total - 1;
  return (((current + delta) % total) + total) % total;
}
