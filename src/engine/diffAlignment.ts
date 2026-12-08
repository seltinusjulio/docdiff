import type { DocBlock } from '../types/diff';

export interface RawOp {
  type: 'equal' | 'delete' | 'insert';
  oldIdx: number;
  newIdx: number;
}

export interface AlignedHunkOp {
  type: 'equal' | 'modify' | 'delete' | 'insert';
  oldIdx: number;
  newIdx: number;
}

const SOFT_HYPHEN_BREAK_RE = /\u00AD[ \t]*\r?\n[ \t]*/g;
const SOFT_HYPHEN_RE = /\u00AD/g;

function stripSoftHyphensLocal(text: string): string {
  return text.replace(SOFT_HYPHEN_BREAK_RE, '').replace(SOFT_HYPHEN_RE, '');
}

interface TokenSignature {
  words: Map<string, number>;
  wordCount: number;
  charLen: number;
  normLower: string;
  bigrams: Map<string, number> | null;
  bigramCount: number;
}

function buildTokenSignature(text: string): TokenSignature {
  const cleaned = stripSoftHyphensLocal(text).toLowerCase().trim();
  const words = new Map<string, number>();
  const tokens = cleaned.match(/[\p{L}\p{N}]+/gu);
  let wordCount = 0;
  if (tokens) {
    wordCount = tokens.length;
    for (const w of tokens) {
      words.set(w, (words.get(w) ?? 0) + 1);
    }
  }
  return {
    words,
    wordCount,
    charLen: cleaned.length,
    normLower: cleaned,
    bigrams: null,
    bigramCount: 0,
  };
}

function ensureNgrams(sig: TokenSignature): void {
  if (sig.bigrams !== null) return;
  const map = new Map<string, number>();
  const s = sig.normLower.replace(/\s+/g, ' ');
  const n = s.length >= 4 ? 3 : 2;
  if (s.length < n) {
    if (s.length > 0) {
      map.set(s, 1);
      sig.bigramCount = 1;
    }
    sig.bigrams = map;
    return;
  }
  const count = s.length - n + 1;
  for (let i = 0; i < count; i++) {
    const ng = s.slice(i, i + n);
    map.set(ng, (map.get(ng) ?? 0) + 1);
  }
  sig.bigrams = map;
  sig.bigramCount = count;
}

function multisetDice(
  mapA: Map<string, number>,
  lenA: number,
  mapB: Map<string, number>,
  lenB: number,
): number {
  if (lenA === 0 && lenB === 0) return 1;
  if (lenA === 0 || lenB === 0) return 0;
  const [small, large] = mapA.size <= mapB.size ? [mapA, mapB] : [mapB, mapA];
  let overlap = 0;
  for (const [key, cntA] of small) {
    const cntB = large.get(key);
    if (cntB !== undefined) {
      overlap += cntA < cntB ? cntA : cntB;
    }
  }
  return (2 * overlap) / (lenA + lenB);
}

/**
 * Computes multiset Dice-Sorensen word similarity between two pre-tokenized blocks,
 * with a character trigram fallback strictly for short 1-2 word headings, codes, or single-word typos.
 */
function signatureSimilarity(a: TokenSignature, b: TokenSignature): number {
  if (a.charLen === 0 && b.charLen === 0) return 1;
  if (a.charLen === 0 || b.charLen === 0) return 0;
  if (a.normLower === b.normLower) return 1;

  // Quick length-ratio prune when neither side is short
  const minLen = Math.min(a.charLen, b.charLen);
  const maxLen = Math.max(a.charLen, b.charLen);
  if (maxLen > 40 && minLen / maxLen < 0.14) {
    return 0;
  }

  const wordSim = multisetDice(a.words, a.wordCount, b.words, b.wordCount);
  if (a.wordCount <= 2 && b.wordCount <= 2 && maxLen <= 60) {
    ensureNgrams(a);
    ensureNgrams(b);
    const ngSim = multisetDice(a.bigrams!, a.bigramCount, b.bigrams!, b.bigramCount);
    return Math.max(wordSim, ngSim * 0.92);
  }
  return wordSim;
}

export function computeBlockTextSimilarity(textA: string, textB: string): number {
  return signatureSimilarity(buildTokenSignature(textA), buildTokenSignature(textB));
}

/**
 * Histogram-style low-frequency anchor finder for ranges where strict Patience Diff
 * (frequency === 1) finds no unique anchors (e.g., repeated liturgical responses,
 * duplicated boilerplate sections, or multi-thousand-paragraph documents).
 * Uses character-length-weighted LIS so distinctive paragraphs always beat tiny boilerplate.
 */
export function findHistogramAnchors(
  oldKeys: string[],
  newKeys: string[],
  oldHashes: Uint32Array,
  newHashes: Uint32Array,
  aStart: number,
  aEnd: number,
  bStart: number,
  bEnd: number,
): Array<[number, number]> {
  const n = aEnd - aStart;
  const m = bEnd - bStart;
  if (n === 0 || m === 0) return [];

  const MAX_FREQ = 64;
  const oldPosMap = new Map<number, number[]>();
  for (let i = aStart; i < aEnd; i++) {
    const h = oldHashes[i];
    const list = oldPosMap.get(h);
    if (list) {
      if (list.length <= MAX_FREQ) list.push(i);
    } else {
      oldPosMap.set(h, [i]);
    }
  }

  const newPosMap = new Map<number, number[]>();
  for (let j = bStart; j < bEnd; j++) {
    const h = newHashes[j];
    const list = newPosMap.get(h);
    if (list) {
      if (list.length <= MAX_FREQ) list.push(j);
    } else {
      newPosMap.set(h, [j]);
    }
  }

  let minCombinedFreq = Infinity;
  const sharedHashes: number[] = [];

  for (const [h, aList] of oldPosMap) {
    if (aList.length > MAX_FREQ) continue;
    const bList = newPosMap.get(h);
    if (!bList || bList.length > MAX_FREQ) continue;
    const combined = aList.length + bList.length;
    if (combined < minCombinedFreq) {
      minCombinedFreq = combined;
    }
    sharedHashes.push(h);
  }

  if (sharedHashes.length === 0) return [];

  // Prefer the lowest-frequency bucket (with slight headroom to capture rich context)
  const freqLimit = Math.min(minCombinedFreq + 2, 16);
  const candidates: Array<[number, number, number]> = []; // [oldPos, newPos, weight]

  for (const h of sharedHashes) {
    const aList = oldPosMap.get(h)!;
    const bList = newPosMap.get(h)!;
    if (aList.length + bList.length > freqLimit) continue;

    // Group by exact key string to guard against 32-bit FNV hash collisions
    const byKeyA = new Map<string, number[]>();
    for (const pos of aList) {
      const k = oldKeys[pos];
      const arr = byKeyA.get(k);
      if (arr) arr.push(pos);
      else byKeyA.set(k, [pos]);
    }
    const byKeyB = new Map<string, number[]>();
    for (const pos of bList) {
      const k = newKeys[pos];
      const arr = byKeyB.get(k);
      if (arr) arr.push(pos);
      else byKeyB.set(k, [pos]);
    }

    for (const [key, pa] of byKeyA) {
      const pb = byKeyB.get(key);
      if (!pb || pb.length === 0) continue;
      const weight = Math.max(1, key.length) + 4;

      if (pa.length === pb.length) {
        for (let k = 0; k < pa.length; k++) {
          candidates.push([pa[k], pb[k], weight]);
        }
      } else if (pa.length < pb.length) {
        // Match each occurrence in A to its closest monotonic relative occurrence in B
        let minJIdx = 0;
        for (let k = 0; k < pa.length; k++) {
          const targetRel = (pa[k] - aStart) / n;
          const maxJIdx = pb.length - (pa.length - k);
          let bestJ = minJIdx;
          let bestDist = Infinity;
          for (let jIdx = minJIdx; jIdx <= maxJIdx; jIdx++) {
            const dist = Math.abs((pb[jIdx] - bStart) / m - targetRel);
            if (dist < bestDist) {
              bestDist = dist;
              bestJ = jIdx;
            }
          }
          candidates.push([pa[k], pb[bestJ], weight]);
          minJIdx = bestJ + 1;
        }
      } else {
        // Match each occurrence in B to its closest monotonic relative occurrence in A
        let minIIdx = 0;
        for (let k = 0; k < pb.length; k++) {
          const targetRel = (pb[k] - bStart) / m;
          const maxIIdx = pa.length - (pb.length - k);
          let bestI = minIIdx;
          let bestDist = Infinity;
          for (let iIdx = minIIdx; iIdx <= maxIIdx; iIdx++) {
            const dist = Math.abs((pa[iIdx] - aStart) / n - targetRel);
            if (dist < bestDist) {
              bestDist = dist;
              bestI = iIdx;
            }
          }
          candidates.push([pa[bestI], pb[k], weight]);
          minIIdx = bestI + 1;
        }
      }
    }
  }

  if (candidates.length === 0) return [];

  candidates.sort((x, y) => (x[0] !== y[0] ? x[0] - y[0] : x[1] - y[1]));

  // Character-weighted LIS when candidate count is moderate; O(K log K) unweighted LIS otherwise
  if (candidates.length <= 400) {
    const kLen = candidates.length;
    const bestW = new Float64Array(kLen);
    const prev = new Int32Array(kLen).fill(-1);
    let globalBestIdx = 0;

    for (let i = 0; i < kLen; i++) {
      let best = candidates[i][2];
      let bestP = -1;
      const ai = candidates[i][0];
      const bi = candidates[i][1];
      for (let j = 0; j < i; j++) {
        if (candidates[j][0] < ai && candidates[j][1] < bi) {
          const cand = bestW[j] + candidates[i][2];
          if (cand > best) {
            best = cand;
            bestP = j;
          }
        }
      }
      bestW[i] = best;
      prev[i] = bestP;
      if (best > bestW[globalBestIdx]) {
        globalBestIdx = i;
      }
    }

    const lis: Array<[number, number]> = [];
    let cur = globalBestIdx;
    while (cur !== -1) {
      lis.push([candidates[cur][0], candidates[cur][1]]);
      cur = prev[cur];
    }
    lis.reverse();
    return lis;
  }

  // O(K log K) fallback for very large candidate sets
  const tails: number[] = [];
  const prev = new Int32Array(candidates.length).fill(-1);
  for (let i = 0; i < candidates.length; i++) {
    const target = candidates[i][1];
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (candidates[tails[mid]][1] < target) lo = mid + 1;
      else hi = mid;
    }
    if (lo > 0) prev[i] = tails[lo - 1];
    tails[lo] = i;
  }
  const lis: Array<[number, number]> = [];
  let cur = tails[tails.length - 1];
  while (cur !== -1) {
    lis.push([candidates[cur][0], candidates[cur][1]]);
    cur = prev[cur];
  }
  lis.reverse();
  return lis;
}

interface MiddleSnake {
  x: number;
  y: number;
  u: number;
  v: number;
}

/**
 * Myers (1986) linear-space middle-snake finder with a bounded edit budget (`maxD`)
 * so huge unanchored ranges never hit O(N*M) memory blowups or silently drop identical lines.
 */
export function findMyersMiddleSnake(
  oldKeys: string[],
  newKeys: string[],
  oldHashes: Uint32Array,
  newHashes: Uint32Array,
  aStart: number,
  aEnd: number,
  bStart: number,
  bEnd: number,
  maxD = 1024,
): MiddleSnake | null {
  const n = aEnd - aStart;
  const m = bEnd - bStart;
  const delta = n - m;
  const odd = (delta & 1) !== 0;
  const limit = Math.min(Math.ceil((n + m) / 2), maxD);
  const offset = limit + 1;
  const size = 2 * offset + 1;
  const vf = new Int32Array(size);
  const vb = new Int32Array(size);
  vf.fill(-1);
  vb.fill(-1);
  vf[offset + 1] = 0;
  vb[offset + 1] = 0;

  let k1start = 0;
  let k1end = 0;
  let k2start = 0;
  let k2end = 0;

  for (let d = 0; d <= limit; d++) {
    // Forward search
    for (let k = -d + k1start; k <= d - k1end; k += 2) {
      let x: number;
      if (k === -d || (k !== d && vf[offset + k - 1] < vf[offset + k + 1])) {
        x = vf[offset + k + 1];
      } else {
        x = vf[offset + k - 1] + 1;
      }
      let y = x - k;
      const startX = x;
      const startY = y;
      while (
        x < n &&
        y < m &&
        oldHashes[aStart + x] === newHashes[bStart + y] &&
        oldKeys[aStart + x] === newKeys[bStart + y]
      ) {
        x++;
        y++;
      }
      vf[offset + k] = x;

      if (x > n) {
        k1end += 2;
      } else if (y > m) {
        k1start += 2;
      } else if (odd) {
        const revK = delta - k;
        if (revK >= -(d - 1) && revK <= d - 1) {
          const backX = vb[offset + revK];
          if (backX !== -1 && backX <= n && backX - revK <= m && x + backX >= n) {
            return { x: startX, y: startY, u: x, v: y };
          }
        }
      }
    }

    // Backward search
    for (let k = -d + k2start; k <= d - k2end; k += 2) {
      let x: number;
      if (k === -d || (k !== d && vb[offset + k - 1] < vb[offset + k + 1])) {
        x = vb[offset + k + 1];
      } else {
        x = vb[offset + k - 1] + 1;
      }
      let y = x - k;
      const endU = n - x;
      const endV = m - y;
      while (
        x < n &&
        y < m &&
        oldHashes[aEnd - 1 - x] === newHashes[bEnd - 1 - y] &&
        oldKeys[aEnd - 1 - x] === newKeys[bEnd - 1 - y]
      ) {
        x++;
        y++;
      }
      vb[offset + k] = x;

      if (x > n) {
        k2end += 2;
      } else if (y > m) {
        k2start += 2;
      } else if (!odd) {
        const fwdK = delta - k;
        if (fwdK >= -d && fwdK <= d) {
          const fwdX = vf[offset + fwdK];
          if (fwdX !== -1 && fwdX <= n && fwdX - fwdK <= m && fwdX + x >= n) {
            return { x: n - x, y: m - y, u: endU, v: endV };
          }
        }
      }
    }
  }

  return null;
}

interface OpSegmentHunk {
  kind: 'hunk';
  dels: number[];
  ins: number[];
}

interface OpSegmentEqual {
  kind: 'equal';
  pairs: Array<[number, number]>;
}

type OpSegment = OpSegmentHunk | OpSegmentEqual;

function opsToSegments(ops: RawOp[]): OpSegment[] {
  const segs: OpSegment[] = [];
  let i = 0;
  while (i < ops.length) {
    if (ops[i].type === 'equal') {
      const pairs: Array<[number, number]> = [];
      while (i < ops.length && ops[i].type === 'equal') {
        pairs.push([ops[i].oldIdx, ops[i].newIdx]);
        i++;
      }
      segs.push({ kind: 'equal', pairs });
    } else {
      const dels: number[] = [];
      const ins: number[] = [];
      while (i < ops.length && ops[i].type !== 'equal') {
        if (ops[i].type === 'delete') dels.push(ops[i].oldIdx);
        else ins.push(ops[i].newIdx);
        i++;
      }
      segs.push({ kind: 'hunk', dels, ins });
    }
  }
  return segs;
}

function segmentsToOps(segs: OpSegment[]): RawOp[] {
  const out: RawOp[] = [];
  for (const seg of segs) {
    if (seg.kind === 'equal') {
      for (const [a, b] of seg.pairs) {
        out.push({ type: 'equal', oldIdx: a, newIdx: b });
      }
    } else {
      for (const a of seg.dels) {
        out.push({ type: 'delete', oldIdx: a, newIdx: -1 });
      }
      for (const b of seg.ins) {
        out.push({ type: 'insert', oldIdx: -1, newIdx: b });
      }
    }
  }
  return out;
}

/**
 * Character-weighted re-anchoring pass on raw diff operations.
 * Fixes false splits where Myers arbitrarily keeps a tiny boilerplate line (e.g. "U. Amin."
 * or a short heading) as `equal` while splitting a much longer identical or near-identical
 * paragraph into an `insert` before the island and a `delete` after it (or vice versa).
 * Strictly preserves monotonic oldIdx and newIdx ordering.
 */
export function refineRawOps(
  rawOps: RawOp[],
  oldKeys: string[],
  newKeys: string[],
  maxIslandLen = 4,
): RawOp[] {
  if (rawOps.length < 3) return rawOps;

  let ops = rawOps;
  const SCAN_WINDOW = 24;

  for (let pass = 0; pass < 4; pass++) {
    const segs = opsToSegments(ops);
    if (segs.length < 3) break;

    let changed = false;
    const nextOps: RawOp[] = [];
    let idx = 0;

    while (idx < segs.length) {
      const s0 = segs[idx];
      const s1 = idx + 1 < segs.length ? segs[idx + 1] : null;
      const s2 = idx + 2 < segs.length ? segs[idx + 2] : null;

      if (
        s0.kind === 'hunk' &&
        s1?.kind === 'equal' &&
        s2?.kind === 'hunk' &&
        s1.pairs.length >= 1 &&
        s1.pairs.length <= maxIslandLen
      ) {
        let islandChars = 0;
        for (const [ea] of s1.pairs) {
          islandChars += Math.max(1, oldKeys[ea].length);
        }

        type BridgeCandidate = {
          direction: 'ins1-del2' | 'del1-ins2';
          h1Pos: number;
          h2Pos: number;
          isExact: boolean;
          gain: number;
        };

        let best: BridgeCandidate | null = null;

        // Direction 1: s0.ins[h1Pos] matches s2.dels[h2Pos]
        if (s0.ins.length > 0 && s2.dels.length > 0) {
          const insStart = Math.max(0, s0.ins.length - SCAN_WINDOW);
          const delEnd = Math.min(s2.dels.length, SCAN_WINDOW);

          // Exact match lookup first (O(W))
          const delByKey = new Map<string, number>();
          for (let d = 0; d < delEnd; d++) {
            const k = oldKeys[s2.dels[d]];
            if (!delByKey.has(k)) delByKey.set(k, d);
          }

          for (let p = s0.ins.length - 1; p >= insStart; p--) {
            const keyB = newKeys[s0.ins[p]];
            const matchD = delByKey.get(keyB);
            if (matchD !== undefined) {
              const matchChars = Math.max(1, keyB.length);
              const gain = matchChars - islandChars;
              if (gain > 0 && (!best || gain > best.gain)) {
                best = {
                  direction: 'ins1-del2',
                  h1Pos: p,
                  h2Pos: matchD,
                  isExact: true,
                  gain,
                };
              }
            }
          }

          // High-similarity near-match check if no exact bridge beat the island
          if (!best) {
            const insNearStart = Math.max(0, s0.ins.length - 8);
            const delNearEnd = Math.min(s2.dels.length, 8);
            for (let p = s0.ins.length - 1; p >= insNearStart; p--) {
              const keyB = newKeys[s0.ins[p]];
              if (keyB.length <= islandChars * 1.25) continue;
              const sigB = buildTokenSignature(keyB);
              for (let d = 0; d < delNearEnd; d++) {
                const keyA = oldKeys[s2.dels[d]];
                if (keyA.length <= islandChars * 1.25) continue;
                const sim = signatureSimilarity(buildTokenSignature(keyA), sigB);
                if (sim >= 0.8) {
                  const effChars = Math.min(keyA.length, keyB.length) * sim;
                  const gain = effChars - islandChars * 1.25;
                  if (gain > 0 && (!best || gain > best.gain)) {
                    best = {
                      direction: 'ins1-del2',
                      h1Pos: p,
                      h2Pos: d,
                      isExact: false,
                      gain,
                    };
                  }
                }
              }
            }
          }
        }

        // Direction 2: s0.dels[h1Pos] matches s2.ins[h2Pos]
        if (s0.dels.length > 0 && s2.ins.length > 0) {
          const delStart = Math.max(0, s0.dels.length - SCAN_WINDOW);
          const insEnd = Math.min(s2.ins.length, SCAN_WINDOW);

          const insByKey = new Map<string, number>();
          for (let q = 0; q < insEnd; q++) {
            const k = newKeys[s2.ins[q]];
            if (!insByKey.has(k)) insByKey.set(k, q);
          }

          for (let p = s0.dels.length - 1; p >= delStart; p--) {
            const keyA = oldKeys[s0.dels[p]];
            const matchQ = insByKey.get(keyA);
            if (matchQ !== undefined) {
              const matchChars = Math.max(1, keyA.length);
              const gain = matchChars - islandChars;
              if (gain > 0 && (!best || gain > best.gain)) {
                best = {
                  direction: 'del1-ins2',
                  h1Pos: p,
                  h2Pos: matchQ,
                  isExact: true,
                  gain,
                };
              }
            }
          }

          if (!best) {
            const delNearStart = Math.max(0, s0.dels.length - 8);
            const insNearEnd = Math.min(s2.ins.length, 8);
            for (let p = s0.dels.length - 1; p >= delNearStart; p--) {
              const keyA = oldKeys[s0.dels[p]];
              if (keyA.length <= islandChars * 1.25) continue;
              const sigA = buildTokenSignature(keyA);
              for (let q = 0; q < insNearEnd; q++) {
                const keyB = newKeys[s2.ins[q]];
                if (keyB.length <= islandChars * 1.25) continue;
                const sim = signatureSimilarity(sigA, buildTokenSignature(keyB));
                if (sim >= 0.8) {
                  const effChars = Math.min(keyA.length, keyB.length) * sim;
                  const gain = effChars - islandChars * 1.25;
                  if (gain > 0 && (!best || gain > best.gain)) {
                    best = {
                      direction: 'del1-ins2',
                      h1Pos: p,
                      h2Pos: q,
                      isExact: false,
                      gain,
                    };
                  }
                }
              }
            }
          }
        }

        if (best) {
          changed = true;
          if (best.direction === 'ins1-del2') {
            const bMatch = s0.ins[best.h1Pos];
            const aMatch = s2.dels[best.h2Pos];

            // Before matched anchor: old < aMatch, new < bMatch
            for (const a of s0.dels) nextOps.push({ type: 'delete', oldIdx: a, newIdx: -1 });
            for (let p = 0; p < best.h1Pos; p++) {
              nextOps.push({ type: 'insert', oldIdx: -1, newIdx: s0.ins[p] });
            }
            for (const [ea] of s1.pairs) {
              nextOps.push({ type: 'delete', oldIdx: ea, newIdx: -1 });
            }
            for (let d = 0; d < best.h2Pos; d++) {
              nextOps.push({ type: 'delete', oldIdx: s2.dels[d], newIdx: -1 });
            }

            // Matched anchor
            if (best.isExact) {
              nextOps.push({ type: 'equal', oldIdx: aMatch, newIdx: bMatch });
            } else {
              nextOps.push({ type: 'delete', oldIdx: aMatch, newIdx: -1 });
              nextOps.push({ type: 'insert', oldIdx: -1, newIdx: bMatch });
            }

            // After matched anchor: old > aMatch, new > bMatch
            for (let p = best.h1Pos + 1; p < s0.ins.length; p++) {
              nextOps.push({ type: 'insert', oldIdx: -1, newIdx: s0.ins[p] });
            }
            for (const [, eb] of s1.pairs) {
              nextOps.push({ type: 'insert', oldIdx: -1, newIdx: eb });
            }
            for (let d = best.h2Pos + 1; d < s2.dels.length; d++) {
              nextOps.push({ type: 'delete', oldIdx: s2.dels[d], newIdx: -1 });
            }
            for (const b of s2.ins) {
              nextOps.push({ type: 'insert', oldIdx: -1, newIdx: b });
            }
          } else {
            const aMatch = s0.dels[best.h1Pos];
            const bMatch = s2.ins[best.h2Pos];

            // Before matched anchor: old < aMatch, new < bMatch
            for (let p = 0; p < best.h1Pos; p++) {
              nextOps.push({ type: 'delete', oldIdx: s0.dels[p], newIdx: -1 });
            }
            for (const b of s0.ins) nextOps.push({ type: 'insert', oldIdx: -1, newIdx: b });
            for (const [, eb] of s1.pairs) {
              nextOps.push({ type: 'insert', oldIdx: -1, newIdx: eb });
            }
            for (let q = 0; q < best.h2Pos; q++) {
              nextOps.push({ type: 'insert', oldIdx: -1, newIdx: s2.ins[q] });
            }

            // Matched anchor
            if (best.isExact) {
              nextOps.push({ type: 'equal', oldIdx: aMatch, newIdx: bMatch });
            } else {
              nextOps.push({ type: 'delete', oldIdx: aMatch, newIdx: -1 });
              nextOps.push({ type: 'insert', oldIdx: -1, newIdx: bMatch });
            }

            // After matched anchor: old > aMatch, new > bMatch
            for (let p = best.h1Pos + 1; p < s0.dels.length; p++) {
              nextOps.push({ type: 'delete', oldIdx: s0.dels[p], newIdx: -1 });
            }
            for (const [ea] of s1.pairs) {
              nextOps.push({ type: 'delete', oldIdx: ea, newIdx: -1 });
            }
            for (const a of s2.dels) {
              nextOps.push({ type: 'delete', oldIdx: a, newIdx: -1 });
            }
            for (let q = best.h2Pos + 1; q < s2.ins.length; q++) {
              nextOps.push({ type: 'insert', oldIdx: -1, newIdx: s2.ins[q] });
            }
          }

          idx += 3;
          continue;
        }
      }

      // Emit segment unchanged
      for (const op of segmentsToOps([s0])) {
        nextOps.push(op);
      }
      idx++;
    }

    ops = nextOps;
    if (!changed) break;
  }

  return ops;
}

/**
 * Emits unmatched deletions before unmatched insertions between matched anchor pairs,
 * preserving strict monotonicity of both oldIdx and newIdx.
 */
function buildOpsFromMatchedPairs(
  dels: number[],
  ins: number[],
  matches: Array<{ i: number; j: number; exact: boolean }>,
): AlignedHunkOp[] {
  const out: AlignedHunkOp[] = [];
  let prevI = 0;
  let prevJ = 0;

  for (const m of matches) {
    for (let i = prevI; i < m.i; i++) {
      out.push({ type: 'delete', oldIdx: dels[i], newIdx: -1 });
    }
    for (let j = prevJ; j < m.j; j++) {
      out.push({ type: 'insert', oldIdx: -1, newIdx: ins[j] });
    }
    out.push({
      type: m.exact ? 'equal' : 'modify',
      oldIdx: dels[m.i],
      newIdx: ins[m.j],
    });
    prevI = m.i + 1;
    prevJ = m.j + 1;
  }

  for (let i = prevI; i < dels.length; i++) {
    out.push({ type: 'delete', oldIdx: dels[i], newIdx: -1 });
  }
  for (let j = prevJ; j < ins.length; j++) {
    out.push({ type: 'insert', oldIdx: -1, newIdx: ins[j] });
  }

  return out;
}

/**
 * Order-preserving maximum-weight similarity alignment for a contiguous hunk of deleted
 * and inserted document blocks. Prevents shifted lines (caused by insertions/deletions
 * above or below) from collapsing into mismatched delete + insert pairs.
 */
export function alignChangeHunk(
  dels: number[],
  ins: number[],
  oldBlocks: DocBlock[],
  newBlocks: DocBlock[],
  oldKeys: string[],
  newKeys: string[],
): AlignedHunkOp[] {
  const P = dels.length;
  const Q = ins.length;

  if (P === 0) {
    return ins.map((newIdx) => ({ type: 'insert', oldIdx: -1, newIdx }));
  }
  if (Q === 0) {
    return dels.map((oldIdx) => ({ type: 'delete', oldIdx, newIdx: -1 }));
  }

  const oldSigs: Array<TokenSignature | null> = dels.map((idx) =>
    oldBlocks[idx].kind === 'image' ? null : buildTokenSignature(oldBlocks[idx].text),
  );
  const newSigs: Array<TokenSignature | null> = ins.map((idx) =>
    newBlocks[idx].kind === 'image' ? null : buildTokenSignature(newBlocks[idx].text),
  );

  const minSimThreshold = P === 1 && Q === 1 ? 0.22 : 0.24;

  const scorePair = (i: number, j: number): { score: number; exact: boolean } | null => {
    const oldIdx = dels[i];
    const newIdx = ins[j];
    const oldBlock = oldBlocks[oldIdx];
    const newBlock = newBlocks[newIdx];
    const posPenalty = 0.01 * Math.abs(i / P - j / Q);

    // Exact normalized key match inside hunk -> upgrade back to equal (or style-only)
    if (oldKeys[oldIdx] === newKeys[newIdx]) {
      const charMass = Math.max(1, oldKeys[oldIdx].length) + 6;
      return { score: charMass - posPenalty, exact: true };
    }

    if (oldBlock.kind === 'image' && newBlock.kind === 'image') {
      const sameName =
        Boolean(oldBlock.image?.fileName) &&
        oldBlock.image?.fileName === newBlock.image?.fileName;
      return { score: (sameName ? 40 : 24) - posPenalty, exact: false };
    }
    if (oldBlock.kind === 'image' || newBlock.kind === 'image') {
      return null;
    }

    if (oldBlock.kind === 'table' && newBlock.kind === 'table') {
      const sim = signatureSimilarity(oldSigs[i]!, newSigs[j]!);
      if (sim < 0.2 && !(P === 1 && Q === 1)) return null;
      const avgChars = Math.max(20, (oldSigs[i]!.charLen + newSigs[j]!.charLen) * 0.5);
      return { score: Math.max(sim, 0.35) * avgChars - posPenalty, exact: false };
    }
    if (oldBlock.kind === 'table' || newBlock.kind === 'table') {
      return null;
    }

    const sigA = oldSigs[i]!;
    const sigB = newSigs[j]!;
    const sim = signatureSimilarity(sigA, sigB);
    if (sim < minSimThreshold) return null;

    const avgChars = Math.max(1, (sigA.charLen + sigB.charLen) * 0.5);
    const kindBonus = oldBlock.kind === newBlock.kind ? 2 : 0;
    return { score: sim * avgChars + kindBonus - posPenalty, exact: false };
  };

  // Exact Needleman-Wunsch / weighted-LCS DP when hunk size is within fast budget
  if (P * Q <= 10_000) {
    const stride = Q + 1;
    const dp = new Float64Array((P + 1) * stride);
    // choice: 0 = delete (i+1, j), 1 = insert (i, j+1), 2 = pair-modify, 3 = pair-exact
    const choice = new Uint8Array((P + 1) * stride);

    for (let i = P - 1; i >= 0; i--) {
      for (let j = Q - 1; j >= 0; j--) {
        const idx = i * stride + j;
        const delScore = dp[(i + 1) * stride + j];
        const insScore = dp[i * stride + (j + 1)];

        let best = delScore;
        let bestChoice = 0;
        if (insScore > best) {
          best = insScore;
          bestChoice = 1;
        }

        const pair = scorePair(i, j);
        if (pair !== null) {
          const pairScore = pair.score + dp[(i + 1) * stride + (j + 1)];
          if (pairScore > best) {
            best = pairScore;
            bestChoice = pair.exact ? 3 : 2;
          }
        }

        dp[idx] = best;
        choice[idx] = bestChoice;
      }
    }

    const matches: Array<{ i: number; j: number; exact: boolean }> = [];
    let i = 0;
    let j = 0;
    while (i < P && j < Q) {
      const c = choice[i * stride + j];
      if (c === 2 || c === 3) {
        matches.push({ i, j, exact: c === 3 });
        i++;
        j++;
      } else if (c === 0) {
        i++;
      } else {
        j++;
      }
    }
    return buildOpsFromMatchedPairs(dels, ins, matches);
  }

  // Banded monotonic alignment for massive hunks (P * Q > 10,000)
  const WINDOW = 64;
  const matches: Array<{ i: number; j: number; exact: boolean }> = [];
  let minJ = 0;
  for (let i = 0; i < P && minJ < Q; i++) {
    const centerJ = Math.round((i * Q) / P);
    const jStart = Math.max(minJ, centerJ - WINDOW);
    const jEnd = Math.min(Q, centerJ + WINDOW + 1);
    let bestJ = -1;
    let bestScore = 0;
    let bestExact = false;

    for (let j = jStart; j < jEnd; j++) {
      const pair = scorePair(i, j);
      if (pair && pair.score > bestScore) {
        bestScore = pair.score;
        bestJ = j;
        bestExact = pair.exact;
      }
    }

    if (bestJ !== -1) {
      matches.push({ i, j: bestJ, exact: bestExact });
      minJ = bestJ + 1;
    }
  }

  return buildOpsFromMatchedPairs(dels, ins, matches);
}

/**
 * Order-preserving maximum-weight alignment for modified table rows inside a change hunk.
 * Keeps modified rows aligned even when new rows are inserted or deleted above them.
 */
export function alignTableHunk(
  dels: number[],
  ins: number[],
  oldRows: string[][],
  newRows: string[][],
  normalizeCell: (cell: string) => string,
): AlignedHunkOp[] {
  const P = dels.length;
  const Q = ins.length;

  if (P === 0) {
    return ins.map((newIdx) => ({ type: 'insert', oldIdx: -1, newIdx }));
  }
  if (Q === 0) {
    return dels.map((oldIdx) => ({ type: 'delete', oldIdx, newIdx: -1 }));
  }

  const normOld = dels.map((idx) => oldRows[idx].map(normalizeCell));
  const normNew = ins.map((idx) => newRows[idx].map(normalizeCell));
  const sigOld = dels.map((idx) => buildTokenSignature(oldRows[idx].join(' ')));
  const sigNew = ins.map((idx) => buildTokenSignature(newRows[idx].join(' ')));

  const scoreRowPair = (i: number, j: number): number => {
    const cellsA = normOld[i];
    const cellsB = normNew[j];
    const minCols = Math.min(cellsA.length, cellsB.length);
    const maxCols = Math.max(cellsA.length, cellsB.length, 1);

    let exactCellMatches = 0;
    let firstColMatch = false;
    for (let c = 0; c < minCols; c++) {
      if (cellsA[c].length > 0 && cellsA[c] === cellsB[c]) {
        exactCellMatches++;
        if (c === 0) firstColMatch = true;
      }
    }

    const sim = signatureSimilarity(sigOld[i], sigNew[j]);
    const canPair =
      (P === 1 && Q === 1) || exactCellMatches > 0 || sim >= 0.22;
    if (!canPair) return 0;

    const cellRatio = exactCellMatches / maxCols;
    const posPenalty = 0.001 * Math.abs(i / P - j / Q);
    return sim + cellRatio * 0.8 + (firstColMatch ? 0.5 : 0) + 0.05 - posPenalty;
  };

  if (P * Q <= 10_000) {
    const stride = Q + 1;
    const dp = new Float64Array((P + 1) * stride);
    const choice = new Uint8Array((P + 1) * stride);

    for (let i = P - 1; i >= 0; i--) {
      for (let j = Q - 1; j >= 0; j--) {
        const idx = i * stride + j;
        const delScore = dp[(i + 1) * stride + j];
        const insScore = dp[i * stride + (j + 1)];
        let best = delScore;
        let bestChoice = 0;
        if (insScore > best) {
          best = insScore;
          bestChoice = 1;
        }
        const pairScoreVal = scoreRowPair(i, j);
        if (pairScoreVal > 0) {
          const total = pairScoreVal + dp[(i + 1) * stride + (j + 1)];
          if (total > best) {
            best = total;
            bestChoice = 2;
          }
        }
        dp[idx] = best;
        choice[idx] = bestChoice;
      }
    }

    const matches: Array<{ i: number; j: number; exact: boolean }> = [];
    let i = 0;
    let j = 0;
    while (i < P && j < Q) {
      const c = choice[i * stride + j];
      if (c === 2) {
        matches.push({ i, j, exact: false });
        i++;
        j++;
      } else if (c === 0) {
        i++;
      } else {
        j++;
      }
    }
    return buildOpsFromMatchedPairs(dels, ins, matches);
  }

  // Banded greedy fallback for huge table hunks
  const WINDOW = 48;
  const matches: Array<{ i: number; j: number; exact: boolean }> = [];
  let minJ = 0;
  for (let i = 0; i < P && minJ < Q; i++) {
    const centerJ = Math.round((i * Q) / P);
    const jStart = Math.max(minJ, centerJ - WINDOW);
    const jEnd = Math.min(Q, centerJ + WINDOW + 1);
    let bestJ = -1;
    let bestScore = 0;
    for (let j = jStart; j < jEnd; j++) {
      const s = scoreRowPair(i, j);
      if (s > bestScore) {
        bestScore = s;
        bestJ = j;
      }
    }
    if (bestJ !== -1) {
      matches.push({ i, j: bestJ, exact: false });
      minJ = bestJ + 1;
    }
  }
  return buildOpsFromMatchedPairs(dels, ins, matches);
}
