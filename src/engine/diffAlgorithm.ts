import type {
  BlockKind,
  BlockStyle,
  DiffOptions,
  DiffResult,
  DiffRow,
  DiffStats,
  DocBlock,
  DocRun,
  TableCellDiff,
  TableDiff,
  TableDiffRow,
  WordSpan,
} from '../types/diff';
import { hasWhitespaceOrTabDiff } from '../utils/whitespaceDiff';

/**
 * Deterministic 32-bit FNV-1a hash (mirrors Rust core) for O(1) paragraph comparison
 * and Patience anchor matching on multi-thousand-paragraph DOCX files.
 */
export function fnv1aHash(str: string): number {
  let hash = 0x811c9dc5;
  for (let i = 0; i < str.length; i++) {
    hash ^= str.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193);
  }
  return hash >>> 0;
}

const SOFT_HYPHEN_BREAK_RE = /\u00AD[ \t]*\r?\n[ \t]*/g;
const SOFT_HYPHEN_RE = /\u00AD/g;

export function stripSoftHyphens(text: string): string {
  return text.replace(SOFT_HYPHEN_BREAK_RE, '').replace(SOFT_HYPHEN_RE, '');
}

export function normalizeText(
  text: string,
  options: Pick<DiffOptions, 'ignoreWhitespace' | 'ignoreCase' | 'ignoreSoftHyphen'>,
): string {
  let out = text;
  if (options.ignoreSoftHyphen) {
    out = stripSoftHyphens(out);
  }
  if (options.ignoreWhitespace) {
    out = out.replace(/\s+/g, ' ').trim();
  } else {
    out = out.replace(/\r\n/g, '\n').trimEnd();
  }
  if (options.ignoreCase) {
    out = out.toLowerCase();
  }
  return out;
}

const ALIGN_LABELS: Record<NonNullable<BlockStyle['align']>, string> = {
  left: 'Kiri',
  center: 'Tengah',
  right: 'Kanan',
  justify: 'Rata Kanan-Kiri',
};

const KIND_LABELS: Record<BlockKind, string> = {
  heading1: 'Judul 1',
  heading2: 'Judul 2',
  heading3: 'Judul 3',
  paragraph: 'Paragraf',
  list: 'Daftar',
  table: 'Tabel',
  image: 'Gambar',
};

const HIGHLIGHT_LABELS: Record<string, string> = {
  yellow: 'Kuning',
  green: 'Hijau',
  cyan: 'Sian',
  magenta: 'Magenta',
  blue: 'Biru',
  red: 'Merah',
  darkblue: 'Biru Tua',
  darkcyan: 'Sian Tua',
  darkgreen: 'Hijau Tua',
  darkmagenta: 'Magenta Tua',
  darkred: 'Merah Tua',
  darkyellow: 'Kuning Tua',
  darkgray: 'Abu Tua',
  lightgray: 'Abu Muda',
  black: 'Hitam',
};

function formatHighlightLabel(highlight?: string): string {
  if (!highlight) return 'Tanpa sorotan';
  return HIGHLIGHT_LABELS[highlight.toLowerCase()] ?? highlight;
}

function formatByteSize(bytes: number): string {
  return bytes < 1024 ? `${bytes} B` : `${(bytes / 1024).toFixed(1)} KB`;
}

type RunStyleProp =
  | 'bold'
  | 'italic'
  | 'underline'
  | 'strike'
  | 'fontSizePt'
  | 'color'
  | 'highlight'
  | 'fontFamily';

const INLINE_RUN_CHANGE_LABELS: Record<RunStyleProp, string> = {
  bold: 'Tebal pada sebagian teks diubah',
  italic: 'Miring pada sebagian teks diubah',
  underline: 'Garis bawah pada sebagian teks diubah',
  strike: 'Coret pada sebagian teks diubah',
  fontSizePt: 'Ukuran font pada sebagian teks diubah',
  color: 'Warna pada sebagian teks diubah',
  highlight: 'Sorotan pada sebagian teks diubah',
  fontFamily: 'Jenis font pada sebagian teks diubah',
};

function stripNonVisibleForAlignment(text: string): string {
  return stripSoftHyphens(text).replace(/\s+/g, '');
}

function toStyleSegments(runs: DocRun[] | undefined, block: DocBlock) {
  const source: DocRun[] =
    runs && runs.length > 0 ? runs : [{ text: block.text, style: block.style }];
  const segs: Array<{ len: number; style: BlockStyle }> = [];
  let totalLen = 0;
  for (const r of source) {
    const len = stripNonVisibleForAlignment(r.text).length;
    if (len > 0) {
      segs.push({ len, style: r.style ?? {} });
      totalLen += len;
    }
  }
  return { segs, totalLen };
}

/**
 * Character-aligned two-pointer comparison over non-whitespace run segments in O(N).
 * Detects inline formatting differences affecting <50% of a paragraph (e.g., 1 bold/colored word)
 * while producing zero false positives when Word splits identical-style runs.
 */
function describeInlineRunStyleChanges(
  oldBlock: DocBlock,
  newBlock: DocBlock,
  alreadyReported: Set<RunStyleProp>,
): string[] {
  if (!oldBlock.runs && !newBlock.runs) return [];
  if (oldBlock.kind === 'table' || newBlock.kind === 'table') return [];
  if (oldBlock.kind === 'image' || newBlock.kind === 'image') return [];

  const a = toStyleSegments(oldBlock.runs, oldBlock);
  const b = toStyleSegments(newBlock.runs, newBlock);
  if (a.totalLen === 0 || a.totalLen !== b.totalLen) return [];

  const diffs = new Set<RunStyleProp>();
  let i = 0;
  let j = 0;
  let offA = 0;
  let offB = 0;

  while (i < a.segs.length && j < b.segs.length) {
    const remA = a.segs[i].len - offA;
    const remB = b.segs[j].len - offB;
    const step = Math.min(remA, remB);

    const sa = a.segs[i].style;
    const sb = b.segs[j].style;

    if (!alreadyReported.has('bold') && Boolean(sa.bold) !== Boolean(sb.bold)) {
      diffs.add('bold');
    }
    if (!alreadyReported.has('italic') && Boolean(sa.italic) !== Boolean(sb.italic)) {
      diffs.add('italic');
    }
    if (!alreadyReported.has('underline') && Boolean(sa.underline) !== Boolean(sb.underline)) {
      diffs.add('underline');
    }
    if (!alreadyReported.has('strike') && Boolean(sa.strike) !== Boolean(sb.strike)) {
      diffs.add('strike');
    }
    if (!alreadyReported.has('fontSizePt') && (sa.fontSizePt ?? null) !== (sb.fontSizePt ?? null)) {
      diffs.add('fontSizePt');
    }
    if (!alreadyReported.has('color') && (sa.color ?? null) !== (sb.color ?? null)) {
      diffs.add('color');
    }
    if (!alreadyReported.has('highlight') && (sa.highlight ?? null) !== (sb.highlight ?? null)) {
      diffs.add('highlight');
    }
    if (!alreadyReported.has('fontFamily') && (sa.fontFamily ?? null) !== (sb.fontFamily ?? null)) {
      diffs.add('fontFamily');
    }

    offA += step;
    offB += step;
    if (offA >= a.segs[i].len) {
      i++;
      offA = 0;
    }
    if (offB >= b.segs[j].len) {
      j++;
      offB = 0;
    }
  }

  const out: string[] = [];
  for (const prop of diffs) {
    out.push(INLINE_RUN_CHANGE_LABELS[prop]);
  }
  return out;
}

export function describeSingleCellStyleChanges(
  oldStyle?: BlockStyle,
  newStyle?: BlockStyle,
): string[] {
  const a = oldStyle ?? {};
  const b = newStyle ?? {};
  const changed: string[] = [];

  if (Boolean(a.bold) !== Boolean(b.bold)) changed.push('Tebal');
  if (Boolean(a.italic) !== Boolean(b.italic)) changed.push('Miring');
  if (Boolean(a.underline) !== Boolean(b.underline)) changed.push('Garis bawah');
  if (Boolean(a.strike) !== Boolean(b.strike)) changed.push('Coret');
  if ((a.fontSizePt ?? null) !== (b.fontSizePt ?? null)) changed.push('Ukuran');
  if ((a.color ?? null) !== (b.color ?? null)) changed.push('Warna');
  if ((a.highlight ?? null) !== (b.highlight ?? null)) changed.push('Sorotan');
  if ((a.align ?? null) !== (b.align ?? null)) changed.push('Perataan');
  if ((a.fontFamily ?? null) !== (b.fontFamily ?? null)) changed.push('Font');
  if ((a.styleName ?? null) !== (b.styleName ?? null)) changed.push('Gaya');

  return changed;
}

function describeTableCellStyleChanges(oldBlock: DocBlock, newBlock: DocBlock): string | null {
  if (oldBlock.kind !== 'table' || newBlock.kind !== 'table') return null;
  if (!oldBlock.tableCellStyles && !newBlock.tableCellStyles) return null;

  const oldRows = oldBlock.tableCellStyles ?? [];
  const newRows = newBlock.tableCellStyles ?? [];
  const rowCount = Math.max(oldRows.length, newRows.length);

  let changedCells = 0;
  const changedProps = new Set<string>();

  for (let r = 0; r < rowCount; r++) {
    const oldRow = oldRows[r] ?? [];
    const newRow = newRows[r] ?? [];
    const colCount = Math.max(oldRow.length, newRow.length);

    for (let c = 0; c < colCount; c++) {
      const cellDiff = describeSingleCellStyleChanges(oldRow[c], newRow[c]);
      if (cellDiff.length > 0) {
        changedCells++;
        for (const prop of cellDiff) changedProps.add(prop);
      }
    }
  }

  if (changedCells === 0) return null;
  return `Format ${changedCells} sel tabel berubah (${Array.from(changedProps).join(', ')})`;
}

/**
 * Compares formatting properties, inline runs, table cell styles, and embedded image binaries
 * between two aligned blocks. Returns concise Indonesian change labels (empty if identical).
 */
export function describeStyleAndMediaChanges(oldBlock: DocBlock, newBlock: DocBlock): string[] {
  const notes: string[] = [];
  const a = oldBlock.style ?? {};
  const b = newBlock.style ?? {};
  const reported = new Set<RunStyleProp>();

  const styleNameA = a.styleName ?? null;
  const styleNameB = b.styleName ?? null;
  if (styleNameA !== styleNameB) {
    notes.push(`Gaya paragraf ${styleNameA ?? 'Normal'} → ${styleNameB ?? 'Normal'}`);
  } else if (oldBlock.kind !== newBlock.kind) {
    notes.push(`Struktur ${KIND_LABELS[oldBlock.kind]} → ${KIND_LABELS[newBlock.kind]}`);
  }

  if (Boolean(a.bold) !== Boolean(b.bold)) {
    notes.push(b.bold ? 'Tebal ditambahkan' : 'Tebal dihapus');
    reported.add('bold');
  }
  if (Boolean(a.italic) !== Boolean(b.italic)) {
    notes.push(b.italic ? 'Miring ditambahkan' : 'Miring dihapus');
    reported.add('italic');
  }
  if (Boolean(a.underline) !== Boolean(b.underline)) {
    notes.push(b.underline ? 'Garis bawah ditambahkan' : 'Garis bawah dihapus');
    reported.add('underline');
  }
  if (Boolean(a.strike) !== Boolean(b.strike)) {
    notes.push(b.strike ? 'Coret ditambahkan' : 'Coret dihapus');
    reported.add('strike');
  }
  if ((a.fontSizePt ?? null) !== (b.fontSizePt ?? null)) {
    const from = a.fontSizePt ? `${a.fontSizePt}pt` : 'Standar';
    const to = b.fontSizePt ? `${b.fontSizePt}pt` : 'Standar';
    notes.push(`Ukuran ${from} → ${to}`);
    reported.add('fontSizePt');
  }
  if ((a.color ?? null) !== (b.color ?? null)) {
    const from = a.color ?? 'Standar';
    const to = b.color ?? 'Standar';
    notes.push(`Warna ${from} → ${to}`);
    reported.add('color');
  }
  if ((a.highlight ?? null) !== (b.highlight ?? null)) {
    notes.push(`Sorotan ${formatHighlightLabel(a.highlight)} → ${formatHighlightLabel(b.highlight)}`);
    reported.add('highlight');
  }
  if ((a.align ?? null) !== (b.align ?? null)) {
    const from = a.align ? ALIGN_LABELS[a.align] : 'Kiri';
    const to = b.align ? ALIGN_LABELS[b.align] : 'Kiri';
    notes.push(`Perataan ${from} → ${to}`);
  }
  if ((a.fontFamily ?? null) !== (b.fontFamily ?? null)) {
    const from = a.fontFamily ?? 'Standar';
    const to = b.fontFamily ?? 'Standar';
    notes.push(`Font ${from} → ${to}`);
    reported.add('fontFamily');
  }

  const inlineRunNotes = describeInlineRunStyleChanges(oldBlock, newBlock, reported);
  for (const note of inlineRunNotes) {
    notes.push(note);
  }

  const tableCellNote = describeTableCellStyleChanges(oldBlock, newBlock);
  if (tableCellNote) {
    notes.push(tableCellNote);
  }

  if (oldBlock.image || newBlock.image) {
    if (oldBlock.image && newBlock.image) {
      if (oldBlock.image.hash !== newBlock.image.hash) {
        notes.push(
          `Gambar diperbarui (${formatByteSize(oldBlock.image.byteLength)} → ${formatByteSize(newBlock.image.byteLength)})`,
        );
      }
    } else if (newBlock.image) {
      notes.push(`Gambar ditambahkan (${newBlock.image.fileName})`);
    } else if (oldBlock.image) {
      notes.push(`Gambar dihapus (${oldBlock.image.fileName})`);
    }
  }

  return notes;
}

/**
 * Computes Longest Increasing Subsequence of unique matching (oldIdx, newIdx) anchors
 * in O(K log K) time — Patience Diff core strategy.
 */
function findPatienceAnchors(
  oldKeys: string[],
  newKeys: string[],
  oldHashes: Uint32Array,
  newHashes: Uint32Array,
  aStart: number,
  aEnd: number,
  bStart: number,
  bEnd: number,
): Array<[number, number]> {
  const oldMap = new Map<number, number>();
  for (let i = aStart; i < aEnd; i++) {
    const h = oldHashes[i];
    if (oldMap.has(h)) {
      oldMap.set(h, -1);
    } else {
      oldMap.set(h, i);
    }
  }

  const newMap = new Map<number, number>();
  for (let j = bStart; j < bEnd; j++) {
    const h = newHashes[j];
    if (newMap.has(h)) {
      newMap.set(h, -1);
    } else {
      newMap.set(h, j);
    }
  }

  const pairs: Array<[number, number]> = [];
  for (let i = aStart; i < aEnd; i++) {
    const h = oldHashes[i];
    const oldPos = oldMap.get(h);
    const newPos = newMap.get(h);
    if (oldPos !== undefined && oldPos >= 0 && newPos !== undefined && newPos >= 0) {
      if (oldKeys[oldPos] === newKeys[newPos]) {
        pairs.push([oldPos, newPos]);
      }
    }
  }

  if (pairs.length === 0) return [];

  const tails: number[] = [];
  const prev = new Int32Array(pairs.length).fill(-1);

  for (let i = 0; i < pairs.length; i++) {
    const target = pairs[i][1];
    let lo = 0;
    let hi = tails.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (pairs[tails[mid]][1] < target) {
        lo = mid + 1;
      } else {
        hi = mid;
      }
    }
    if (lo > 0) {
      prev[i] = tails[lo - 1];
    }
    tails[lo] = i;
  }

  const lis: Array<[number, number]> = [];
  let curr = tails[tails.length - 1];
  while (curr !== -1) {
    lis.push(pairs[curr]);
    curr = prev[curr];
  }
  lis.reverse();
  return lis;
}

interface RawOp {
  type: 'equal' | 'delete' | 'insert';
  oldIdx: number;
  newIdx: number;
}

function myersDiffRange(
  oldKeys: string[],
  newKeys: string[],
  oldHashes: Uint32Array,
  newHashes: Uint32Array,
  aStart: number,
  aEnd: number,
  bStart: number,
  bEnd: number,
  out: RawOp[],
): void {
  while (
    aStart < aEnd &&
    bStart < bEnd &&
    oldHashes[aStart] === newHashes[bStart] &&
    oldKeys[aStart] === newKeys[bStart]
  ) {
    out.push({ type: 'equal', oldIdx: aStart, newIdx: bStart });
    aStart++;
    bStart++;
  }

  const suffix: RawOp[] = [];
  while (
    aEnd > aStart &&
    bEnd > bStart &&
    oldHashes[aEnd - 1] === newHashes[bEnd - 1] &&
    oldKeys[aEnd - 1] === newKeys[bEnd - 1]
  ) {
    aEnd--;
    bEnd--;
    suffix.push({ type: 'equal', oldIdx: aEnd, newIdx: bEnd });
  }

  const n = aEnd - aStart;
  const m = bEnd - bStart;

  if (n === 0) {
    for (let j = bStart; j < bEnd; j++) {
      out.push({ type: 'insert', oldIdx: -1, newIdx: j });
    }
  } else if (m === 0) {
    for (let i = aStart; i < aEnd; i++) {
      out.push({ type: 'delete', oldIdx: i, newIdx: -1 });
    }
  } else if (n * m <= 250_000) {
    const maxD = n + m;
    const offset = maxD;
    const v = new Int32Array(2 * maxD + 1);
    const trace: Int32Array[] = [];
    let foundD = -1;

    for (let d = 0; d <= maxD; d++) {
      const vCopy = new Int32Array(2 * d + 1);
      for (let k = -d; k <= d; k += 2) {
        let x: number;
        if (k === -d || (k !== d && v[offset + k - 1] < v[offset + k + 1])) {
          x = v[offset + k + 1];
        } else {
          x = v[offset + k - 1] + 1;
        }
        let y = x - k;
        while (
          x < n &&
          y < m &&
          oldHashes[aStart + x] === newHashes[bStart + y] &&
          oldKeys[aStart + x] === newKeys[bStart + y]
        ) {
          x++;
          y++;
        }
        v[offset + k] = x;
        vCopy[k + d] = x;
        if (x >= n && y >= m) {
          foundD = d;
          break;
        }
      }
      trace.push(vCopy);
      if (foundD !== -1) break;
    }

    const revOps: RawOp[] = [];
    let x = n;
    let y = m;

    for (let d = foundD; d > 0; d--) {
      const prevV = trace[d - 1];
      const prevOffset = d - 1;
      const k = x - y;
      let prevK: number;
      if (k === -d || (k !== d && prevV[prevOffset + k - 1] < prevV[prevOffset + k + 1])) {
        prevK = k + 1;
      } else {
        prevK = k - 1;
      }

      const prevX = prevV[prevOffset + prevK];
      const prevY = prevX - prevK;

      while (x > prevX && y > prevY) {
        x--;
        y--;
        revOps.push({ type: 'equal', oldIdx: aStart + x, newIdx: bStart + y });
      }

      if (x === prevX) {
        y--;
        revOps.push({ type: 'insert', oldIdx: -1, newIdx: bStart + y });
      } else {
        x--;
        revOps.push({ type: 'delete', oldIdx: aStart + x, newIdx: -1 });
      }
    }

    while (x > 0 && y > 0) {
      x--;
      y--;
      revOps.push({ type: 'equal', oldIdx: aStart + x, newIdx: bStart + y });
    }

    for (let i = revOps.length - 1; i >= 0; i--) {
      out.push(revOps[i]);
    }
  } else {
    for (let i = aStart; i < aEnd; i++) {
      out.push({ type: 'delete', oldIdx: i, newIdx: -1 });
    }
    for (let j = bStart; j < bEnd; j++) {
      out.push({ type: 'insert', oldIdx: -1, newIdx: j });
    }
  }

  for (let i = suffix.length - 1; i >= 0; i--) {
    out.push(suffix[i]);
  }
}

function patienceDiffRecursive(
  oldKeys: string[],
  newKeys: string[],
  oldHashes: Uint32Array,
  newHashes: Uint32Array,
  aStart: number,
  aEnd: number,
  bStart: number,
  bEnd: number,
  out: RawOp[],
): void {
  while (
    aStart < aEnd &&
    bStart < bEnd &&
    oldHashes[aStart] === newHashes[bStart] &&
    oldKeys[aStart] === newKeys[bStart]
  ) {
    out.push({ type: 'equal', oldIdx: aStart, newIdx: bStart });
    aStart++;
    bStart++;
  }

  const suffix: RawOp[] = [];
  while (
    aEnd > aStart &&
    bEnd > bStart &&
    oldHashes[aEnd - 1] === newHashes[bEnd - 1] &&
    oldKeys[aEnd - 1] === newKeys[bEnd - 1]
  ) {
    aEnd--;
    bEnd--;
    suffix.push({ type: 'equal', oldIdx: aEnd, newIdx: bEnd });
  }

  if (aStart === aEnd) {
    for (let j = bStart; j < bEnd; j++) {
      out.push({ type: 'insert', oldIdx: -1, newIdx: j });
    }
  } else if (bStart === bEnd) {
    for (let i = aStart; i < aEnd; i++) {
      out.push({ type: 'delete', oldIdx: i, newIdx: -1 });
    }
  } else {
    const anchors = findPatienceAnchors(
      oldKeys,
      newKeys,
      oldHashes,
      newHashes,
      aStart,
      aEnd,
      bStart,
      bEnd,
    );

    if (anchors.length === 0) {
      myersDiffRange(oldKeys, newKeys, oldHashes, newHashes, aStart, aEnd, bStart, bEnd, out);
    } else {
      let curA = aStart;
      let curB = bStart;
      for (const [anchorA, anchorB] of anchors) {
        if (curA < anchorA || curB < anchorB) {
          patienceDiffRecursive(
            oldKeys,
            newKeys,
            oldHashes,
            newHashes,
            curA,
            anchorA,
            curB,
            anchorB,
            out,
          );
        }
        out.push({ type: 'equal', oldIdx: anchorA, newIdx: anchorB });
        curA = anchorA + 1;
        curB = anchorB + 1;
      }
      if (curA < aEnd || curB < bEnd) {
        patienceDiffRecursive(oldKeys, newKeys, oldHashes, newHashes, curA, aEnd, curB, bEnd, out);
      }
    }
  }

  for (let i = suffix.length - 1; i >= 0; i--) {
    out.push(suffix[i]);
  }
}

function tokenizeWords(text: string, ignoreWhitespace: boolean): string[] {
  if (ignoreWhitespace) {
    return text.match(/(\s+|[^\s\w\u00AD]+|[\w\u00AD]+)/g) ?? [];
  }
  return text.match(/(\t|\r?\n| +|[^\s\w\u00AD]+|[\w\u00AD]+)/g) ?? [];
}

function pushWordSpan(arr: WordSpan[], type: WordSpan['type'], text: string): void {
  if (!text) return;
  const last = arr[arr.length - 1];
  if (last && last.type === type) {
    last.text += text;
  } else {
    arr.push({ type, text });
  }
}

function smoothWordSpans(spans: WordSpan[]): WordSpan[] {
  const out: WordSpan[] = [];
  for (let i = 0; i < spans.length; i++) {
    const cur = spans[i];
    const prev = out[out.length - 1];
    const next = spans[i + 1];
    if (
      cur.type === 'equal' &&
      /^\s+$/.test(cur.text) &&
      prev &&
      next &&
      prev.type !== 'equal' &&
      prev.type === next.type
    ) {
      prev.text += cur.text + next.text;
      i++;
    } else if (prev && prev.type === cur.type) {
      prev.text += cur.text;
    } else {
      out.push({ ...cur });
    }
  }
  return out;
}

/**
 * Computes fine-grained word-level diff spans between two versions of a modified paragraph.
 */
export function computeWordDiff(
  oldText: string,
  newText: string,
  options: Pick<DiffOptions, 'ignoreWhitespace' | 'ignoreCase' | 'ignoreSoftHyphen'>,
): { oldSpans: WordSpan[]; newSpans: WordSpan[]; unifiedSpans: WordSpan[]; similarity: number } {
  let effectiveOld = options.ignoreSoftHyphen ? stripSoftHyphens(oldText) : oldText;
  let effectiveNew = options.ignoreSoftHyphen ? stripSoftHyphens(newText) : newText;
  if (options.ignoreWhitespace) {
    effectiveOld = effectiveOld.trim();
    effectiveNew = effectiveNew.trim();
  }
  const oldTokens = tokenizeWords(effectiveOld, options.ignoreWhitespace);
  const newTokens = tokenizeWords(effectiveNew, options.ignoreWhitespace);

  const normToken = (tok: string): string => {
    let t = tok;
    if (options.ignoreWhitespace && /^\s+$/.test(t)) return ' ';
    if (options.ignoreCase) t = t.toLowerCase();
    return t;
  };

  const oldKeys = oldTokens.map(normToken);
  const newKeys = newTokens.map(normToken);
  const oldHashes = new Uint32Array(oldKeys.length);
  const newHashes = new Uint32Array(newKeys.length);

  for (let i = 0; i < oldKeys.length; i++) oldHashes[i] = fnv1aHash(oldKeys[i]);
  for (let j = 0; j < newKeys.length; j++) newHashes[j] = fnv1aHash(newKeys[j]);

  const ops: RawOp[] = [];
  if (oldKeys.length * newKeys.length <= 160_000) {
    myersDiffRange(oldKeys, newKeys, oldHashes, newHashes, 0, oldKeys.length, 0, newKeys.length, ops);
  } else {
    patienceDiffRecursive(
      oldKeys,
      newKeys,
      oldHashes,
      newHashes,
      0,
      oldKeys.length,
      0,
      newKeys.length,
      ops,
    );
  }

  const oldSpans: WordSpan[] = [];
  const newSpans: WordSpan[] = [];
  const unifiedSpans: WordSpan[] = [];
  let equalChars = 0;

  for (const op of ops) {
    if (op.type === 'equal') {
      const oldTok = oldTokens[op.oldIdx];
      const newTok = newTokens[op.newIdx];
      equalChars += oldTok.length;
      pushWordSpan(oldSpans, 'equal', oldTok);
      pushWordSpan(newSpans, 'equal', newTok);
      pushWordSpan(unifiedSpans, 'equal', newTok);
    } else if (op.type === 'delete') {
      const tok = oldTokens[op.oldIdx];
      pushWordSpan(oldSpans, 'delete', tok);
      pushWordSpan(unifiedSpans, 'delete', tok);
    } else {
      const tok = newTokens[op.newIdx];
      pushWordSpan(newSpans, 'insert', tok);
      pushWordSpan(unifiedSpans, 'insert', tok);
    }
  }

  const maxLen = Math.max(effectiveOld.length, effectiveNew.length, 1);
  const similarity = equalChars / maxLen;

  return {
    oldSpans: smoothWordSpans(oldSpans),
    newSpans: smoothWordSpans(newSpans),
    unifiedSpans: smoothWordSpans(unifiedSpans),
    similarity,
  };
}

function quickWordSimilarity(a: string, b: string): number {
  const wordsA = stripSoftHyphens(a).toLowerCase().split(/\s+/).filter(Boolean);
  const wordsB = stripSoftHyphens(b).toLowerCase().split(/\s+/).filter(Boolean);
  if (wordsA.length === 0 && wordsB.length === 0) return 1;
  if (wordsA.length === 0 || wordsB.length === 0) return 0;

  const setA = new Set(wordsA);
  let overlap = 0;
  for (const w of wordsB) {
    if (setA.has(w)) overlap++;
  }
  return (2 * overlap) / (wordsA.length + wordsB.length);
}

function sanitizeBlockForOptions(block: DocBlock, options: DiffOptions): DocBlock {
  if (!options.ignoreSoftHyphen) return block;
  const nextText = stripSoftHyphens(block.text);
  const nextTableRows = block.tableRows
    ? block.tableRows.map((row) => row.map((cell) => stripSoftHyphens(cell)))
    : undefined;
  const nextRuns = block.runs
    ? block.runs.map((run) => ({ ...run, text: stripSoftHyphens(run.text) }))
    : undefined;
  if (nextText === block.text && !nextTableRows && !nextRuns) return block;
  return {
    ...block,
    text: nextText,
    ...(nextTableRows ? { tableRows: nextTableRows } : {}),
    ...(nextRuns ? { runs: nextRuns } : {}),
  };
}

function buildDeletedTableRow(
  oldCells: string[],
  oldStyles: Array<BlockStyle | undefined>,
  oldRowIndex: number,
  columnCount: number,
): TableDiffRow {
  const cells: TableCellDiff[] = [];
  for (let c = 0; c < columnCount; c++) {
    cells.push({
      type: 'delete',
      oldText: c < oldCells.length ? oldCells[c] : '',
      oldStyle: oldStyles[c],
    });
  }
  return { type: 'delete', oldRowIndex, cells };
}

function buildInsertedTableRow(
  newCells: string[],
  newStyles: Array<BlockStyle | undefined>,
  newRowIndex: number,
  columnCount: number,
): TableDiffRow {
  const cells: TableCellDiff[] = [];
  for (let c = 0; c < columnCount; c++) {
    cells.push({
      type: 'insert',
      newText: c < newCells.length ? newCells[c] : '',
      newStyle: newStyles[c],
    });
  }
  return { type: 'insert', newRowIndex, cells };
}

function compareTableRowCells(
  oldCells: string[],
  newCells: string[],
  oldStyles: Array<BlockStyle | undefined>,
  newStyles: Array<BlockStyle | undefined>,
  columnCount: number,
  options: DiffOptions,
): {
  cells: TableCellDiff[];
  hasAnyChange: boolean;
  modifiedCells: number;
  styleChangedCells: number;
} {
  const isFullMode = options.mode === 'full';
  const cells: TableCellDiff[] = [];
  let hasAnyChange = false;
  let modifiedCells = 0;
  let styleChangedCells = 0;

  for (let c = 0; c < columnCount; c++) {
    const hasOld = c < oldCells.length;
    const hasNew = c < newCells.length;
    const oldStyle = oldStyles[c];
    const newStyle = newStyles[c];

    if (!hasOld && hasNew) {
      hasAnyChange = true;
      modifiedCells++;
      cells.push({
        type: 'insert',
        newText: newCells[c],
        newStyle,
      });
      continue;
    }

    if (hasOld && !hasNew) {
      hasAnyChange = true;
      modifiedCells++;
      cells.push({
        type: 'delete',
        oldText: oldCells[c],
        oldStyle,
      });
      continue;
    }

    const oldText = oldCells[c] ?? '';
    const newText = newCells[c] ?? '';
    const styleChanges = isFullMode ? describeSingleCellStyleChanges(oldStyle, newStyle) : [];
    const sameText = normalizeText(oldText, options) === normalizeText(newText, options);

    if (sameText) {
      if (styleChanges.length > 0) {
        hasAnyChange = true;
        styleChangedCells++;
        cells.push({
          type: 'style-only',
          oldText,
          newText,
          oldStyle,
          newStyle,
          styleChanges,
        });
      } else {
        cells.push({
          type: 'equal',
          oldText,
          newText,
          oldStyle,
          newStyle,
        });
      }
      continue;
    }

    const wordDiff = computeWordDiff(oldText, newText, options);
    const wsDiff = hasWhitespaceOrTabDiff(wordDiff.oldSpans, wordDiff.newSpans);
    hasAnyChange = true;
    modifiedCells++;
    if (styleChanges.length > 0) styleChangedCells++;

    cells.push({
      type: 'modify',
      oldText,
      newText,
      oldStyle,
      newStyle,
      oldSpans: wordDiff.oldSpans,
      newSpans: wordDiff.newSpans,
      unifiedSpans: wordDiff.unifiedSpans,
      styleChanges: styleChanges.length > 0 ? styleChanges : undefined,
      hasWhitespaceDiff: wsDiff || undefined,
    });
  }

  return { cells, hasAnyChange, modifiedCells, styleChangedCells };
}

function shouldPairTableRows(
  oldCells: string[],
  newCells: string[],
  delsLen: number,
  insLen: number,
  options: DiffOptions,
): boolean {
  if (delsLen === 1 && insLen === 1) return true;
  const minCols = Math.min(oldCells.length, newCells.length);
  for (let c = 0; c < minCols; c++) {
    const a = normalizeText(oldCells[c], options);
    const b = normalizeText(newCells[c], options);
    if (a.length > 0 && a === b) return true;
  }
  return quickWordSimilarity(oldCells.join(' '), newCells.join(' ')) >= 0.2;
}

/**
 * Computes structured row-by-row, cell-by-cell, word-by-word, whitespace/tab, and cell-style
 * differences between two DOCX tables.
 */
export function computeTableDiff(
  oldBlock: DocBlock,
  newBlock: DocBlock,
  options: DiffOptions = {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  },
): TableDiff {
  const oldRows = oldBlock.tableRows ?? [];
  const newRows = newBlock.tableRows ?? [];
  const oldStyles = oldBlock.tableCellStyles ?? [];
  const newStyles = newBlock.tableCellStyles ?? [];

  let columnCount = 1;
  for (const r of oldRows) if (r.length > columnCount) columnCount = r.length;
  for (const r of newRows) if (r.length > columnCount) columnCount = r.length;

  const oldKeys = oldRows.map((row) => row.map((c) => normalizeText(c, options)).join('\u001F'));
  const newKeys = newRows.map((row) => row.map((c) => normalizeText(c, options)).join('\u001F'));

  const oldHashes = new Uint32Array(oldKeys.length);
  const newHashes = new Uint32Array(newKeys.length);
  for (let i = 0; i < oldKeys.length; i++) oldHashes[i] = fnv1aHash(oldKeys[i]);
  for (let j = 0; j < newKeys.length; j++) newHashes[j] = fnv1aHash(newKeys[j]);

  const rawOps: RawOp[] = [];
  patienceDiffRecursive(
    oldKeys,
    newKeys,
    oldHashes,
    newHashes,
    0,
    oldKeys.length,
    0,
    newKeys.length,
    rawOps,
  );

  const diffRows: TableDiffRow[] = [];
  let addedRows = 0;
  let removedRows = 0;
  let modifiedRows = 0;
  let modifiedCells = 0;
  let styleChangedCells = 0;

  let idx = 0;
  while (idx < rawOps.length) {
    const op = rawOps[idx];
    if (op.type === 'equal') {
      const res = compareTableRowCells(
        oldRows[op.oldIdx],
        newRows[op.newIdx],
        oldStyles[op.oldIdx] ?? [],
        newStyles[op.newIdx] ?? [],
        columnCount,
        options,
      );
      if (res.hasAnyChange) {
        modifiedRows++;
        modifiedCells += res.modifiedCells;
        styleChangedCells += res.styleChangedCells;
        diffRows.push({
          type: 'modify',
          oldRowIndex: op.oldIdx,
          newRowIndex: op.newIdx,
          cells: res.cells,
        });
      } else {
        diffRows.push({
          type: 'equal',
          oldRowIndex: op.oldIdx,
          newRowIndex: op.newIdx,
          cells: res.cells,
        });
      }
      idx++;
      continue;
    }

    const dels: number[] = [];
    const ins: number[] = [];
    while (idx < rawOps.length && rawOps[idx].type !== 'equal') {
      if (rawOps[idx].type === 'delete') dels.push(rawOps[idx].oldIdx);
      else ins.push(rawOps[idx].newIdx);
      idx++;
    }

    const pairCount = Math.min(dels.length, ins.length);
    for (let k = 0; k < pairCount; k++) {
      const oldIdx = dels[k];
      const newIdx = ins[k];
      if (shouldPairTableRows(oldRows[oldIdx], newRows[newIdx], dels.length, ins.length, options)) {
        const res = compareTableRowCells(
          oldRows[oldIdx],
          newRows[newIdx],
          oldStyles[oldIdx] ?? [],
          newStyles[newIdx] ?? [],
          columnCount,
          options,
        );
        modifiedRows++;
        modifiedCells += res.modifiedCells;
        styleChangedCells += res.styleChangedCells;
        diffRows.push({
          type: 'modify',
          oldRowIndex: oldIdx,
          newRowIndex: newIdx,
          cells: res.cells,
        });
      } else {
        removedRows++;
        diffRows.push(
          buildDeletedTableRow(oldRows[oldIdx], oldStyles[oldIdx] ?? [], oldIdx, columnCount),
        );
        addedRows++;
        diffRows.push(
          buildInsertedTableRow(newRows[newIdx], newStyles[newIdx] ?? [], newIdx, columnCount),
        );
      }
    }

    for (let k = pairCount; k < dels.length; k++) {
      const oldIdx = dels[k];
      removedRows++;
      diffRows.push(
        buildDeletedTableRow(oldRows[oldIdx], oldStyles[oldIdx] ?? [], oldIdx, columnCount),
      );
    }

    for (let k = pairCount; k < ins.length; k++) {
      const newIdx = ins[k];
      addedRows++;
      diffRows.push(
        buildInsertedTableRow(newRows[newIdx], newStyles[newIdx] ?? [], newIdx, columnCount),
      );
    }
  }

  return {
    columnCount,
    rows: diffRows,
    stats: {
      addedRows,
      removedRows,
      modifiedRows,
      modifiedCells,
      styleChangedCells,
    },
  };
}

/**
 * Main document diff entry point.
 * - mode === 'text': fast text & table comparison (skips image-only blocks and ignores formatting diffs).
 * - mode === 'full': compares text, tables, paragraph/run formatting styles, and embedded images.
 */
export function computeDocumentDiff(
  rawOldBlocks: DocBlock[],
  rawNewBlocks: DocBlock[],
  options: DiffOptions = {
    mode: 'text',
    ignoreWhitespace: false,
    ignoreCase: false,
    ignoreSoftHyphen: false,
  },
): DiffResult {
  const startTime = typeof performance !== 'undefined' ? performance.now() : Date.now();
  const isFullMode = options.mode === 'full';

  // In fast text-only mode, exclude standalone image blocks.
  // When ignoreSoftHyphen is enabled, strip soft hyphens on cloned blocks so equal/insert/delete/table
  // rows, sidebar previews, search, and PDF export never render stray U+00AD glyphs or gaps.
  const oldBlocks = (isFullMode ? rawOldBlocks : rawOldBlocks.filter((b) => b.kind !== 'image')).map(
    (b) => sanitizeBlockForOptions(b, options),
  );
  const newBlocks = (isFullMode ? rawNewBlocks : rawNewBlocks.filter((b) => b.kind !== 'image')).map(
    (b) => sanitizeBlockForOptions(b, options),
  );

  const buildKey = (b: DocBlock): string => {
    if (b.kind === 'image' && b.image) {
      return `@@IMG:${b.image.hash}`;
    }
    return normalizeText(b.text, options);
  };

  const oldKeys = oldBlocks.map(buildKey);
  const newKeys = newBlocks.map(buildKey);

  const oldHashes = new Uint32Array(oldKeys.length);
  const newHashes = new Uint32Array(newKeys.length);
  for (let i = 0; i < oldKeys.length; i++) oldHashes[i] = fnv1aHash(oldKeys[i]);
  for (let j = 0; j < newKeys.length; j++) newHashes[j] = fnv1aHash(newKeys[j]);

  const rawOps: RawOp[] = [];
  patienceDiffRecursive(
    oldKeys,
    newKeys,
    oldHashes,
    newHashes,
    0,
    oldKeys.length,
    0,
    newKeys.length,
    rawOps,
  );

  const rows: DiffRow[] = [];
  const changeRowIndices: number[] = [];
  let rowId = 0;
  let equalCount = 0;
  let addedCount = 0;
  let removedCount = 0;
  let modifiedCount = 0;
  let styleOnlyCount = 0;
  let imageChangeCount = 0;

  let idx = 0;
  while (idx < rawOps.length) {
    const op = rawOps[idx];
    if (op.type === 'equal') {
      const oldBlock = oldBlocks[op.oldIdx];
      const newBlock = newBlocks[op.newIdx];
      const styleChanges = isFullMode ? describeStyleAndMediaChanges(oldBlock, newBlock) : [];

      if (styleChanges.length > 0) {
        const changeIndex = changeRowIndices.length;
        changeRowIndices.push(rows.length);
        const tableDiff =
          oldBlock.kind === 'table' && newBlock.kind === 'table'
            ? computeTableDiff(oldBlock, newBlock, options)
            : undefined;
        rows.push({
          id: rowId++,
          type: 'modify',
          oldBlock,
          newBlock,
          oldNumber: op.oldIdx + 1,
          newNumber: op.newIdx + 1,
          tableDiff,
          styleChanges,
          isStyleOnlyChange: true,
          changeIndex,
        });
        modifiedCount++;
        styleOnlyCount++;
        if (oldBlock.kind === 'image' || newBlock.kind === 'image') imageChangeCount++;
      } else {
        rows.push({
          id: rowId++,
          type: 'equal',
          oldBlock,
          newBlock,
          oldNumber: op.oldIdx + 1,
          newNumber: op.newIdx + 1,
          changeIndex: -1,
        });
        equalCount++;
      }
      idx++;
      continue;
    }

    const dels: number[] = [];
    const ins: number[] = [];
    while (idx < rawOps.length && rawOps[idx].type !== 'equal') {
      if (rawOps[idx].type === 'delete') dels.push(rawOps[idx].oldIdx);
      else ins.push(rawOps[idx].newIdx);
      idx++;
    }

    const pairCount = Math.min(dels.length, ins.length);
    for (let k = 0; k < pairCount; k++) {
      const oldIdx = dels[k];
      const newIdx = ins[k];
      const oldBlock = oldBlocks[oldIdx];
      const newBlock = newBlocks[newIdx];

      // Pair two image blocks directly into a visual side-by-side image modification
      if (oldBlock.kind === 'image' && newBlock.kind === 'image') {
        const styleChanges = describeStyleAndMediaChanges(oldBlock, newBlock);
        const changeIndex = changeRowIndices.length;
        changeRowIndices.push(rows.length);
        rows.push({
          id: rowId++,
          type: 'modify',
          oldBlock,
          newBlock,
          oldNumber: oldIdx + 1,
          newNumber: newIdx + 1,
          styleChanges,
          changeIndex,
        });
        modifiedCount++;
        imageChangeCount++;
        continue;
      }

      // Pair two table blocks directly into a structured row/cell/word table diff
      if (oldBlock.kind === 'table' && newBlock.kind === 'table') {
        const tableDiff = computeTableDiff(oldBlock, newBlock, options);
        const wordDiff = computeWordDiff(oldBlock.text, newBlock.text, options);
        const styleChanges = isFullMode ? describeStyleAndMediaChanges(oldBlock, newBlock) : [];
        const changeIndex = changeRowIndices.length;
        changeRowIndices.push(rows.length);
        rows.push({
          id: rowId++,
          type: 'modify',
          oldBlock,
          newBlock,
          oldNumber: oldIdx + 1,
          newNumber: newIdx + 1,
          oldSpans: wordDiff.oldSpans,
          newSpans: wordDiff.newSpans,
          unifiedSpans: wordDiff.unifiedSpans,
          tableDiff,
          styleChanges: styleChanges.length > 0 ? styleChanges : undefined,
          changeIndex,
        });
        modifiedCount++;
        continue;
      }

      const sim =
        oldBlock.kind !== 'image' && newBlock.kind !== 'image'
          ? quickWordSimilarity(oldBlock.text, newBlock.text)
          : 0;

      if (sim >= 0.25) {
        const wordDiff = computeWordDiff(oldBlock.text, newBlock.text, options);
        const styleChanges = isFullMode ? describeStyleAndMediaChanges(oldBlock, newBlock) : [];
        const changeIndex = changeRowIndices.length;
        changeRowIndices.push(rows.length);
        rows.push({
          id: rowId++,
          type: 'modify',
          oldBlock,
          newBlock,
          oldNumber: oldIdx + 1,
          newNumber: newIdx + 1,
          oldSpans: wordDiff.oldSpans,
          newSpans: wordDiff.newSpans,
          unifiedSpans: wordDiff.unifiedSpans,
          styleChanges: styleChanges.length > 0 ? styleChanges : undefined,
          changeIndex,
        });
        modifiedCount++;
      } else {
        const delChangeIdx = changeRowIndices.length;
        changeRowIndices.push(rows.length);
        rows.push({
          id: rowId++,
          type: 'delete',
          oldBlock,
          oldNumber: oldIdx + 1,
          changeIndex: delChangeIdx,
        });
        removedCount++;
        if (oldBlock.kind === 'image') imageChangeCount++;

        const insChangeIdx = changeRowIndices.length;
        changeRowIndices.push(rows.length);
        rows.push({
          id: rowId++,
          type: 'insert',
          newBlock,
          newNumber: newIdx + 1,
          changeIndex: insChangeIdx,
        });
        addedCount++;
        if (newBlock.kind === 'image') imageChangeCount++;
      }
    }

    for (let k = pairCount; k < dels.length; k++) {
      const oldIdx = dels[k];
      const oldBlock = oldBlocks[oldIdx];
      const changeIndex = changeRowIndices.length;
      changeRowIndices.push(rows.length);
      rows.push({
        id: rowId++,
        type: 'delete',
        oldBlock,
        oldNumber: oldIdx + 1,
        changeIndex,
      });
      removedCount++;
      if (oldBlock.kind === 'image') imageChangeCount++;
    }

    for (let k = pairCount; k < ins.length; k++) {
      const newIdx = ins[k];
      const newBlock = newBlocks[newIdx];
      const changeIndex = changeRowIndices.length;
      changeRowIndices.push(rows.length);
      rows.push({
        id: rowId++,
        type: 'insert',
        newBlock,
        newNumber: newIdx + 1,
        changeIndex,
      });
      addedCount++;
      if (newBlock.kind === 'image') imageChangeCount++;
    }
  }

  const endTime = typeof performance !== 'undefined' ? performance.now() : Date.now();
  const totalChanges = addedCount + removedCount + modifiedCount;
  const totalUnits = Math.max(equalCount + totalChanges, 1);
  const similarityPercent =
    rows.length === 0
      ? 100
      : Math.round(((equalCount + modifiedCount * 0.5) / totalUnits) * 1000) / 10;

  let oldCharCount = 0;
  let oldWordCount = 0;
  for (const block of oldBlocks) {
    const counts = countBlockCharsAndWords(block);
    oldCharCount += counts.chars;
    oldWordCount += counts.words;
  }

  let newCharCount = 0;
  let newWordCount = 0;
  for (const block of newBlocks) {
    const counts = countBlockCharsAndWords(block);
    newCharCount += counts.chars;
    newWordCount += counts.words;
  }

  let charsAdded = 0;
  let charsRemoved = 0;
  for (const row of rows) {
    if (row.type === 'insert' && row.newBlock) {
      charsAdded += countBlockCharsAndWords(row.newBlock).chars;
    } else if (row.type === 'delete' && row.oldBlock) {
      charsRemoved += countBlockCharsAndWords(row.oldBlock).chars;
    } else if (row.type === 'modify') {
      if (row.tableDiff) {
        for (const tr of row.tableDiff.rows) {
          for (const cell of tr.cells) {
            if (cell.type === 'insert') {
              charsAdded += (cell.newText ?? '').length;
            } else if (cell.type === 'delete') {
              charsRemoved += (cell.oldText ?? '').length;
            } else if (cell.type === 'modify') {
              if (cell.newSpans) {
                for (const s of cell.newSpans) {
                  if (s.type === 'insert') charsAdded += s.text.length;
                }
              }
              if (cell.oldSpans) {
                for (const s of cell.oldSpans) {
                  if (s.type === 'delete') charsRemoved += s.text.length;
                }
              }
            }
          }
        }
      } else {
        if (row.newSpans) {
          for (const s of row.newSpans) {
            if (s.type === 'insert') charsAdded += s.text.length;
          }
        }
        if (row.oldSpans) {
          for (const s of row.oldSpans) {
            if (s.type === 'delete') charsRemoved += s.text.length;
          }
        }
      }
    }
  }

  const stats: DiffStats = {
    totalRows: rows.length,
    equalCount,
    addedCount,
    removedCount,
    modifiedCount,
    styleOnlyCount,
    imageChangeCount,
    totalChanges,
    similarityPercent,
    oldCharCount,
    newCharCount,
    charDiffDelta: newCharCount - oldCharCount,
    charsAdded,
    charsRemoved,
    oldWordCount,
    newWordCount,
    wordDiffDelta: newWordCount - oldWordCount,
    diffTimeMs: Math.max(1, Math.round((endTime - startTime) * 10) / 10),
  };

  return { rows, changeRowIndices, stats };
}

function countWordsInString(text: string): number {
  const trimmed = text.trim();
  if (!trimmed) return 0;
  return trimmed.split(/\s+/).length;
}

function countBlockCharsAndWords(block: DocBlock): { chars: number; words: number } {
  if (block.kind === 'image') return { chars: 0, words: 0 };
  if (block.kind === 'table' && block.tableRows) {
    let chars = 0;
    let words = 0;
    for (const row of block.tableRows) {
      for (const cell of row) {
        chars += cell.length;
        words += countWordsInString(cell);
      }
    }
    return { chars, words };
  }
  return {
    chars: block.text.length,
    words: countWordsInString(block.text),
  };
}
