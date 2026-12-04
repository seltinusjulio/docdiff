import type { WordSpan } from '../types/diff';

export interface DisplayWhitespaceToken {
  kind: 'text' | 'tab' | 'space' | 'newline';
  text: string;
}

const WHITESPACE_ONLY_RE = /^[ \t\r\n]+$/;

function pushTextToken(out: DisplayWhitespaceToken[], text: string): void {
  if (!text) return;
  const last = out[out.length - 1];
  if (last && last.kind === 'text') {
    last.text += text;
  } else {
    out.push({ kind: 'text', text });
  }
}

/**
 * Splits a deleted or inserted diff span into display tokens so tabs and significant spaces
 * (whitespace-only spans, leading/trailing spaces, or 2+ consecutive spaces) can be rendered
 * with unmistakable visual markers (`→` for tab, `·` for space) without cluttering normal
 * single inter-word spaces inside multi-word edits.
 */
export function tokenizeChangedSpanForDisplay(text: string): DisplayWhitespaceToken[] {
  if (!text) return [];
  const normalized = text.replace(/\r\n/g, '\n');

  if (WHITESPACE_ONLY_RE.test(normalized)) {
    const out: DisplayWhitespaceToken[] = [];
    for (const ch of normalized) {
      if (ch === '\t') out.push({ kind: 'tab', text: '\t' });
      else if (ch === ' ') out.push({ kind: 'space', text: ' ' });
      else if (ch === '\n') out.push({ kind: 'newline', text: '\n' });
    }
    return out;
  }

  const out: DisplayWhitespaceToken[] = [];
  const len = normalized.length;
  let i = 0;

  while (i < len) {
    const ch = normalized[i];
    if (ch === '\t') {
      out.push({ kind: 'tab', text: '\t' });
      i++;
      continue;
    }
    if (ch === '\n') {
      out.push({ kind: 'newline', text: '\n' });
      i++;
      continue;
    }
    if (ch === ' ') {
      let end = i + 1;
      while (end < len && normalized[end] === ' ') end++;
      const count = end - i;
      const atBoundary =
        i === 0 ||
        end === len ||
        normalized[i - 1] === '\n' ||
        normalized[i - 1] === '\t' ||
        normalized[end] === '\n' ||
        normalized[end] === '\t';

      if (count > 1 || atBoundary) {
        for (let s = 0; s < count; s++) {
          out.push({ kind: 'space', text: ' ' });
        }
      } else {
        pushTextToken(out, ' ');
      }
      i = end;
      continue;
    }

    let end = i + 1;
    while (end < len && normalized[end] !== ' ' && normalized[end] !== '\t' && normalized[end] !== '\n') {
      end++;
    }
    pushTextToken(out, normalized.slice(i, end));
    i = end;
  }

  return out;
}

/**
 * Splits an unchanged span so tabs can optionally be marked subtly when comparing
 * rows that contain tab/whitespace changes (e.g., 2 tabs vs 1 tab).
 */
export function tokenizeEqualSpanForDisplay(
  text: string,
  highlightTabs: boolean,
): DisplayWhitespaceToken[] {
  if (!text) return [];
  if (!highlightTabs || !text.includes('\t')) {
    return [{ kind: 'text', text }];
  }
  const out: DisplayWhitespaceToken[] = [];
  const parts = text.split('\t');
  for (let i = 0; i < parts.length; i++) {
    if (parts[i]) out.push({ kind: 'text', text: parts[i] });
    if (i < parts.length - 1) out.push({ kind: 'tab', text: '\t' });
  }
  return out;
}

interface WhitespaceDiffCounts {
  delTabs: number;
  insTabs: number;
  delSpaces: number;
  insSpaces: number;
  hasTextDiff: boolean;
  hasLeadingChange: boolean;
}

function isLeadingChangedWs(
  spans: WordSpan[] | undefined,
  targetType: 'delete' | 'insert',
): boolean {
  if (!spans || spans.length === 0) return false;
  const first = spans[0];
  return first.type === targetType && /^[ \t]+/.test(first.text);
}

function analyzeWhitespaceDiff(
  oldSpans?: WordSpan[],
  newSpans?: WordSpan[],
): WhitespaceDiffCounts | null {
  if ((!oldSpans || oldSpans.length === 0) && (!newSpans || newSpans.length === 0)) {
    return null;
  }

  let delTabs = 0;
  let insTabs = 0;
  let delSpaces = 0;
  let insSpaces = 0;
  let hasTextDiff = false;

  const scan = (spans: WordSpan[] | undefined, targetType: 'delete' | 'insert') => {
    if (!spans) return;
    for (const s of spans) {
      if (s.type !== targetType) continue;
      for (const ch of s.text) {
        if (ch === '\t') {
          if (targetType === 'delete') delTabs++;
          else insTabs++;
        } else if (ch === ' ') {
          if (targetType === 'delete') delSpaces++;
          else insSpaces++;
        } else if (ch !== '\r' && ch !== '\n') {
          hasTextDiff = true;
        }
      }
    }
  };

  scan(oldSpans, 'delete');
  scan(newSpans, 'insert');

  const hasLeadingChange =
    isLeadingChangedWs(oldSpans, 'delete') || isLeadingChangedWs(newSpans, 'insert');

  return { delTabs, insTabs, delSpaces, insSpaces, hasTextDiff, hasLeadingChange };
}

/**
 * Returns true if a modified row contains tab differences or whitespace-only changes.
 */
export function hasWhitespaceOrTabDiff(oldSpans?: WordSpan[], newSpans?: WordSpan[]): boolean {
  const stats = analyzeWhitespaceDiff(oldSpans, newSpans);
  if (!stats) return false;
  if (stats.delTabs > 0 || stats.insTabs > 0) return true;
  if (!stats.hasTextDiff && (stats.delSpaces > 0 || stats.insSpaces > 0)) return true;
  return false;
}

function formatWsCount(tabs: number, spaces: number): string {
  const parts: string[] = [];
  if (tabs > 0) parts.push(`${tabs} tab`);
  if (spaces > 0) parts.push(`${spaces} spasi`);
  return parts.join(' + ');
}

/**
 * Builds a concise Indonesian summary describing tab/space changes on a modified row.
 * Returns null for ordinary text edits that do not involve tab or whitespace-only differences.
 */
export function describeWhitespaceDiffNote(
  oldSpans?: WordSpan[],
  newSpans?: WordSpan[],
): string | null {
  const stats = analyzeWhitespaceDiff(oldSpans, newSpans);
  if (!stats) return null;

  const { delTabs, insTabs, delSpaces, insSpaces, hasTextDiff, hasLeadingChange } = stats;
  const anyTabChange = delTabs > 0 || insTabs > 0;
  const anySpaceChange = delSpaces > 0 || insSpaces > 0;

  if (!anyTabChange && (hasTextDiff || !anySpaceChange)) {
    return null;
  }

  if (hasTextDiff) {
    // Text also changed, but tabs were explicitly added/removed/changed
    if (delTabs > 0 && insTabs === 0) {
      return hasLeadingChange
        ? `Termasuk penghapusan tab di awal paragraf (−${delTabs} tab)`
        : `Termasuk penghapusan ${delTabs} tab`;
    }
    if (insTabs > 0 && delTabs === 0) {
      return hasLeadingChange
        ? `Termasuk penambahan tab di awal paragraf (+${insTabs} tab)`
        : `Termasuk penambahan ${insTabs} tab`;
    }
    return `Termasuk perubahan tab (${delTabs} tab → ${insTabs} tab)`;
  }

  // Pure whitespace/tab difference (visible text is identical)
  if (delTabs > 0 && insSpaces > 0 && insTabs === 0 && delSpaces === 0) {
    const prefix = hasLeadingChange ? 'Tab di awal paragraf diganti spasi' : 'Tab diganti spasi';
    return `${prefix} (${delTabs} tab → ${insSpaces} spasi)`;
  }
  if (insTabs > 0 && delSpaces > 0 && delTabs === 0 && insSpaces === 0) {
    const prefix = hasLeadingChange ? 'Spasi di awal paragraf diganti tab' : 'Spasi diganti tab';
    return `${prefix} (${delSpaces} spasi → ${insTabs} tab)`;
  }
  if (insTabs > 0 && delTabs === 0 && delSpaces === 0 && insSpaces === 0) {
    const prefix = hasLeadingChange ? 'Tab di awal paragraf ditambahkan' : 'Tab ditambahkan';
    return `${prefix} (+${insTabs} tab)`;
  }
  if (delTabs > 0 && insTabs === 0 && delSpaces === 0 && insSpaces === 0) {
    const prefix = hasLeadingChange ? 'Tab di awal paragraf dihapus' : 'Tab dihapus';
    return `${prefix} (−${delTabs} tab)`;
  }
  if (delTabs > 0 && insTabs > 0 && delSpaces === 0 && insSpaces === 0) {
    const prefix = hasLeadingChange ? 'Jumlah tab di awal paragraf berubah' : 'Jumlah tab berubah';
    return `${prefix} (${delTabs} tab → ${insTabs} tab)`;
  }
  if (!anyTabChange && anySpaceChange) {
    if (delSpaces > 0 && insSpaces === 0) {
      return hasLeadingChange
        ? `Spasi di awal paragraf dihapus (−${delSpaces} spasi)`
        : `Spasi dihapus (−${delSpaces} spasi)`;
    }
    if (insSpaces > 0 && delSpaces === 0) {
      return hasLeadingChange
        ? `Spasi di awal paragraf ditambahkan (+${insSpaces} spasi)`
        : `Spasi ditambahkan (+${insSpaces} spasi)`;
    }
    return `Jumlah spasi berubah (${delSpaces} spasi → ${insSpaces} spasi)`;
  }

  const fromLabel = formatWsCount(delTabs, delSpaces) || 'kosong';
  const toLabel = formatWsCount(insTabs, insSpaces) || 'kosong';
  const prefix = hasLeadingChange ? 'Indentasi awal paragraf berubah' : 'Perbedaan tab/spasi';
  return `${prefix} (${fromLabel} → ${toLabel})`;
}
