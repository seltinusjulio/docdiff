import { strFromU8 } from 'fflate';
import type {
  BlockPrintLayout,
  DocPageHeaderFooter,
  DocPageLayout,
  TablePrintLayout,
} from '../types/diff';

/** 1 typographic point = 20 twips (OOXML dxa). */
const TWIPS_PER_PT = 20;
/** 1 typographic point = 12,700 EMUs (English Metric Units). */
const EMUS_PER_PT = 12700;

/** Default Word A4 page setup (595.3pt × 841.9pt, 1 inch / 72pt margins). */
export const DEFAULT_DOC_PAGE_LAYOUT: DocPageLayout = {
  widthPt: 595.3,
  heightPt: 841.9,
  orientation: 'portrait',
  marginTopPt: 72,
  marginRightPt: 72,
  marginBottomPt: 72,
  marginLeftPt: 72,
  headerDistancePt: 36,
  footerDistancePt: 36,
};

function round1(n: number): number {
  return Math.round(n * 10) / 10;
}

function parseTwipsAttr(attrs: string, name: string): number | undefined {
  const m = new RegExp(`\\bw:${name}=["'](-?\\d+)["']`, 'i').exec(attrs);
  if (!m) return undefined;
  const val = Number.parseInt(m[1], 10);
  return Number.isFinite(val) ? round1(val / TWIPS_PER_PT) : undefined;
}

function normalizeHexFill(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim().replace(/^#/, '');
  if (!trimmed || trimmed.toLowerCase() === 'auto' || trimmed.toLowerCase() === 'none') {
    return undefined;
  }
  if (/^[0-9a-fA-F]{6}$/.test(trimmed)) {
    return `#${trimmed.toUpperCase()}`;
  }
  return undefined;
}

function decodeXmlBasic(input: string): string {
  return input
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

function lookupArchiveCaseInsensitive(
  archive: Record<string, Uint8Array> | undefined,
  path: string,
): Uint8Array | undefined {
  if (!archive) return undefined;
  if (archive[path]) return archive[path];
  const lower = path.toLowerCase();
  for (const key of Object.keys(archive)) {
    if (key.toLowerCase() === lower) return archive[key];
  }
  return undefined;
}

function parseHeaderFooterXml(xml: string): DocPageHeaderFooter | undefined {
  const hasPageNumber =
    /\bPAGE\b/.test(xml) &&
    (/<w:instrText\b/i.test(xml) || /<w:fldSimple\b[^>]*PAGE/i.test(xml));

  const lines: string[] = [];
  let align: 'left' | 'center' | 'right' | undefined;

  const pRegex = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/gi;
  let pMatch: RegExpExecArray | null;
  while ((pMatch = pRegex.exec(xml)) !== null) {
    const pInner = pMatch[1];
    if (!align) {
      const jc = /<w:jc\b[^>]*w:val=["']([^"']+)["']/i.exec(pInner);
      if (jc) {
        const v = jc[1].toLowerCase();
        if (v === 'center') align = 'center';
        else if (v === 'right' || v === 'end') align = 'right';
        else if (v === 'left' || v === 'start') align = 'left';
      }
    }

    // Collect visible <w:t> text inside the header/footer paragraph (skipping field instructions)
    const stripped = pInner
      .replace(/<w:instrText\b[\s\S]*?<\/w:instrText>/gi, '')
      .replace(/<w:pPr\b[\s\S]*?<\/w:pPr>/gi, '');
    let text = '';
    const tRegex = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/gi;
    let tMatch: RegExpExecArray | null;
    while ((tMatch = tRegex.exec(stripped)) !== null) {
      text += decodeXmlBasic(tMatch[1]);
    }
    const clean = text.replace(/\s+/g, ' ').trim();
    if (clean && !(hasPageNumber && /^\d+$/.test(clean))) {
      lines.push(clean);
    }
  }

  if (lines.length === 0 && !hasPageNumber) return undefined;
  return {
    lines,
    ...(align ? { align } : {}),
    ...(hasPageNumber ? { hasPageNumber: true } : {}),
  };
}

/**
 * Extracts physical page size, margins, columns, and default running header/footer
 * from the document's primary `<w:sectPr>` block in `word/document.xml`.
 */
export function extractDocumentPageLayout(
  docXml: string,
  rels: Map<string, string>,
  archive?: Record<string, Uint8Array>,
): DocPageLayout {
  const layout: DocPageLayout = { ...DEFAULT_DOC_PAGE_LAYOUT };

  // Prefer the final body-level <w:sectPr> (Word stores the main document section properties at the end of <w:body>)
  const sectMatches = Array.from(docXml.matchAll(/<w:sectPr\b[^>]*>([\s\S]*?)<\/w:sectPr>/gi));
  const sectXml = sectMatches.length > 0 ? sectMatches[sectMatches.length - 1][1] : '';
  if (!sectXml) return layout;

  const pgSzMatch = /<w:pgSz\b([^>]+)\/?>/i.exec(sectXml);
  if (pgSzMatch) {
    const attrs = pgSzMatch[1];
    let w = parseTwipsAttr(attrs, 'w');
    let h = parseTwipsAttr(attrs, 'h');
    const orientMatch = /\bw:orient=["']([^"']+)["']/i.exec(attrs);
    const isLandscape = orientMatch?.[1].toLowerCase() === 'landscape';

    if (w && h && w >= 144 && h >= 144) {
      if (isLandscape && w < h) {
        const tmp = w;
        w = h;
        h = tmp;
      }
      layout.widthPt = w;
      layout.heightPt = h;
      layout.orientation = isLandscape || w > h ? 'landscape' : 'portrait';
    }
  }

  const pgMarMatch = /<w:pgMar\b([^>]+)\/?>/i.exec(sectXml);
  if (pgMarMatch) {
    const attrs = pgMarMatch[1];
    const top = parseTwipsAttr(attrs, 'top');
    const right = parseTwipsAttr(attrs, 'right');
    const bottom = parseTwipsAttr(attrs, 'bottom');
    const left = parseTwipsAttr(attrs, 'left');
    const headerDist = parseTwipsAttr(attrs, 'header');
    const footerDist = parseTwipsAttr(attrs, 'footer');

    if (top !== undefined && top >= 0) layout.marginTopPt = top;
    if (right !== undefined && right >= 0) layout.marginRightPt = right;
    if (bottom !== undefined && bottom >= 0) layout.marginBottomPt = bottom;
    if (left !== undefined && left >= 0) layout.marginLeftPt = left;
    if (headerDist !== undefined && headerDist >= 0) layout.headerDistancePt = headerDist;
    if (footerDist !== undefined && footerDist >= 0) layout.footerDistancePt = footerDist;
  }

  const colsMatch = /<w:cols\b([^>]+)\/?>/i.exec(sectXml);
  if (colsMatch) {
    const numMatch = /\bw:num=["'](\d+)["']/i.exec(colsMatch[1]);
    if (numMatch) {
      const cols = Number.parseInt(numMatch[1], 10);
      if (cols >= 2 && cols <= 4) {
        layout.columns = cols;
        const spacePt = parseTwipsAttr(colsMatch[1], 'space');
        layout.columnGapPt = spacePt !== undefined && spacePt >= 4 ? spacePt : 36;
      }
    }
  }

  // Resolve default running header & footer XML files
  const resolveRef = (tag: 'headerReference' | 'footerReference'): DocPageHeaderFooter | undefined => {
    const refs = Array.from(sectXml.matchAll(new RegExp(`<w:${tag}\\b([^>]+)\\/?>`, 'gi')));
    if (refs.length === 0) return undefined;
    const preferred =
      refs.find((r) => /\bw:type=["']default["']/i.test(r[1])) ?? refs[0];
    const rIdMatch = /\br:id=["']([^"']+)["']/i.exec(preferred[1]);
    if (!rIdMatch) return undefined;
    const archivePath = rels.get(rIdMatch[1]);
    if (!archivePath) return undefined;
    const bytes = lookupArchiveCaseInsensitive(archive, archivePath);
    if (!bytes) return undefined;
    return parseHeaderFooterXml(strFromU8(bytes));
  };

  const header = resolveRef('headerReference');
  if (header) layout.header = header;

  const footer = resolveRef('footerReference');
  if (footer) layout.footer = footer;

  return layout;
}

// ---------------------------------------------------------------------------
// Paragraph & Style Print Layout Extraction (Spacing, Indents, Breaks, Borders)
// ---------------------------------------------------------------------------

export interface ParagraphLayoutPatch {
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineHeightMultiple?: number;
  lineHeightPt?: number;
  indentLeftPt?: number;
  indentRightPt?: number;
  firstLineIndentPt?: number;
  pageBreakBefore?: boolean;
  keepWithNext?: boolean;
  shadingColor?: string;
  borderBottomColor?: string;
}

export interface StylesPrintLayoutContext {
  docDefault: ParagraphLayoutPatch;
  styles: Map<string, ParagraphLayoutPatch>;
}

export const EMPTY_STYLES_PRINT_LAYOUT: StylesPrintLayoutContext = {
  docDefault: {},
  styles: new Map(),
};

function extractPPrLayoutPatch(pPrXml: string): ParagraphLayoutPatch {
  const patch: ParagraphLayoutPatch = {};

  const spacingMatch = /<w:spacing\b([^>]+)\/?>/i.exec(pPrXml);
  if (spacingMatch) {
    const attrs = spacingMatch[1];
    const before = parseTwipsAttr(attrs, 'before');
    const after = parseTwipsAttr(attrs, 'after');
    if (before !== undefined && before >= 0) patch.spaceBeforePt = before;
    if (after !== undefined && after >= 0) patch.spaceAfterPt = after;

    const lineMatch = /\bw:line=["'](\d+)["']/i.exec(attrs);
    if (lineMatch) {
      const rawLine = Number.parseInt(lineMatch[1], 10);
      const ruleMatch = /\bw:lineRule=["']([^"']+)["']/i.exec(attrs);
      const rule = ruleMatch?.[1].toLowerCase() ?? 'auto';
      if (rawLine > 0) {
        if (rule === 'exact' || rule === 'atleast') {
          patch.lineHeightPt = round1(rawLine / TWIPS_PER_PT);
        } else {
          const mult = Math.round((rawLine / 240) * 100) / 100;
          if (mult >= 0.85 && mult <= 3.5) {
            patch.lineHeightMultiple = mult;
          }
        }
      }
    }
  }

  const indMatch = /<w:ind\b([^>]+)\/?>/i.exec(pPrXml);
  if (indMatch) {
    const attrs = indMatch[1];
    const left = parseTwipsAttr(attrs, 'left') ?? parseTwipsAttr(attrs, 'start');
    const right = parseTwipsAttr(attrs, 'right') ?? parseTwipsAttr(attrs, 'end');
    const firstLine = parseTwipsAttr(attrs, 'firstLine');
    const hanging = parseTwipsAttr(attrs, 'hanging');

    if (left !== undefined) patch.indentLeftPt = Math.max(0, left);
    if (right !== undefined) patch.indentRightPt = Math.max(0, right);
    if (firstLine !== undefined && firstLine > 0) {
      patch.firstLineIndentPt = firstLine;
    } else if (hanging !== undefined && hanging > 0) {
      patch.firstLineIndentPt = -hanging;
    }
  }

  if (/<w:pageBreakBefore(?:\s[^>]*?(?!w:val=["'](?:0|false)["'])[^>]*?)?\/?>/i.test(pPrXml)) {
    if (!/<w:pageBreakBefore\b[^>]*w:val=["'](?:0|false)["']/i.test(pPrXml)) {
      patch.pageBreakBefore = true;
    }
  }

  if (/<w:keepNext(?:\s[^>]*?)?\/?>/i.test(pPrXml)) {
    if (!/<w:keepNext\b[^>]*w:val=["'](?:0|false)["']/i.test(pPrXml)) {
      patch.keepWithNext = true;
    }
  }

  const shdMatch = /<w:shd\b([^>]+)\/?>/i.exec(pPrXml);
  if (shdMatch) {
    const fillMatch = /\bw:fill=["']([^"']+)["']/i.exec(shdMatch[1]);
    const color = normalizeHexFill(fillMatch?.[1]);
    if (color && color !== '#FFFFFF') {
      patch.shadingColor = color;
    }
  }

  const pBdrMatch = /<w:pBdr\b[^>]*>([\s\S]*?)<\/w:pBdr>/i.exec(pPrXml);
  if (pBdrMatch) {
    const bottomMatch = /<w:bottom\b([^>]+)\/?>/i.exec(pBdrMatch[1]);
    if (bottomMatch && !/\bw:val=["'](?:none|nil)["']/i.test(bottomMatch[1])) {
      const colMatch = /\bw:color=["']([^"']+)["']/i.exec(bottomMatch[1]);
      patch.borderBottomColor = normalizeHexFill(colMatch?.[1]) ?? '#94A3B8';
    }
  }

  return patch;
}

function mergeLayoutPatches(
  base: ParagraphLayoutPatch,
  override: ParagraphLayoutPatch,
): ParagraphLayoutPatch {
  return {
    ...base,
    ...override,
  };
}

/**
 * Parses `word/styles.xml` paragraph layout rules (`<w:spacing>`, `<w:ind>`, `<w:keepNext>`,
 * `<w:pageBreakBefore>`, shading, borders) with `<w:basedOn>` inheritance.
 */
export function parseStylesPrintLayoutContext(stylesXml: string): StylesPrintLayoutContext {
  if (!stylesXml) return EMPTY_STYLES_PRINT_LAYOUT;

  let docDefault: ParagraphLayoutPatch = {};
  const pPrDefaultMatch = /<w:pPrDefault\b[^>]*>([\s\S]*?)<\/w:pPrDefault>/i.exec(stylesXml);
  if (pPrDefaultMatch) {
    const pPrMatch = /<w:pPr\b[^>]*>([\s\S]*?)<\/w:pPr>/i.exec(pPrDefaultMatch[1]);
    if (pPrMatch) {
      docDefault = extractPPrLayoutPatch(pPrMatch[1]);
    }
  }

  const rawById = new Map<string, { patch: ParagraphLayoutPatch; basedOn?: string }>();
  const styleRegex = /<w:style\b([^>]+)>([\s\S]*?)<\/w:style>/gi;
  let m: RegExpExecArray | null;
  while ((m = styleRegex.exec(stylesXml)) !== null) {
    const attrs = m[1];
    if (!/\bw:type=["']paragraph["']/i.test(attrs)) continue;
    const idMatch = /\bw:styleId=["']([^"']+)["']/i.exec(attrs);
    if (!idMatch) continue;
    const styleId = idMatch[1].toLowerCase();
    const inner = m[2];
    const basedOnMatch = /<w:basedOn\b[^>]*w:val=["']([^"']+)["']/i.exec(inner);
    const pPrMatch = /<w:pPr\b[^>]*>([\s\S]*?)<\/w:pPr>/i.exec(inner);
    rawById.set(styleId, {
      patch: pPrMatch ? extractPPrLayoutPatch(pPrMatch[1]) : {},
      basedOn: basedOnMatch?.[1].toLowerCase(),
    });
  }

  const resolved = new Map<string, ParagraphLayoutPatch>();
  const resolveStyle = (styleId: string, depth = 0): ParagraphLayoutPatch => {
    const cached = resolved.get(styleId);
    if (cached) return cached;
    const entry = rawById.get(styleId);
    if (!entry || depth > 8) return docDefault;
    const parent = entry.basedOn ? resolveStyle(entry.basedOn, depth + 1) : docDefault;
    const merged = mergeLayoutPatches(parent, entry.patch);
    resolved.set(styleId, merged);
    return merged;
  };

  for (const id of rawById.keys()) {
    resolveStyle(id);
  }

  return { docDefault, styles: resolved };
}

// ---------------------------------------------------------------------------
// Numbering & Bullet List Tracker (word/numbering.xml)
// ---------------------------------------------------------------------------

interface NumLevelDef {
  numFmt: string;
  lvlText: string;
  start: number;
  indentLeftPt?: number;
}

function toRoman(num: number): string {
  const table: Array<[number, string]> = [
    [1000, 'm'],
    [900, 'cm'],
    [500, 'd'],
    [400, 'cd'],
    [100, 'c'],
    [90, 'xc'],
    [50, 'l'],
    [40, 'xl'],
    [10, 'x'],
    [9, 'ix'],
    [5, 'v'],
    [4, 'iv'],
    [1, 'i'],
  ];
  let n = Math.max(1, Math.min(3999, num));
  let out = '';
  for (const [val, sym] of table) {
    while (n >= val) {
      out += sym;
      n -= val;
    }
  }
  return out;
}

function toAlpha(num: number): string {
  let n = Math.max(1, num);
  let out = '';
  while (n > 0) {
    n--;
    out = String.fromCharCode(97 + (n % 26)) + out;
    n = Math.floor(n / 26);
  }
  return out;
}

function formatCounter(numFmt: string, value: number, ilvl: number): string {
  switch (numFmt) {
    case 'bullet':
      if (ilvl === 1) return '◦';
      if (ilvl >= 2) return '▪';
      return '•';
    case 'lowerLetter':
      return toAlpha(value);
    case 'upperLetter':
      return toAlpha(value).toUpperCase();
    case 'lowerRoman':
      return toRoman(value);
    case 'upperRoman':
      return toRoman(value).toUpperCase();
    case 'none':
      return '';
    default:
      return String(value);
  }
}

export class DocxNumberingTracker {
  private readonly numToAbstract = new Map<string, string>();
  private readonly abstractLevels = new Map<string, Map<number, NumLevelDef>>();
  private readonly counters = new Map<string, number[]>();

  constructor(numberingXml?: string) {
    if (!numberingXml) return;

    const absRegex = /<w:abstractNum\b([^>]+)>([\s\S]*?)<\/w:abstractNum>/gi;
    let m: RegExpExecArray | null;
    while ((m = absRegex.exec(numberingXml)) !== null) {
      const idMatch = /\bw:abstractNumId=["']([^"']+)["']/i.exec(m[1]);
      if (!idMatch) continue;
      const absId = idMatch[1];
      const levels = new Map<number, NumLevelDef>();

      const lvlRegex = /<w:lvl\b([^>]+)>([\s\S]*?)<\/w:lvl>/gi;
      let lm: RegExpExecArray | null;
      while ((lm = lvlRegex.exec(m[2])) !== null) {
        const ilvlMatch = /\bw:ilvl=["'](\d+)["']/i.exec(lm[1]);
        if (!ilvlMatch) continue;
        const ilvl = Number.parseInt(ilvlMatch[1], 10);
        const body = lm[2];
        const fmtMatch = /<w:numFmt\b[^>]*w:val=["']([^"']+)["']/i.exec(body);
        const txtMatch = /<w:lvlText\b[^>]*w:val=["']([^"']*)["']/i.exec(body);
        const startMatch = /<w:start\b[^>]*w:val=["'](\d+)["']/i.exec(body);
        const indMatch = /<w:ind\b([^>]+)\/?>/i.exec(body);
        const indentLeftPt = indMatch
          ? (parseTwipsAttr(indMatch[1], 'left') ?? parseTwipsAttr(indMatch[1], 'start'))
          : undefined;

        levels.set(ilvl, {
          numFmt: fmtMatch?.[1] ?? 'decimal',
          lvlText: decodeXmlBasic(txtMatch?.[1] ?? '%1.'),
          start: startMatch ? Number.parseInt(startMatch[1], 10) : 1,
          indentLeftPt,
        });
      }
      this.abstractLevels.set(absId, levels);
    }

    const numRegex = /<w:num\b([^>]+)>([\s\S]*?)<\/w:num>/gi;
    while ((m = numRegex.exec(numberingXml)) !== null) {
      const idMatch = /\bw:numId=["']([^"']+)["']/i.exec(m[1]);
      const absMatch = /<w:abstractNumId\b[^>]*w:val=["']([^"']+)["']/i.exec(m[2]);
      if (idMatch && absMatch) {
        this.numToAbstract.set(idMatch[1], absMatch[1]);
      }
    }
  }

  resolve(numId: string, ilvl: number): { marker: string; indentLeftPt?: number } {
    const absId = this.numToAbstract.get(numId);
    const levels = absId ? this.abstractLevels.get(absId) : undefined;
    const levelDef = levels?.get(ilvl);

    if (!levelDef) {
      // Fallback bullet when numbering.xml is omitted
      return {
        marker: ilvl === 0 ? '•' : ilvl === 1 ? '◦' : '▪',
        indentLeftPt: (ilvl + 1) * 18,
      };
    }

    if (levelDef.numFmt === 'bullet') {
      return {
        marker: formatCounter('bullet', 1, ilvl),
        indentLeftPt: levelDef.indentLeftPt,
      };
    }

    let state = this.counters.get(numId);
    if (!state) {
      state = [];
      this.counters.set(numId, state);
    }

    // Increment current level and reset deeper sub-levels
    if (state[ilvl] === undefined) {
      state[ilvl] = levelDef.start;
    } else {
      state[ilvl] += 1;
    }
    for (let d = ilvl + 1; d < state.length; d++) {
      state[d] = undefined as unknown as number;
    }

    // Format lvlText template (e.g. "%1." or "%1.%2)")
    let marker = levelDef.lvlText;
    marker = marker.replace(/%(\d+)/g, (_, levelStr: string) => {
      const lvlIdx = Number.parseInt(levelStr, 10) - 1;
      const def = levels?.get(lvlIdx) ?? levelDef;
      const val = state?.[lvlIdx] ?? def.start;
      return formatCounter(def.numFmt, val, lvlIdx);
    });

    return {
      marker: marker.trim() || `${state[ilvl]}.`,
      indentLeftPt: levelDef.indentLeftPt,
    };
  }
}

/**
 * Checks whether a raw `<w:p>` fragment carries an explicit page break
 * (`<w:pageBreakBefore/>` or `<w:br w:type="page"/>`) or Word's saved
 * soft page break (`<w:lastRenderedPageBreak/>`).
 */
export function detectParagraphBreaks(pXml: string): {
  explicitBreak: boolean;
  renderedBreak: boolean;
} {
  const explicitBreak =
    /<w:br\b[^>]*w:type=["']page["']/i.test(pXml) ||
    (/<w:pageBreakBefore\b/i.test(pXml) &&
      !/<w:pageBreakBefore\b[^>]*w:val=["'](?:0|false)["']/i.test(pXml));
  const renderedBreak = /<w:lastRenderedPageBreak\b/i.test(pXml);
  return { explicitBreak, renderedBreak };
}

/**
 * Extracts merged Word print-layout properties for a single `<w:p>` fragment.
 */
export function extractParagraphPrintLayout(
  pXml: string,
  stylesLayout: StylesPrintLayoutContext,
  numberingTracker: DocxNumberingTracker,
  pendingBreakBefore = false,
  pendingRenderedBreak = false,
  extraSpaceBeforePt = 0,
): BlockPrintLayout | undefined {
  const pPrMatch = /<w:pPr\b[^>]*>([\s\S]*?)<\/w:pPr>/i.exec(pXml);
  const pPrXml = pPrMatch ? pPrMatch[1] : '';

  const styleIdMatch = /<w:pStyle\b[^>]*w:val=["']([^"']+)["']/i.exec(pPrXml);
  const styleId = styleIdMatch?.[1].toLowerCase();
  const basePatch =
    (styleId ? stylesLayout.styles.get(styleId) : undefined) ??
    stylesLayout.styles.get('normal') ??
    stylesLayout.docDefault;

  const directPatch = pPrXml ? extractPPrLayoutPatch(pPrXml) : {};
  const merged = mergeLayoutPatches(basePatch, directPatch);

  const breaks = detectParagraphBreaks(pXml);
  const out: BlockPrintLayout = {};

  const spaceBefore = (merged.spaceBeforePt ?? 0) + extraSpaceBeforePt;
  if (spaceBefore > 0) out.spaceBeforePt = round1(spaceBefore);
  if (merged.spaceAfterPt !== undefined) out.spaceAfterPt = merged.spaceAfterPt;
  if (merged.lineHeightMultiple !== undefined) out.lineHeightMultiple = merged.lineHeightMultiple;
  if (merged.lineHeightPt !== undefined) out.lineHeightPt = merged.lineHeightPt;
  if (merged.indentLeftPt !== undefined && merged.indentLeftPt > 0) {
    out.indentLeftPt = merged.indentLeftPt;
  }
  if (merged.indentRightPt !== undefined && merged.indentRightPt > 0) {
    out.indentRightPt = merged.indentRightPt;
  }
  if (merged.firstLineIndentPt !== undefined && merged.firstLineIndentPt !== 0) {
    out.firstLineIndentPt = merged.firstLineIndentPt;
  }
  if (merged.pageBreakBefore || pendingBreakBefore || breaks.explicitBreak) {
    out.pageBreakBefore = true;
  }
  if (pendingRenderedBreak || breaks.renderedBreak) {
    out.lastRenderedPageBreak = true;
  }
  if (merged.keepWithNext) out.keepWithNext = true;
  if (merged.shadingColor) out.shadingColor = merged.shadingColor;
  if (merged.borderBottomColor) out.borderBottomColor = merged.borderBottomColor;

  // List numbering resolution
  const numPrMatch = /<w:numPr\b[^>]*>([\s\S]*?)<\/w:numPr>/i.exec(pPrXml);
  if (numPrMatch) {
    const ilvlMatch = /<w:ilvl\b[^>]*w:val=["'](\d+)["']/i.exec(numPrMatch[1]);
    const numIdMatch = /<w:numId\b[^>]*w:val=["']([^"']+)["']/i.exec(numPrMatch[1]);
    if (numIdMatch && numIdMatch[1] !== '0') {
      const ilvl = ilvlMatch ? Number.parseInt(ilvlMatch[1], 10) : 0;
      const resolved = numberingTracker.resolve(numIdMatch[1], ilvl);
      out.listLevel = ilvl;
      if (resolved.marker) out.listMarker = resolved.marker;
      if (out.indentLeftPt === undefined && resolved.indentLeftPt !== undefined) {
        out.indentLeftPt = resolved.indentLeftPt;
      }
    }
  }

  return Object.keys(out).length > 0 ? out : undefined;
}

/**
 * Extracts `<w:tblGrid>` column widths, `<w:tblBorders>`, per-cell `<w:shd>` shading,
 * and `<w:gridSpan>` horizontal spans from a `<w:tbl>` XML fragment.
 */
export function extractTablePrintLayout(tblXml: string): TablePrintLayout | undefined {
  const layout: TablePrintLayout = {};

  // Column widths from <w:tblGrid><w:gridCol w:w="..."/>
  const gridMatch = /<w:tblGrid\b[^>]*>([\s\S]*?)<\/w:tblGrid>/i.exec(tblXml);
  if (gridMatch) {
    const widths: number[] = [];
    const colRegex = /<w:gridCol\b([^>]+)\/?>/gi;
    let cm: RegExpExecArray | null;
    while ((cm = colRegex.exec(gridMatch[1])) !== null) {
      const wPt = parseTwipsAttr(cm[1], 'w');
      if (wPt !== undefined && wPt > 0) widths.push(wPt);
    }
    if (widths.length > 0) {
      layout.colWidthsPt = widths;
    }
  }

  // Table borders from <w:tblPr><w:tblBorders>
  const tblPrMatch = /<w:tblPr\b[^>]*>([\s\S]*?)<\/w:tblPr>/i.exec(tblXml);
  if (tblPrMatch) {
    const bordersMatch = /<w:tblBorders\b[^>]*>([\s\S]*?)<\/w:tblBorders>/i.exec(tblPrMatch[1]);
    if (bordersMatch) {
      const bXml = bordersMatch[1];
      const borderTags = Array.from(bXml.matchAll(/<w:(?:top|bottom|left|right|insideH|insideV)\b([^>]+)\/?>/gi));
      if (borderTags.length > 0) {
        const hasAnyVisible = borderTags.some(
          (t) => !/\bw:val=["'](?:none|nil)["']/i.test(t[1]),
        );
        layout.hasBorders = hasAnyVisible;
        for (const t of borderTags) {
          if (/\bw:val=["'](?:none|nil)["']/i.test(t[1])) continue;
          const colMatch = /\bw:color=["']([^"']+)["']/i.exec(t[1]);
          const hex = normalizeHexFill(colMatch?.[1]);
          if (hex) {
            layout.borderColor = hex;
            break;
          }
        }
      }
    }
  }

  // Per-cell shading and colSpan
  const cellShading: Array<Array<string | undefined>> = [];
  const cellColSpans: Array<Array<number>> = [];
  let hasAnyShading = false;
  let hasAnySpan = false;

  const trRegex = /<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/gi;
  let trMatch: RegExpExecArray | null;
  while ((trMatch = trRegex.exec(tblXml)) !== null) {
    const rowShd: Array<string | undefined> = [];
    const rowSpan: number[] = [];
    const tcRegex = /<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/gi;
    let tcMatch: RegExpExecArray | null;
    while ((tcMatch = tcRegex.exec(trMatch[1])) !== null) {
      const tcPrMatch = /<w:tcPr\b[^>]*>([\s\S]*?)<\/w:tcPr>/i.exec(tcMatch[1]);
      const tcPr = tcPrMatch ? tcPrMatch[1] : '';

      const shdMatch = /<w:shd\b([^>]+)\/?>/i.exec(tcPr);
      const fillMatch = shdMatch ? /\bw:fill=["']([^"']+)["']/i.exec(shdMatch[1]) : null;
      const fill = normalizeHexFill(fillMatch?.[1]);
      if (fill && fill !== '#FFFFFF') {
        hasAnyShading = true;
        rowShd.push(fill);
      } else {
        rowShd.push(undefined);
      }

      const spanMatch = /<w:gridSpan\b[^>]*w:val=["'](\d+)["']/i.exec(tcPr);
      const span = spanMatch ? Math.max(1, Number.parseInt(spanMatch[1], 10)) : 1;
      if (span > 1) hasAnySpan = true;
      rowSpan.push(span);
    }
    if (rowShd.length > 0) {
      cellShading.push(rowShd);
      cellColSpans.push(rowSpan);
    }
  }

  if (hasAnyShading) layout.cellShading = cellShading;
  if (hasAnySpan) layout.cellColSpans = cellColSpans;

  return Object.keys(layout).length > 0 ? layout : undefined;
}

/**
 * Extracts exact print image width & height (in points) from `<wp:extent cx cy>`
 * or `<a:ext cx cy>` inside a paragraph XML fragment.
 */
export function extractImageExtentPt(
  pXml: string,
): { widthPt?: number; heightPt?: number } {
  const extentMatch =
    /<wp:extent\b([^>]+)\/?>/i.exec(pXml) ?? /<a:ext\b([^>]+)\/?>/i.exec(pXml);
  if (!extentMatch) return {};
  const attrs = extentMatch[1];
  const cxMatch = /\bcx=["'](\d+)["']/i.exec(attrs);
  const cyMatch = /\bcy=["'](\d+)["']/i.exec(attrs);
  const cx = cxMatch ? Number.parseInt(cxMatch[1], 10) : 0;
  const cy = cyMatch ? Number.parseInt(cyMatch[1], 10) : 0;
  if (cx <= 0 || cy <= 0) return {};
  return {
    widthPt: round1(cx / EMUS_PER_PT),
    heightPt: round1(cy / EMUS_PER_PT),
  };
}
