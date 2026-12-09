import { strFromU8 } from 'fflate';
import type {
  BlockPrintLayout,
  BlockStyle,
  BorderSideStyle,
  BoxBorders,
  DocPageHeaderFooter,
  DocPageLayout,
  HeaderFooterParagraph,
  TableBorders,
  TablePrintLayout,
  TabStopDef,
} from '../types/diff';

/** 1 typographic point = 20 twips (OOXML dxa). */
const TWIPS_PER_PT = 20;
/** 1 typographic point = 12,700 EMUs (English Metric Units). */
const EMUS_PER_PT = 12700;
/** Word default table cell padding: 0pt top/bottom, 108 dxa (5.4pt) left/right. */
export const WORD_DEFAULT_CELL_MARGIN_PT = {
  top: 0,
  right: 5.4,
  bottom: 0,
  left: 5.4,
} as const;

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
  defaultTabStopPt: 36,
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

// ---------------------------------------------------------------------------
// Document Settings Extraction (word/settings.xml)
// ---------------------------------------------------------------------------

export interface DocxSettingsContext {
  defaultTabStopPt: number;
  evenAndOddHeaders: boolean;
}

export const DEFAULT_DOCX_SETTINGS: DocxSettingsContext = {
  defaultTabStopPt: 36,
  evenAndOddHeaders: false,
};

export function parseDocxSettings(settingsXml?: string): DocxSettingsContext {
  if (!settingsXml) return DEFAULT_DOCX_SETTINGS;
  let defaultTabStopPt = 36;
  const tabMatch = /<w:defaultTabStop\b([^>]+)\/?>/i.exec(settingsXml);
  if (tabMatch) {
    const val = parseTwipsAttr(tabMatch[1], 'val');
    if (val !== undefined && val >= 6 && val <= 288) {
      defaultTabStopPt = val;
    }
  }
  const evenOddMatch = /<w:evenAndOddHeaders(?:\s([^>]*))?\/?>/i.exec(settingsXml);
  const evenAndOddHeaders = Boolean(
    evenOddMatch && !/\bw:val=["'](?:0|false)["']/i.test(evenOddMatch[1] ?? ''),
  );
  return { defaultTabStopPt, evenAndOddHeaders };
}

// ---------------------------------------------------------------------------
// OOXML Border & Tab Stop Parsing Helpers
// ---------------------------------------------------------------------------

function mapBorderValToStyle(valRaw?: string): BorderSideStyle['style'] {
  const val = (valRaw ?? 'single').toLowerCase();
  if (val === 'none' || val === 'nil') return 'none';
  if (val === 'double' || val === 'triple') return 'double';
  if (val === 'dotted') return 'dotted';
  if (val.includes('dash') || val.includes('dot')) return 'dashed';
  return 'single';
}

export function parseBorderSideAttrs(attrs: string): BorderSideStyle {
  const valMatch = /\bw:val=["']([^"']+)["']/i.exec(attrs);
  const style = mapBorderValToStyle(valMatch?.[1]);
  if (style === 'none') {
    return { style: 'none', widthPt: 0, color: 'transparent' };
  }
  const szMatch = /\bw:sz=["'](\d+)["']/i.exec(attrs);
  // OOXML border w:sz is measured in eighths of a point (e.g., 4 = 0.5pt, 8 = 1pt)
  const rawEighths = szMatch ? Number.parseInt(szMatch[1], 10) : 4;
  const widthPt = Math.min(6, Math.max(0.5, Math.round((rawEighths / 8) * 100) / 100));
  const colMatch = /\bw:color=["']([^"']+)["']/i.exec(attrs);
  const color = normalizeHexFill(colMatch?.[1]) ?? '#1E293B';
  return { style, widthPt, color };
}

function parseBoxBordersFromXml(bordersInnerXml: string): BoxBorders | undefined {
  const out: BoxBorders = {};
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const m = new RegExp(`<w:${side}\\b([^>]+)\\/?>`, 'i').exec(bordersInnerXml);
    if (m) {
      out[side] = parseBorderSideAttrs(m[1]);
    }
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

function parseTableBordersFromXml(bordersInnerXml: string): TableBorders | undefined {
  const out: TableBorders = {};
  for (const side of ['top', 'right', 'bottom', 'left', 'insideH', 'insideV'] as const) {
    const m = new RegExp(`<w:${side}\\b([^>]+)\\/?>`, 'i').exec(bordersInnerXml);
    if (m) {
      out[side] = parseBorderSideAttrs(m[1]);
    }
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

function parseCellMarginXml(
  marInnerXml: string,
): Partial<{ top: number; right: number; bottom: number; left: number }> | undefined {
  const out: Partial<{ top: number; right: number; bottom: number; left: number }> = {};
  const mapSide = (tags: string[], key: 'top' | 'right' | 'bottom' | 'left') => {
    for (const tag of tags) {
      const m = new RegExp(`<w:${tag}\\b([^>]+)\\/?>`, 'i').exec(marInnerXml);
      if (m) {
        const w = parseTwipsAttr(m[1], 'w');
        if (w !== undefined && w >= 0) {
          out[key] = w;
          return;
        }
      }
    }
  };
  mapSide(['top'], 'top');
  mapSide(['right', 'end'], 'right');
  mapSide(['bottom'], 'bottom');
  mapSide(['left', 'start'], 'left');
  return Object.keys(out).length > 0 ? out : undefined;
}

interface RawTabOp {
  posPt: number;
  clear?: boolean;
  align: TabStopDef['align'];
  leader?: TabStopDef['leader'];
}

function extractTabsFromPPr(pPrXml: string): RawTabOp[] | undefined {
  const tabsMatch = /<w:tabs\b[^>]*>([\s\S]*?)<\/w:tabs>/i.exec(pPrXml);
  if (!tabsMatch) return undefined;
  const ops: RawTabOp[] = [];
  const tabRegex = /<w:tab\b([^>]+)\/?>/gi;
  let tm: RegExpExecArray | null;
  while ((tm = tabRegex.exec(tabsMatch[1])) !== null) {
    const attrs = tm[1];
    const posPt = parseTwipsAttr(attrs, 'pos');
    if (posPt === undefined || posPt < 0) continue;
    const valMatch = /\bw:val=["']([^"']+)["']/i.exec(attrs);
    const val = (valMatch?.[1] ?? 'left').toLowerCase();
    if (val === 'clear') {
      ops.push({ posPt, clear: true, align: 'left' });
      continue;
    }
    let align: TabStopDef['align'] = 'left';
    if (val === 'right' || val === 'end') align = 'right';
    else if (val === 'center') align = 'center';
    else if (val === 'decimal') align = 'decimal';

    const leaderMatch = /\bw:leader=["']([^"']+)["']/i.exec(attrs);
    const lVal = leaderMatch?.[1].toLowerCase();
    let leader: TabStopDef['leader'];
    if (lVal === 'dot') leader = 'dot';
    else if (lVal === 'hyphen') leader = 'hyphen';
    else if (lVal === 'underscore' || lVal === 'heavy') leader = 'underscore';

    ops.push({ posPt, align, ...(leader ? { leader } : {}) });
  }
  return ops.length > 0 ? ops : undefined;
}

function mergeTabStops(
  base: TabStopDef[] | undefined,
  ops: RawTabOp[] | undefined,
): TabStopDef[] | undefined {
  if (!ops || ops.length === 0) return base;
  const byPos = new Map<number, TabStopDef>();
  if (base) {
    for (const t of base) {
      byPos.set(t.posPt, t);
    }
  }
  for (const op of ops) {
    if (op.clear) {
      byPos.delete(op.posPt);
    } else {
      byPos.set(op.posPt, {
        posPt: op.posPt,
        align: op.align,
        ...(op.leader ? { leader: op.leader } : {}),
      });
    }
  }
  const sorted = Array.from(byPos.values()).toSorted((a, b) => a.posPt - b.posPt);
  return sorted.length > 0 ? sorted : undefined;
}

// ---------------------------------------------------------------------------
// Running Header & Footer Extraction (Rich Paragraphs, Tabs, Borders, Fields)
// ---------------------------------------------------------------------------

function extractSimpleRunStyle(rPrXml: string): BlockStyle | undefined {
  if (!rPrXml) return undefined;
  const style: BlockStyle = {};
  if (/<w:b(?:\s|>|\/)/i.test(rPrXml) && !/<w:b\b[^>]*w:val=["'](?:0|false)["']/i.test(rPrXml)) {
    style.bold = true;
  }
  if (/<w:i(?:\s|>|\/)/i.test(rPrXml) && !/<w:i\b[^>]*w:val=["'](?:0|false)["']/i.test(rPrXml)) {
    style.italic = true;
  }
  const sz = /<w:sz\b[^>]*w:val=["'](\d+(?:\.\d+)?)["']/i.exec(rPrXml);
  if (sz) {
    const pt = Number.parseFloat(sz[1]) / 2;
    if (Number.isFinite(pt) && pt > 0) style.fontSizePt = pt;
  }
  const col = /<w:color\b[^>]*w:val=["']([^"']+)["']/i.exec(rPrXml);
  const hex = normalizeHexFill(col?.[1]);
  if (hex) style.color = hex;
  const font = /<w:rFonts\b[^>]*w:(?:ascii|hAnsi)=["']([^"']+)["']/i.exec(rPrXml);
  if (font) style.fontFamily = decodeXmlBasic(font[1]).trim() || undefined;
  return Object.keys(style).length > 0 ? style : undefined;
}

function parseHeaderFooterXml(xml: string): DocPageHeaderFooter | undefined {
  const hasPageNumber =
    /\bPAGE\b/.test(xml) &&
    (/<w:instrText\b/i.test(xml) || /<w:fldSimple\b[^>]*PAGE/i.test(xml));
  const hasNumPages =
    /\bNUMPAGES\b/.test(xml) &&
    (/<w:instrText\b/i.test(xml) || /<w:fldSimple\b[^>]*NUMPAGES/i.test(xml));

  const lines: string[] = [];
  const paragraphs: HeaderFooterParagraph[] = [];
  let align: 'left' | 'center' | 'right' | undefined;

  const pRegex = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/gi;
  let pMatch: RegExpExecArray | null;
  while ((pMatch = pRegex.exec(xml)) !== null) {
    const pInner = pMatch[1];
    const pPrXml = /<w:pPr\b[^>]*>([\s\S]*?)<\/w:pPr>/i.exec(pInner)?.[1] ?? '';

    let pAlign: HeaderFooterParagraph['align'];
    const jc = /<w:jc\b[^>]*w:val=["']([^"']+)["']/i.exec(pPrXml);
    if (jc) {
      const v = jc[1].toLowerCase();
      if (v === 'center') pAlign = 'center';
      else if (v === 'right' || v === 'end') pAlign = 'right';
      else if (v === 'left' || v === 'start') pAlign = 'left';
      else if (v === 'both') pAlign = 'justify';
    }
    if (!align && (pAlign === 'left' || pAlign === 'center' || pAlign === 'right')) {
      align = pAlign;
    }

    const pHasPage =
      /\bPAGE\b/.test(pInner) &&
      (/<w:instrText\b/i.test(pInner) || /<w:fldSimple\b[^>]*PAGE/i.test(pInner));
    const pHasNumPages =
      /\bNUMPAGES\b/.test(pInner) &&
      (/<w:instrText\b/i.test(pInner) || /<w:fldSimple\b[^>]*NUMPAGES/i.test(pInner));

    const pBdrXml = /<w:pBdr\b[^>]*>([\s\S]*?)<\/w:pBdr>/i.exec(pPrXml)?.[1];
    const borders = pBdrXml ? parseBoxBordersFromXml(pBdrXml) : undefined;
    const rawTabs = extractTabsFromPPr(pPrXml);
    const tabs = mergeTabStops(undefined, rawTabs);

    // Walk runs in order, replacing PAGE / NUMPAGES field spans with placeholders while preserving tabs
    const withoutPPr = pInner
      .replace(/<w:pPr\b[\s\S]*?<\/w:pPr>/gi, '')
      .replace(
        /<w:fldSimple\b[^>]*w:instr=["'][^"']*\bNUMPAGES\b[^"']*["'][^>]*>[\s\S]*?<\/w:fldSimple>/gi,
        '<w:r><w:t>{{NUMPAGES}}</w:t></w:r>',
      )
      .replace(
        /<w:fldSimple\b[^>]*w:instr=["'][^"']*\bPAGE\b[^"']*["'][^>]*>[\s\S]*?<\/w:fldSimple>/gi,
        '<w:r><w:t>{{PAGE}}</w:t></w:r>',
      );
    const strippedInstr = withoutPPr.replace(/<w:instrText\b[\s\S]*?<\/w:instrText>/gi, '');
    let textWithTabs = '';
    let firstStyle: BlockStyle | undefined;

    const rRegex = /<w:r(?:\s[^>]*?[^/])?>([\s\S]*?)<\/w:r>/gi;
    let rm: RegExpExecArray | null;
    let inFieldMode: 'none' | 'begin' | 'separate' = 'none';
    let fieldKind: 'PAGE' | 'NUMPAGES' | 'OTHER' = 'OTHER';

    while ((rm = rRegex.exec(withoutPPr)) !== null) {
      const rBody = rm[1];
      const fldChar = /<w:fldChar\b[^>]*w:fldCharType=["']([^"']+)["']/i.exec(rBody);
      if (fldChar) {
        const fType = fldChar[1].toLowerCase();
        if (fType === 'begin') {
          inFieldMode = 'begin';
          fieldKind = 'OTHER';
        } else if (fType === 'separate') {
          inFieldMode = 'separate';
          if (fieldKind === 'PAGE') textWithTabs += '{{PAGE}}';
          else if (fieldKind === 'NUMPAGES') textWithTabs += '{{NUMPAGES}}';
        } else if (fType === 'end') {
          inFieldMode = 'none';
          fieldKind = 'OTHER';
        }
        continue;
      }

      if (inFieldMode === 'begin') {
        if (/\bNUMPAGES\b/i.test(rBody)) fieldKind = 'NUMPAGES';
        else if (/\bPAGE\b/i.test(rBody)) fieldKind = 'PAGE';
        continue;
      }

      // Skip cached numeric text inside PAGE/NUMPAGES field result
      if (inFieldMode === 'separate' && (fieldKind === 'PAGE' || fieldKind === 'NUMPAGES')) {
        continue;
      }

      if (!firstStyle) {
        const rPr = /<w:rPr\b[^>]*>([\s\S]*?)<\/w:rPr>/i.exec(rBody)?.[1];
        if (rPr) firstStyle = extractSimpleRunStyle(rPr);
      }

      const tokenRe = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\b[^>]*\/?>|<w:ptab\b[^>]*\/?>/gi;
      let tok: RegExpExecArray | null;
      while ((tok = tokenRe.exec(rBody)) !== null) {
        if (tok[1] !== undefined) textWithTabs += decodeXmlBasic(tok[1]);
        else textWithTabs += '\t';
      }
    }

    // Fallback for <w:fldSimple w:instr="PAGE">
    if (pHasPage && !textWithTabs.includes('{{PAGE}}')) {
      textWithTabs = textWithTabs ? `${textWithTabs} {{PAGE}}` : '{{PAGE}}';
    }

    // Legacy plain-line extraction for backward-compatible tests
    let plainText = '';
    const tRegex = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/gi;
    let tMatch: RegExpExecArray | null;
    while ((tMatch = tRegex.exec(strippedInstr)) !== null) {
      plainText += decodeXmlBasic(tMatch[1]);
    }
    const clean = plainText.replace(/\s+/g, ' ').trim();
    if (clean && !(hasPageNumber && /^\d+$/.test(clean))) {
      lines.push(clean);
    }

    const trimmedRich = textWithTabs.replace(/^[\r\n]+|[\r\n]+$/g, '');
    if (trimmedRich.trim() || borders?.bottom || borders?.top) {
      paragraphs.push({
        text: trimmedRich,
        ...(pAlign ? { align: pAlign } : {}),
        ...(firstStyle ? { style: firstStyle } : {}),
        ...(tabs ? { tabs } : {}),
        ...(borders?.bottom && borders.bottom.style !== 'none' ? { borderBottom: borders.bottom } : {}),
        ...(borders?.top && borders.top.style !== 'none' ? { borderTop: borders.top } : {}),
        ...(pHasPage ? { hasPageField: true } : {}),
        ...(pHasNumPages ? { hasNumPagesField: true } : {}),
      });
    }
  }

  if (lines.length === 0 && paragraphs.length === 0 && !hasPageNumber) return undefined;
  return {
    lines,
    ...(align ? { align } : {}),
    ...(hasPageNumber ? { hasPageNumber: true } : {}),
    ...(hasNumPages ? { hasNumPages: true } : {}),
    ...(paragraphs.length > 0 ? { paragraphs } : {}),
  };
}

// ---------------------------------------------------------------------------
// Multi-Section Page Layout Extraction (<w:sectPr>)
// ---------------------------------------------------------------------------

export interface ExtractedSectionInfo {
  layout: DocPageLayout;
  /** False when <w:type w:val="continuous"/> */
  startsNewPage: boolean;
}

function extractSingleSectionLayout(
  sectXml: string,
  rels: Map<string, string>,
  archive: Record<string, Uint8Array> | undefined,
  settings: DocxSettingsContext,
  inherited?: DocPageLayout,
): ExtractedSectionInfo {
  const layout: DocPageLayout = {
    ...DEFAULT_DOC_PAGE_LAYOUT,
    defaultTabStopPt: settings.defaultTabStopPt,
    ...(settings.evenAndOddHeaders ? { evenAndOddHeaders: true } : {}),
  };

  const typeMatch = /<w:type\b[^>]*w:val=["']([^"']+)["']/i.exec(sectXml);
  const sectType = (typeMatch?.[1] ?? 'nextPage').toLowerCase();
  const startsNewPage = sectType !== 'continuous';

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
  } else if (inherited) {
    layout.widthPt = inherited.widthPt;
    layout.heightPt = inherited.heightPt;
    layout.orientation = inherited.orientation;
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
  } else if (inherited) {
    layout.marginTopPt = inherited.marginTopPt;
    layout.marginRightPt = inherited.marginRightPt;
    layout.marginBottomPt = inherited.marginBottomPt;
    layout.marginLeftPt = inherited.marginLeftPt;
    layout.headerDistancePt = inherited.headerDistancePt;
    layout.footerDistancePt = inherited.footerDistancePt;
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

  const titlePgMatch = /<w:titlePg(?:\s([^>]*))?\/?>/i.exec(sectXml);
  if (titlePgMatch && !/\bw:val=["'](?:0|false)["']/i.test(titlePgMatch[1] ?? '')) {
    layout.differentFirstPage = true;
  }

  const resolveRefByType = (
    tag: 'headerReference' | 'footerReference',
    refType: 'default' | 'first' | 'even',
  ): DocPageHeaderFooter | undefined => {
    const refs = Array.from(sectXml.matchAll(new RegExp(`<w:${tag}\\b([^>]+)\\/?>`, 'gi')));
    if (refs.length === 0) return undefined;
    const matched =
      refs.find((r) => new RegExp(`\\bw:type=["']${refType}["']`, 'i').test(r[1])) ??
      (refType === 'default' ? refs[0] : undefined);
    if (!matched) return undefined;
    const rIdMatch = /\br:id=["']([^"']+)["']/i.exec(matched[1]);
    if (!rIdMatch) return undefined;
    const archivePath = rels.get(rIdMatch[1]);
    if (!archivePath) return undefined;
    const bytes = lookupArchiveCaseInsensitive(archive, archivePath);
    if (!bytes) return undefined;
    return parseHeaderFooterXml(strFromU8(bytes));
  };

  const header = resolveRefByType('headerReference', 'default') ?? inherited?.header;
  if (header) layout.header = header;

  const footer = resolveRefByType('footerReference', 'default') ?? inherited?.footer;
  if (footer) layout.footer = footer;

  const firstHeader = resolveRefByType('headerReference', 'first');
  if (firstHeader) layout.firstPageHeader = firstHeader;

  const firstFooter = resolveRefByType('footerReference', 'first');
  if (firstFooter) layout.firstPageFooter = firstFooter;

  const evenHeader = resolveRefByType('headerReference', 'even');
  if (evenHeader) layout.evenPageHeader = evenHeader;

  const evenFooter = resolveRefByType('footerReference', 'even');
  if (evenFooter) layout.evenPageFooter = evenFooter;

  return { layout, startsNewPage };
}

/**
 * Extracts physical page size, margins, columns, and running headers/footers
 * from all `<w:sectPr>` blocks in `word/document.xml` (supporting multi-section
 * portrait/landscape switches and `<w:titlePg/>` first-page headers/footers).
 */
export function extractDocumentPageLayout(
  docXml: string,
  rels: Map<string, string>,
  archive?: Record<string, Uint8Array>,
  settings: DocxSettingsContext = DEFAULT_DOCX_SETTINGS,
): DocPageLayout {
  const sectMatches = Array.from(docXml.matchAll(/<w:sectPr\b[^>]*>([\s\S]*?)<\/w:sectPr>/gi));
  if (sectMatches.length === 0) {
    return {
      ...DEFAULT_DOC_PAGE_LAYOUT,
      defaultTabStopPt: settings.defaultTabStopPt,
      ...(settings.evenAndOddHeaders ? { evenAndOddHeaders: true } : {}),
    };
  }

  const sections: DocPageLayout[] = [];
  let prevLayout: DocPageLayout | undefined;
  for (const m of sectMatches) {
    const info = extractSingleSectionLayout(m[1], rels, archive, settings, prevLayout);
    sections.push(info.layout);
    prevLayout = info.layout;
  }

  if (sections.length === 1) {
    return sections[0];
  }

  // Primary layout is Section 0 (page 1), with all sections attached for multi-section rendering
  return {
    ...sections[0],
    sections,
  };
}

/**
 * Detects whether a paragraph's `<w:pPr>` contains a section break (`<w:sectPr>`)
 * and whether the following section starts on a new page (vs continuous).
 */
export function detectParagraphSectionBreak(pXml: string): {
  hasSectPr: boolean;
  nextSectionStartsNewPage: boolean;
} {
  const pPrMatch = /<w:pPr\b[^>]*>([\s\S]*?)<\/w:pPr>/i.exec(pXml);
  if (!pPrMatch) return { hasSectPr: false, nextSectionStartsNewPage: false };
  const sectMatch = /<w:sectPr\b[^>]*>([\s\S]*?)<\/w:sectPr>/i.exec(pPrMatch[1]);
  if (!sectMatch) return { hasSectPr: false, nextSectionStartsNewPage: false };
  const typeMatch = /<w:type\b[^>]*w:val=["']([^"']+)["']/i.exec(sectMatch[1]);
  const val = (typeMatch?.[1] ?? 'nextPage').toLowerCase();
  return {
    hasSectPr: true,
    nextSectionStartsNewPage: val !== 'continuous',
  };
}

// ---------------------------------------------------------------------------
// Paragraph & Table Style Print Layout Extraction (word/styles.xml)
// ---------------------------------------------------------------------------

export interface ParagraphLayoutPatch {
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineHeightMultiple?: number;
  lineHeightPt?: number;
  lineHeightRule?: 'auto' | 'exact' | 'atLeast';
  indentLeftPt?: number;
  indentRightPt?: number;
  firstLineIndentPt?: number;
  pageBreakBefore?: boolean;
  keepWithNext?: boolean;
  contextualSpacing?: boolean;
  shadingColor?: string;
  borderBottomColor?: string;
  borders?: BoxBorders;
  tabs?: TabStopDef[];
  /** Raw tab ops kept during style inheritance before finalization */
  rawTabOps?: RawTabOp[];
  numId?: string;
  numIlvl?: number;
}

export interface TableStylePatch {
  borders?: TableBorders;
  cellMarginPt?: { top: number; right: number; bottom: number; left: number };
  shadingColor?: string;
}

export interface StylesPrintLayoutContext {
  hasStylesXml: boolean;
  docDefault: ParagraphLayoutPatch;
  styles: Map<string, ParagraphLayoutPatch>;
  tableStyles: Map<string, TableStylePatch>;
  defaultTableStyleId?: string;
}

export const EMPTY_STYLES_PRINT_LAYOUT: StylesPrintLayoutContext = {
  hasStylesXml: false,
  docDefault: {},
  styles: new Map(),
  tableStyles: new Map(),
};

function extractPPrLayoutPatch(pPrXml: string): ParagraphLayoutPatch {
  const patch: ParagraphLayoutPatch = {};

  const spacingMatch = /<w:spacing\b([^>]+)\/?>/i.exec(pPrXml);
  if (spacingMatch) {
    const attrs = spacingMatch[1];
    const before = parseTwipsAttr(attrs, 'before');
    const after = parseTwipsAttr(attrs, 'after');
    if (before !== undefined && before >= 0) {
      patch.spaceBeforePt = before;
    } else if (/\bw:beforeAutospacing=["'](?:1|true)["']/i.test(attrs)) {
      patch.spaceBeforePt = 5;
    }

    if (after !== undefined && after >= 0) {
      patch.spaceAfterPt = after;
    } else if (/\bw:afterAutospacing=["'](?:1|true)["']/i.test(attrs)) {
      patch.spaceAfterPt = 5;
    }

    const lineMatch = /\bw:line=["'](\d+)["']/i.exec(attrs);
    if (lineMatch) {
      const rawLine = Number.parseInt(lineMatch[1], 10);
      const ruleMatch = /\bw:lineRule=["']([^"']+)["']/i.exec(attrs);
      const rule = (ruleMatch?.[1] ?? 'auto').toLowerCase();
      if (rawLine > 0) {
        if (rule === 'exact') {
          patch.lineHeightPt = round1(rawLine / TWIPS_PER_PT);
          patch.lineHeightRule = 'exact';
          patch.lineHeightMultiple = undefined;
        } else if (rule === 'atleast') {
          patch.lineHeightPt = round1(rawLine / TWIPS_PER_PT);
          patch.lineHeightRule = 'atLeast';
          patch.lineHeightMultiple = undefined;
        } else {
          const mult = Math.round((rawLine / 240) * 100) / 100;
          if (mult >= 0.7 && mult <= 4.0) {
            patch.lineHeightMultiple = mult;
            patch.lineHeightRule = 'auto';
            patch.lineHeightPt = undefined;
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
    if (firstLine !== undefined && firstLine >= 0) {
      patch.firstLineIndentPt = firstLine;
    } else if (hanging !== undefined && hanging > 0) {
      patch.firstLineIndentPt = -hanging;
    }
  }

  if (/<w:pageBreakBefore(?:\s[^>]*?)?\/?>/i.test(pPrXml)) {
    if (!/<w:pageBreakBefore\b[^>]*w:val=["'](?:0|false)["']/i.test(pPrXml)) {
      patch.pageBreakBefore = true;
    }
  }

  if (/<w:keepNext(?:\s[^>]*?)?\/?>/i.test(pPrXml)) {
    if (!/<w:keepNext\b[^>]*w:val=["'](?:0|false)["']/i.test(pPrXml)) {
      patch.keepWithNext = true;
    }
  }

  if (/<w:contextualSpacing(?:\s[^>]*?)?\/?>/i.test(pPrXml)) {
    patch.contextualSpacing = !/<w:contextualSpacing\b[^>]*w:val=["'](?:0|false)["']/i.test(pPrXml);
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
    const borders = parseBoxBordersFromXml(pBdrMatch[1]);
    if (borders) {
      patch.borders = borders;
      if (borders.bottom && borders.bottom.style !== 'none') {
        patch.borderBottomColor = borders.bottom.color;
      }
    }
  }

  const rawTabOps = extractTabsFromPPr(pPrXml);
  if (rawTabOps) {
    patch.rawTabOps = rawTabOps;
    patch.tabs = mergeTabStops(undefined, rawTabOps);
  }

  const numPrMatch = /<w:numPr\b[^>]*>([\s\S]*?)<\/w:numPr>/i.exec(pPrXml);
  if (numPrMatch) {
    const numIdMatch = /<w:numId\b[^>]*w:val=["']([^"']+)["']/i.exec(numPrMatch[1]);
    const ilvlMatch = /<w:ilvl\b[^>]*w:val=["'](\d+)["']/i.exec(numPrMatch[1]);
    if (numIdMatch) patch.numId = numIdMatch[1];
    if (ilvlMatch) patch.numIlvl = Number.parseInt(ilvlMatch[1], 10);
  }

  return patch;
}

function mergeLayoutPatches(
  base: ParagraphLayoutPatch,
  override: ParagraphLayoutPatch,
): ParagraphLayoutPatch {
  const mergedTabs = mergeTabStops(base.tabs, override.rawTabOps);
  const mergedBorders =
    base.borders || override.borders
      ? { ...base.borders, ...override.borders }
      : undefined;

  const out: ParagraphLayoutPatch = {
    ...base,
    ...override,
    ...(mergedTabs ? { tabs: mergedTabs } : {}),
    ...(mergedBorders ? { borders: mergedBorders } : {}),
  };

  // Ensure exact/atLeast vs auto line height rule stays coherent when overriding
  if (override.lineHeightRule === 'auto') {
    out.lineHeightPt = undefined;
  } else if (override.lineHeightRule === 'exact' || override.lineHeightRule === 'atLeast') {
    out.lineHeightMultiple = undefined;
  }

  if (mergedBorders?.bottom) {
    out.borderBottomColor =
      mergedBorders.bottom.style !== 'none' ? mergedBorders.bottom.color : undefined;
  }

  return out;
}

function extractTableStylePatch(styleInnerXml: string): TableStylePatch {
  const patch: TableStylePatch = {};
  const tblPrMatch = /<w:tblPr\b[^>]*>([\s\S]*?)<\/w:tblPr>/i.exec(styleInnerXml);
  if (tblPrMatch) {
    const tblPr = tblPrMatch[1];
    const bordersMatch = /<w:tblBorders\b[^>]*>([\s\S]*?)<\/w:tblBorders>/i.exec(tblPr);
    if (bordersMatch) {
      patch.borders = parseTableBordersFromXml(bordersMatch[1]);
    }
    const marMatch = /<w:tblCellMar\b[^>]*>([\s\S]*?)<\/w:tblCellMar>/i.exec(tblPr);
    if (marMatch) {
      const m = parseCellMarginXml(marMatch[1]);
      if (m) {
        patch.cellMarginPt = {
          top: m.top ?? WORD_DEFAULT_CELL_MARGIN_PT.top,
          right: m.right ?? WORD_DEFAULT_CELL_MARGIN_PT.right,
          bottom: m.bottom ?? WORD_DEFAULT_CELL_MARGIN_PT.bottom,
          left: m.left ?? WORD_DEFAULT_CELL_MARGIN_PT.left,
        };
      }
    }
    const shdMatch = /<w:shd\b([^>]+)\/?>/i.exec(tblPr);
    if (shdMatch) {
      const fill = normalizeHexFill(/\bw:fill=["']([^"']+)["']/i.exec(shdMatch[1])?.[1]);
      if (fill && fill !== '#FFFFFF') patch.shadingColor = fill;
    }
  }
  return patch;
}

function mergeTableStylePatches(
  base: TableStylePatch,
  override: TableStylePatch,
): TableStylePatch {
  return {
    ...base,
    ...override,
    ...(base.borders || override.borders
      ? { borders: { ...base.borders, ...override.borders } }
      : {}),
    ...(base.cellMarginPt || override.cellMarginPt
      ? {
          cellMarginPt: {
            ...WORD_DEFAULT_CELL_MARGIN_PT,
            ...base.cellMarginPt,
            ...override.cellMarginPt,
          },
        }
      : {}),
  };
}

/**
 * Parses `word/styles.xml` paragraph & table layout rules (`<w:spacing>`, `<w:ind>`,
 * `<w:tabs>`, `<w:keepNext>`, `<w:pageBreakBefore>`, `<w:numPr>`, shading, borders,
 * and `<w:style w:type="table">` borders & cell margins) with `<w:basedOn>` inheritance.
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
  const rawTableById = new Map<string, { patch: TableStylePatch; basedOn?: string }>();
  let defaultTableStyleId: string | undefined;

  const styleRegex = /<w:style\b([^>]+)>([\s\S]*?)<\/w:style>/gi;
  let m: RegExpExecArray | null;
  while ((m = styleRegex.exec(stylesXml)) !== null) {
    const attrs = m[1];
    const idMatch = /\bw:styleId=["']([^"']+)["']/i.exec(attrs);
    if (!idMatch) continue;
    const styleId = idMatch[1].toLowerCase();
    const inner = m[2];
    const basedOnMatch = /<w:basedOn\b[^>]*w:val=["']([^"']+)["']/i.exec(inner);
    const basedOn = basedOnMatch?.[1].toLowerCase();

    if (/\bw:type=["']paragraph["']/i.test(attrs)) {
      const pPrMatch = /<w:pPr\b[^>]*>([\s\S]*?)<\/w:pPr>/i.exec(inner);
      rawById.set(styleId, {
        patch: pPrMatch ? extractPPrLayoutPatch(pPrMatch[1]) : {},
        basedOn,
      });
    } else if (/\bw:type=["']table["']/i.test(attrs)) {
      if (/\bw:default=["'](?:1|true)["']/i.test(attrs)) {
        defaultTableStyleId = styleId;
      }
      rawTableById.set(styleId, {
        patch: extractTableStylePatch(inner),
        basedOn,
      });
    }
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

  const resolvedTables = new Map<string, TableStylePatch>();
  const resolveTableStyle = (styleId: string, depth = 0): TableStylePatch => {
    const cached = resolvedTables.get(styleId);
    if (cached) return cached;
    const entry = rawTableById.get(styleId);
    if (!entry || depth > 8) return {};
    const parent = entry.basedOn ? resolveTableStyle(entry.basedOn, depth + 1) : {};
    const merged = mergeTableStylePatches(parent, entry.patch);
    resolvedTables.set(styleId, merged);
    return merged;
  };
  for (const id of rawTableById.keys()) {
    resolveTableStyle(id);
  }

  return {
    hasStylesXml: true,
    docDefault,
    styles: resolved,
    tableStyles: resolvedTables,
    defaultTableStyleId,
  };
}

// ---------------------------------------------------------------------------
// Numbering & Bullet List Tracker (word/numbering.xml)
// ---------------------------------------------------------------------------

interface NumLevelDef {
  numFmt: string;
  lvlText: string;
  start: number;
  indentLeftPt?: number;
  hangingPt?: number;
  suffix?: 'tab' | 'space' | 'nothing';
  markerStyle?: BlockStyle;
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
  private readonly startOverrides = new Map<string, Map<number, number>>();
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
        const suffMatch = /<w:suff\b[^>]*w:val=["']([^"']+)["']/i.exec(body);
        const indMatch = /<w:ind\b([^>]+)\/?>/i.exec(body);
        const indentLeftPt = indMatch
          ? (parseTwipsAttr(indMatch[1], 'left') ?? parseTwipsAttr(indMatch[1], 'start'))
          : undefined;
        const hangingPt = indMatch ? parseTwipsAttr(indMatch[1], 'hanging') : undefined;
        const rPrXml = /<w:rPr\b[^>]*>([\s\S]*?)<\/w:rPr>/i.exec(body)?.[1];
        const markerStyle = rPrXml ? extractSimpleRunStyle(rPrXml) : undefined;
        const suffRaw = suffMatch?.[1].toLowerCase();
        const suffix: NumLevelDef['suffix'] =
          suffRaw === 'space' ? 'space' : suffRaw === 'nothing' ? 'nothing' : 'tab';

        levels.set(ilvl, {
          numFmt: fmtMatch?.[1] ?? 'decimal',
          lvlText: decodeXmlBasic(txtMatch?.[1] ?? '%1.'),
          start: startMatch ? Number.parseInt(startMatch[1], 10) : 1,
          indentLeftPt,
          hangingPt,
          suffix,
          markerStyle,
        });
      }
      this.abstractLevels.set(absId, levels);
    }

    const numRegex = /<w:num\b([^>]+)>([\s\S]*?)<\/w:num>/gi;
    while ((m = numRegex.exec(numberingXml)) !== null) {
      const idMatch = /\bw:numId=["']([^"']+)["']/i.exec(m[1]);
      const absMatch = /<w:abstractNumId\b[^>]*w:val=["']([^"']+)["']/i.exec(m[2]);
      if (idMatch && absMatch) {
        const numId = idMatch[1];
        this.numToAbstract.set(numId, absMatch[1]);

        const ovRegex = /<w:lvlOverride\b([^>]+)>([\s\S]*?)<\/w:lvlOverride>/gi;
        let ovm: RegExpExecArray | null;
        while ((ovm = ovRegex.exec(m[2])) !== null) {
          const ilvlM = /\bw:ilvl=["'](\d+)["']/i.exec(ovm[1]);
          const startOv = /<w:startOverride\b[^>]*w:val=["'](\d+)["']/i.exec(ovm[2]);
          if (ilvlM && startOv) {
            let map = this.startOverrides.get(numId);
            if (!map) {
              map = new Map();
              this.startOverrides.set(numId, map);
            }
            map.set(Number.parseInt(ilvlM[1], 10), Number.parseInt(startOv[1], 10));
          }
        }
      }
    }
  }

  resolve(numId: string, ilvl: number): {
    marker: string;
    indentLeftPt?: number;
    hangingPt?: number;
    suffix?: 'tab' | 'space' | 'nothing';
    markerStyle?: BlockStyle;
  } {
    const absId = this.numToAbstract.get(numId);
    const levels = absId ? this.abstractLevels.get(absId) : undefined;
    const levelDef = levels?.get(ilvl);

    if (!levelDef) {
      return {
        marker: ilvl === 0 ? '•' : ilvl === 1 ? '◦' : '▪',
        indentLeftPt: (ilvl + 1) * 18,
        hangingPt: 18,
        suffix: 'tab',
      };
    }

    if (levelDef.numFmt === 'bullet') {
      return {
        marker: formatCounter('bullet', 1, ilvl),
        indentLeftPt: levelDef.indentLeftPt,
        hangingPt: levelDef.hangingPt,
        suffix: levelDef.suffix,
        markerStyle: levelDef.markerStyle,
      };
    }

    let state = this.counters.get(numId);
    if (!state) {
      state = [];
      this.counters.set(numId, state);
    }

    const startVal = this.startOverrides.get(numId)?.get(ilvl) ?? levelDef.start;

    if (state[ilvl] === undefined) {
      state[ilvl] = startVal;
    } else {
      state[ilvl] += 1;
    }
    for (let d = ilvl + 1; d < state.length; d++) {
      state[d] = undefined as unknown as number;
    }

    let marker = levelDef.lvlText;
    marker = marker.replace(/%(\d+)/g, (_, levelStr: string) => {
      const lvlIdx = Number.parseInt(levelStr, 10) - 1;
      const def = levels?.get(lvlIdx) ?? levelDef;
      const ovStart = this.startOverrides.get(numId)?.get(lvlIdx) ?? def.start;
      const val = state?.[lvlIdx] ?? ovStart;
      return formatCounter(def.numFmt, val, lvlIdx);
    });

    return {
      marker: marker.trim() || `${state[ilvl]}.`,
      indentLeftPt: levelDef.indentLeftPt,
      hangingPt: levelDef.hangingPt,
      suffix: levelDef.suffix,
      markerStyle: levelDef.markerStyle,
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
 * Estimates the vertical height (in pt) contributed by an empty spacer paragraph in Word,
 * using its own style/spacing/font-size so multi-blank-line cover pages match Word's layout.
 */
export function estimateEmptyParagraphHeightPt(
  pXml: string,
  stylesLayout: StylesPrintLayoutContext,
  fallbackFontSizePt = 11,
): number {
  const pPrXml = /<w:pPr\b[^>]*>([\s\S]*?)<\/w:pPr>/i.exec(pXml)?.[1] ?? '';
  const styleId = /<w:pStyle\b[^>]*w:val=["']([^"']+)["']/i.exec(pPrXml)?.[1].toLowerCase();
  const basePatch =
    (styleId ? stylesLayout.styles.get(styleId) : undefined) ??
    stylesLayout.styles.get('normal') ??
    stylesLayout.docDefault;
  const directPatch = pPrXml ? extractPPrLayoutPatch(pPrXml) : {};
  const merged = mergeLayoutPatches(basePatch, directPatch);

  const szMatch = /<w:sz\b[^>]*w:val=["'](\d+(?:\.\d+)?)["']/i.exec(pPrXml);
  const fontSizePt = szMatch ? Number.parseFloat(szMatch[1]) / 2 : fallbackFontSizePt;

  const lineH =
    merged.lineHeightPt !== undefined
      ? merged.lineHeightRule === 'exact'
        ? merged.lineHeightPt
        : Math.max(fontSizePt * 1.15, merged.lineHeightPt)
      : fontSizePt * (merged.lineHeightMultiple ?? 1.0) * 1.15;

  const before = merged.spaceBeforePt ?? 0;
  const after = merged.spaceAfterPt ?? 0;
  return round1(Math.max(4, lineH + before + after));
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
  options?: {
    defaultTabStopPt?: number;
    sectionIndex?: number;
    sectionBreakBefore?: boolean;
    hasTabChars?: boolean;
  },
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

  // Preserve explicit 0pt spacing so Word's "0pt before/after" isn't replaced by synthetic defaults!
  if (merged.spaceBeforePt !== undefined || extraSpaceBeforePt > 0) {
    out.spaceBeforePt = round1((merged.spaceBeforePt ?? 0) + extraSpaceBeforePt);
  }
  if (merged.spaceAfterPt !== undefined) {
    out.spaceAfterPt = merged.spaceAfterPt;
  } else if (stylesLayout.hasStylesXml) {
    // In real Word documents where styles.xml was parsed and neither style nor docDefaults set w:after,
    // Word's OOXML default paragraph space-after is 0pt (not 8pt).
    out.spaceAfterPt = 0;
  }

  if (merged.lineHeightMultiple !== undefined) out.lineHeightMultiple = merged.lineHeightMultiple;
  if (merged.lineHeightPt !== undefined) out.lineHeightPt = merged.lineHeightPt;
  if (merged.lineHeightRule !== undefined) out.lineHeightRule = merged.lineHeightRule;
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
  if (options?.sectionBreakBefore) {
    out.sectionBreakBefore = true;
  }
  if (options?.sectionIndex !== undefined && options.sectionIndex > 0) {
    out.sectionIndex = options.sectionIndex;
  }
  if (merged.keepWithNext) out.keepWithNext = true;
  if (merged.shadingColor) out.shadingColor = merged.shadingColor;
  if (merged.borderBottomColor) out.borderBottomColor = merged.borderBottomColor;
  if (merged.borders) out.borders = merged.borders;
  if (merged.tabs && merged.tabs.length > 0) out.tabs = merged.tabs;
  if (
    options?.defaultTabStopPt !== undefined &&
    options.defaultTabStopPt !== 36 &&
    (options.hasTabChars || (merged.tabs && merged.tabs.length > 0))
  ) {
    out.defaultTabStopPt = options.defaultTabStopPt;
  }

  // List numbering resolution (direct <w:numPr> OR inherited from paragraph style!)
  const resolvedNumId = directPatch.numId ?? merged.numId;
  if (resolvedNumId && resolvedNumId !== '0') {
    const ilvl = directPatch.numIlvl ?? merged.numIlvl ?? 0;
    const resolved = numberingTracker.resolve(resolvedNumId, ilvl);
    out.listLevel = ilvl;
    if (resolved.marker) out.listMarker = resolved.marker;
    if (resolved.markerStyle) out.listMarkerStyle = resolved.markerStyle;
    if (resolved.suffix) out.listSuffix = resolved.suffix;
    if (out.indentLeftPt === undefined && resolved.indentLeftPt !== undefined) {
      out.indentLeftPt = resolved.indentLeftPt;
    }
    if (out.firstLineIndentPt === undefined && resolved.hangingPt !== undefined && resolved.hangingPt > 0) {
      out.firstLineIndentPt = -resolved.hangingPt;
    }
  }

  return Object.keys(out).length > 0 ? out : undefined;
}

// ---------------------------------------------------------------------------
// Table Print Layout Extraction (<w:tblPr>, <w:tblGrid>, <w:trPr>, <w:tcPr>)
// ---------------------------------------------------------------------------

function hasAnyVisibleBorder(borders?: TableBorders): boolean {
  if (!borders) return false;
  return Object.values(borders).some((side) => side && side.style !== 'none');
}

function pickPrimaryBorderColor(borders?: TableBorders): string | undefined {
  if (!borders) return undefined;
  for (const key of ['top', 'insideH', 'left', 'insideV', 'bottom', 'right'] as const) {
    const s = borders[key];
    if (s && s.style !== 'none' && s.color !== 'transparent') {
      return s.color;
    }
  }
  return undefined;
}

/**
 * Extracts `<w:tblGrid>` column widths, `<w:tblW>`, `<w:jc>`, `<w:tblInd>`,
 * `<w:tblCellMar>`, `<w:tblStyle>` + `<w:tblBorders>`, per-cell `<w:tcBorders>`,
 * `<w:shd>`, `<w:gridSpan>`, `<w:vMerge>` rowSpans, `<w:vAlign>`, and `<w:trHeight>`.
 */
export function extractTablePrintLayout(
  tblXml: string,
  stylesLayout: StylesPrintLayoutContext = EMPTY_STYLES_PRINT_LAYOUT,
): TablePrintLayout | undefined {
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

  // Table properties from <w:tblPr>
  const tblPrMatch = /<w:tblPr\b[^>]*>([\s\S]*?)<\/w:tblPr>/i.exec(tblXml);
  const tblPr = tblPrMatch ? tblPrMatch[1] : '';

  const tblStyleMatch = /<w:tblStyle\b[^>]*w:val=["']([^"']+)["']/i.exec(tblPr);
  const tblStyleId = tblStyleMatch?.[1].toLowerCase() ?? stylesLayout.defaultTableStyleId;
  const inheritedStyle = tblStyleId ? stylesLayout.tableStyles.get(tblStyleId) : undefined;

  // Table width (<w:tblW>)
  const tblWMatch = /<w:tblW\b([^>]+)\/?>/i.exec(tblPr);
  if (tblWMatch) {
    const typeMatch = /\bw:type=["']([^"']+)["']/i.exec(tblWMatch[1]);
    const wType = (typeMatch?.[1] ?? 'dxa').toLowerCase();
    const rawW = /\bw:w=["'](\d+)["']/i.exec(tblWMatch[1]);
    if (rawW) {
      const num = Number.parseInt(rawW[1], 10);
      if (wType === 'pct' && num > 0) {
        // OOXML pct is in fiftieths of a percent (5000 = 100%)
        layout.tableWidthPct = Math.min(100, Math.max(5, round1(num / 50)));
      } else if (wType === 'dxa' && num > 0) {
        layout.tableWidthPt = round1(num / TWIPS_PER_PT);
      }
    }
  }

  // Table horizontal alignment (<w:jc>)
  const tblJcMatch = /<w:jc\b[^>]*w:val=["']([^"']+)["']/i.exec(tblPr);
  if (tblJcMatch) {
    const v = tblJcMatch[1].toLowerCase();
    if (v === 'center') layout.align = 'center';
    else if (v === 'right' || v === 'end') layout.align = 'right';
    else if (v === 'left' || v === 'start') layout.align = 'left';
  }

  // Table left indent (<w:tblInd>)
  const tblIndMatch = /<w:tblInd\b([^>]+)\/?>/i.exec(tblPr);
  if (tblIndMatch) {
    const indPt = parseTwipsAttr(tblIndMatch[1], 'w');
    if (indPt !== undefined && indPt > 0) layout.indentLeftPt = indPt;
  }

  // Cell margins (<w:tblCellMar>) merged over table style
  const directMarMatch = /<w:tblCellMar\b[^>]*>([\s\S]*?)<\/w:tblCellMar>/i.exec(tblPr);
  const directMar = directMarMatch ? parseCellMarginXml(directMarMatch[1]) : undefined;
  if (directMar || inheritedStyle?.cellMarginPt) {
    layout.cellMarginPt = {
      ...WORD_DEFAULT_CELL_MARGIN_PT,
      ...inheritedStyle?.cellMarginPt,
      ...directMar,
    };
  }

  // Table borders: merge direct <w:tblBorders> over <w:tblStyle> borders
  const directBordersMatch = /<w:tblBorders\b[^>]*>([\s\S]*?)<\/w:tblBorders>/i.exec(tblPr);
  const directBorders = directBordersMatch
    ? parseTableBordersFromXml(directBordersMatch[1])
    : undefined;

  let resolvedBorders: TableBorders | undefined;
  if (inheritedStyle?.borders || directBorders) {
    resolvedBorders = { ...inheritedStyle?.borders, ...directBorders };
  }

  if (resolvedBorders) {
    layout.borders = resolvedBorders;
    layout.hasBorders = hasAnyVisibleBorder(resolvedBorders);
    const primaryCol = pickPrimaryBorderColor(resolvedBorders);
    if (primaryCol) layout.borderColor = primaryCol;
  } else if (stylesLayout.hasStylesXml) {
    // Authentic Word behavior: when styles.xml is present and neither tblStyle nor tblBorders
    // specifies borders, the table defaults to borderless unless individual cells have tcBorders.
    layout.hasBorders = false;
  }

  // Per-row & per-cell attributes
  const cellShading: Array<Array<string | undefined>> = [];
  const cellColSpans: Array<Array<number>> = [];
  const cellBorders: Array<Array<BoxBorders | undefined>> = [];
  const cellVAlign: Array<Array<'top' | 'center' | 'bottom' | undefined>> = [];
  const rowHeightsPt: Array<{ heightPt: number; rule: 'exact' | 'atLeast' } | undefined> = [];
  const headerRowFlags: boolean[] = [];
  const rawVMerge: Array<Array<'none' | 'restart' | 'continue'>> = [];

  let hasAnyShading = false;
  let hasAnySpan = false;
  let hasAnyCellBorder = false;
  let hasAnyVAlign = false;
  let hasAnyRowHeight = false;
  let hasAnyHeaderRow = false;
  let hasAnyVMerge = false;

  const trRegex = /<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/gi;
  let trMatch: RegExpExecArray | null;
  while ((trMatch = trRegex.exec(tblXml)) !== null) {
    const trBody = trMatch[1];
    const trPrXml = /<w:trPr\b[^>]*>([\s\S]*?)<\/w:trPr>/i.exec(trBody)?.[1] ?? '';

    const trHMatch = /<w:trHeight\b([^>]+)\/?>/i.exec(trPrXml);
    let rHeight: { heightPt: number; rule: 'exact' | 'atLeast' } | undefined;
    if (trHMatch) {
      const hPt = parseTwipsAttr(trHMatch[1], 'val');
      if (hPt !== undefined && hPt > 0) {
        const ruleM = /\bw:hRule=["']([^"']+)["']/i.exec(trHMatch[1]);
        rHeight = {
          heightPt: hPt,
          rule: ruleM?.[1].toLowerCase() === 'exact' ? 'exact' : 'atLeast',
        };
        hasAnyRowHeight = true;
      }
    }

    const isHdr =
      /<w:tblHeader(?:\s[^>]*?)?\/?>/i.test(trPrXml) &&
      !/<w:tblHeader\b[^>]*w:val=["'](?:0|false)["']/i.test(trPrXml);
    if (isHdr) hasAnyHeaderRow = true;

    const rowShd: Array<string | undefined> = [];
    const rowSpan: number[] = [];
    const rowBorders: Array<BoxBorders | undefined> = [];
    const rowVAlign: Array<'top' | 'center' | 'bottom' | undefined> = [];
    const rowVM: Array<'none' | 'restart' | 'continue'> = [];

    const tcRegex = /<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/gi;
    let tcMatch: RegExpExecArray | null;
    while ((tcMatch = tcRegex.exec(trBody)) !== null) {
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

      const tcBdrMatch = /<w:tcBorders\b[^>]*>([\s\S]*?)<\/w:tcBorders>/i.exec(tcPr);
      const tcBdr = tcBdrMatch ? parseBoxBordersFromXml(tcBdrMatch[1]) : undefined;
      if (tcBdr) hasAnyCellBorder = true;
      rowBorders.push(tcBdr);

      const vAlignMatch = /<w:vAlign\b[^>]*w:val=["']([^"']+)["']/i.exec(tcPr);
      let vAlign: 'top' | 'center' | 'bottom' | undefined;
      if (vAlignMatch) {
        const v = vAlignMatch[1].toLowerCase();
        if (v === 'center') vAlign = 'center';
        else if (v === 'bottom') vAlign = 'bottom';
        else if (v === 'top') vAlign = 'top';
        if (vAlign) hasAnyVAlign = true;
      }
      rowVAlign.push(vAlign);

      const vMergeMatch = /<w:vMerge(?:\s([^>]*))?\/?>/i.exec(tcPr);
      if (vMergeMatch) {
        const vmVal = /\bw:val=["']([^"']+)["']/i.exec(vMergeMatch[1] ?? '')?.[1].toLowerCase();
        rowVM.push(vmVal === 'restart' ? 'restart' : 'continue');
        hasAnyVMerge = true;
      } else {
        rowVM.push('none');
      }
    }

    if (rowShd.length > 0) {
      cellShading.push(rowShd);
      cellColSpans.push(rowSpan);
      cellBorders.push(rowBorders);
      cellVAlign.push(rowVAlign);
      rowHeightsPt.push(rHeight);
      headerRowFlags.push(isHdr);
      rawVMerge.push(rowVM);
    }
  }

  if (hasAnyShading) layout.cellShading = cellShading;
  if (hasAnySpan) layout.cellColSpans = cellColSpans;
  if (hasAnyCellBorder) layout.cellBorders = cellBorders;
  if (hasAnyVAlign) layout.cellVAlign = cellVAlign;
  if (hasAnyRowHeight) layout.rowHeightsPt = rowHeightsPt;
  if (hasAnyHeaderRow) layout.headerRowFlags = headerRowFlags;

  // Resolve <w:vMerge> into HTML rowSpan matrix (tracking logical grid column index!)
  if (hasAnyVMerge) {
    const cellRowSpans: number[][] = rawVMerge.map((r) => r.map(() => 1));
    // Track active vMerge anchor per logical grid column: { row, cellIdx }
    const activeByGridCol = new Map<number, { row: number; cellIdx: number }>();

    for (let r = 0; r < rawVMerge.length; r++) {
      let gridCol = 0;
      for (let c = 0; c < rawVMerge[r].length; c++) {
        const colSpan = cellColSpans[r]?.[c] ?? 1;
        const vm = rawVMerge[r][c];
        if (vm === 'restart') {
          for (let g = gridCol; g < gridCol + colSpan; g++) {
            activeByGridCol.set(g, { row: r, cellIdx: c });
          }
          cellRowSpans[r][c] = 1;
        } else if (vm === 'continue') {
          const anchor = activeByGridCol.get(gridCol);
          if (anchor) {
            cellRowSpans[anchor.row][anchor.cellIdx] += 1;
            cellRowSpans[r][c] = 0; // covered continuation cell
          }
        } else {
          for (let g = gridCol; g < gridCol + colSpan; g++) {
            activeByGridCol.delete(g);
          }
        }
        gridCol += colSpan;
      }
    }
    layout.cellRowSpans = cellRowSpans;
  }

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
