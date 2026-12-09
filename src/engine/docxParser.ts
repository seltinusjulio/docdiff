import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import type {
  BlockKind,
  BlockStyle,
  DocBlock,
  DocImage,
  DocMetadata,
  DocRun,
  EmbeddedFont,
  ParsedDocument,
  TableCellParagraph,
} from '../types/diff';
import {
  DEFAULT_DOCX_SETTINGS,
  detectParagraphBreaks,
  detectParagraphSectionBreak,
  DocxNumberingTracker,
  EMPTY_STYLES_PRINT_LAYOUT,
  estimateEmptyParagraphHeightPt,
  extractDocumentPageLayout,
  extractImageExtentPt,
  extractParagraphPrintLayout,
  extractTablePrintLayout,
  parseDocxSettings,
  parseStylesPrintLayoutContext,
  type DocxSettingsContext,
  type StylesPrintLayoutContext,
} from './docxPrintMeta';

/**
 * Decodes XML character references (&amp;, &lt;, &gt;, &quot;, &apos;, numeric entities).
 */
export function decodeXmlEntities(input: string): string {
  return input.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (_, entity: string) => {
    switch (entity) {
      case 'amp':
        return '&';
      case 'lt':
        return '<';
      case 'gt':
        return '>';
      case 'quot':
        return '"';
      case 'apos':
        return "'";
      default:
        if (entity.startsWith('#x') || entity.startsWith('#X')) {
          const cp = parseInt(entity.slice(2), 16);
          return Number.isNaN(cp) || cp < 0 || cp > 0x10ffff ? '' : String.fromCodePoint(cp);
        }
        if (entity.startsWith('#')) {
          const cp = parseInt(entity.slice(1), 10);
          return Number.isNaN(cp) || cp < 0 || cp > 0x10ffff ? '' : String.fromCodePoint(cp);
        }
        return '';
    }
  });
}

function escapeXml(input: string): string {
  return input
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function hashBytesFnv1a(bytes: Uint8Array): string {
  let hash = 0x811c9dc5;
  for (let i = 0; i < bytes.length; i++) {
    hash ^= bytes[i];
    hash = Math.imul(hash, 0x01000193);
  }
  return (hash >>> 0).toString(16).padStart(8, '0');
}

function bytesToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function inferImageMime(path: string): string {
  const lower = path.toLowerCase();
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.gif')) return 'image/gif';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.svg')) return 'image/svg+xml';
  if (lower.endsWith('.bmp')) return 'image/bmp';
  return 'application/octet-stream';
}

function lookupArchiveEntry(
  archive: Record<string, Uint8Array> | undefined,
  archivePath: string,
): Uint8Array | undefined {
  if (!archive) return undefined;
  const direct = archive[archivePath];
  if (direct) return direct;
  const lower = archivePath.toLowerCase();
  for (const key of Object.keys(archive)) {
    if (key.toLowerCase() === lower) return archive[key];
  }
  return undefined;
}

/**
 * Parses word/_rels/*.rels into a Map of rId -> normalized archive path (e.g. "word/media/image1.png").
 */
function parseRelationships(relsXml: string): Map<string, string> {
  const map = new Map<string, string>();
  const relRegex = /<Relationship\b([^>]+)\/?>/gi;
  let m: RegExpExecArray | null;
  while ((m = relRegex.exec(relsXml)) !== null) {
    const attrs = m[1];
    const idMatch = /\bId=["']([^"']+)["']/i.exec(attrs);
    const targetMatch = /\bTarget=["']([^"']+)["']/i.exec(attrs);
    if (idMatch && targetMatch) {
      let target = targetMatch[1].replace(/\\/g, '/').replace(/^\/+/, '');
      while (target.startsWith('./')) target = target.slice(2);
      if (target.startsWith('../')) target = target.slice(3);
      else if (!target.startsWith('word/')) target = `word/${target}`;
      map.set(idMatch[1], target);
    }
  }
  return map;
}

const INLINE_TEXT_TOKEN_RE =
  /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab(?:\s[^>]*)?(?:\/>|><\/w:tab>)|<w:ptab(?:\s[^>]*)?(?:\/>|><\/w:ptab>)|<w:br(?:\s[^>]*)?\/>|<w:cr(?:\s[^>]*)?\/>|<w:softHyphen(?:\s[^>]*)?(?:\/>|><\/w:softHyphen>)/g;

/**
 * Extracts text from a single <w:p> XML fragment, respecting <w:t>, <w:tab/>, <w:ptab/>, <w:br/>,
 * <w:softHyphen/>, and skipping <w:del> (Word tracked deletions) and <w:pPr> (tab stop definitions).
 * Preserves leading horizontal whitespace (tabs/spaces) so leading indentation edits are detected.
 */
function extractParagraphText(pXml: string): string {
  const cleaned = pXml
    .replace(/<w:del\b[\s\S]*?<\/w:del>/g, '')
    .replace(/<w:pPr(?:\s[^>]*?[^/])?>[\s\S]*?<\/w:pPr>/gi, '');
  let out = '';
  const tokenRegex = new RegExp(INLINE_TEXT_TOKEN_RE.source, 'g');
  let match: RegExpExecArray | null;
  while ((match = tokenRegex.exec(cleaned)) !== null) {
    if (match[1] !== undefined) {
      out += decodeXmlEntities(match[1]);
    } else if (match[0].startsWith('<w:tab') || match[0].startsWith('<w:ptab')) {
      out += '\t';
    } else if (match[0].startsWith('<w:softHyphen')) {
      out += '\u00AD';
    } else {
      out += '\n';
    }
  }
  if (out.trim().length === 0) return '';
  return out.replace(/^[\r\n]+/, '').trimEnd();
}

export interface ThemeFonts {
  major?: string;
  minor?: string;
}

interface StylePatch {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  allCaps?: boolean;
  smallCaps?: boolean;
  vertAlign?: 'superscript' | 'subscript' | null;
  letterSpacingPt?: number;
  color?: string | null;
  highlight?: string | null;
  fontSizePt?: number;
  align?: BlockStyle['align'];
  fontFamily?: string;
}

export interface DocFontContext {
  theme: ThemeFonts;
  defaultFontFamily?: string;
  styleFonts: Map<string, string>;
  defaultParagraphStyleId?: string;
  docDefaultStyle?: StylePatch;
  stylePatches?: Map<string, StylePatch>;
  styleNames?: Map<string, string>;
}

const EMPTY_FONT_CONTEXT: DocFontContext = {
  theme: {},
  styleFonts: new Map(),
};

function parseThemeFonts(themeXml: string): ThemeFonts {
  const majorBlock = /<a:majorFont\b[^>]*>([\s\S]*?)<\/a:majorFont>/i.exec(themeXml)?.[1] ?? '';
  const minorBlock = /<a:minorFont\b[^>]*>([\s\S]*?)<\/a:minorFont>/i.exec(themeXml)?.[1] ?? '';
  const major = /<a:latin\b[^>]*\btypeface=["']([^"']+)["']/i.exec(majorBlock)?.[1];
  const minor = /<a:latin\b[^>]*\btypeface=["']([^"']+)["']/i.exec(minorBlock)?.[1];
  return {
    major: major ? decodeXmlEntities(major).trim() || undefined : undefined,
    minor: minor ? decodeXmlEntities(minor).trim() || undefined : undefined,
  };
}

function extractFontFromRFonts(xmlFragment: string, theme: ThemeFonts): string | undefined {
  const tagMatch = /<w:rFonts(?=[\s/>])([^>]*)\/?>/i.exec(xmlFragment);
  if (!tagMatch) return undefined;
  const attrs = tagMatch[1];

  const directMatch =
    /\bw:ascii=["']([^"']+)["']/i.exec(attrs) ??
    /\bw:hAnsi=["']([^"']+)["']/i.exec(attrs) ??
    /\bw:cs=["']([^"']+)["']/i.exec(attrs) ??
    /\bw:eastAsia=["']([^"']+)["']/i.exec(attrs);
  if (directMatch) {
    const val = decodeXmlEntities(directMatch[1]).trim();
    if (val) return val;
  }

  const themeMatch =
    /\bw:asciiTheme=["']([^"']+)["']/i.exec(attrs) ??
    /\bw:hAnsiTheme=["']([^"']+)["']/i.exec(attrs);
  if (themeMatch) {
    const themeKey = themeMatch[1].toLowerCase();
    if (themeKey.startsWith('major')) return theme.major;
    if (themeKey.startsWith('minor')) return theme.minor;
  }
  return undefined;
}

function parseToggleProp(xml: string, tagName: string): boolean | undefined {
  const match = new RegExp(`<w:${tagName}(?=[\\s/>])([^>]*)\\/?>`, 'i').exec(xml);
  if (!match) return undefined;
  const valMatch = /\bw:val=["']([^"']+)["']/i.exec(match[1]);
  if (!valMatch) return true;
  const val = valMatch[1].toLowerCase();
  return !(val === '0' || val === 'false' || val === 'off');
}

function parseUnderlineProp(xml: string): boolean | undefined {
  const match = /<w:u(?=[\s/>])([^>]*)\/?>/i.exec(xml);
  if (!match) return undefined;
  const valMatch = /\bw:val=["']([^"']+)["']/i.exec(match[1]);
  if (!valMatch) return true;
  const val = valMatch[1].toLowerCase();
  return !(val === 'none' || val === '0' || val === 'false');
}

function parseStrikeProp(xml: string): boolean | undefined {
  const single = parseToggleProp(xml, 'strike');
  const dbl = parseToggleProp(xml, 'dstrike');
  if (single === true || dbl === true) return true;
  if (single === false || dbl === false) return false;
  return undefined;
}

function parseColorProp(xml: string): string | null | undefined {
  const match = /<w:color(?=[\s/>])([^>]*)\/?>/i.exec(xml);
  if (!match) return undefined;
  const valMatch = /\bw:val=["']([^"']+)["']/i.exec(match[1]);
  if (!valMatch) return undefined;
  const val = valMatch[1].trim();
  if (val.toLowerCase() === 'auto') return null;
  if (/^[0-9a-fA-F]{6}$/.test(val)) return `#${val.toUpperCase()}`;
  return undefined;
}

function parseHighlightProp(xml: string): string | null | undefined {
  const hlMatch = /<w:highlight(?=[\s/>])([^>]*)\/?>/i.exec(xml);
  if (hlMatch) {
    const valMatch = /\bw:val=["']([^"']+)["']/i.exec(hlMatch[1]);
    if (valMatch) {
      const val = valMatch[1].trim().toLowerCase();
      if (val === 'none' || val === 'auto') return null;
      if (val) return val;
    }
  }
  const shdMatch = /<w:shd(?=[\s/>])([^>]*)\/?>/i.exec(xml);
  if (shdMatch) {
    const fillMatch = /\bw:fill=["']([^"']+)["']/i.exec(shdMatch[1]);
    if (fillMatch) {
      const fill = fillMatch[1].trim();
      const lower = fill.toLowerCase();
      if (lower === 'auto' || lower === 'none' || lower === 'clear') return null;
      if (/^[0-9a-fA-F]{6}$/.test(fill)) {
        const upper = fill.toUpperCase();
        if (upper === 'FFFFFF') return null;
        return `#${upper}`;
      }
    }
  }
  return undefined;
}

function parseFontSizeProp(xml: string): number | undefined {
  const szMatch =
    /<w:sz(?=[\s/>])([^>]*)\/?>/i.exec(xml) ?? /<w:szCs(?=[\s/>])([^>]*)\/?>/i.exec(xml);
  if (!szMatch) return undefined;
  const valMatch = /\bw:val=["'](\d+(?:\.\d+)?)["']/i.exec(szMatch[1]);
  if (!valMatch) return undefined;
  const halfPts = parseFloat(valMatch[1]);
  if (!Number.isFinite(halfPts) || halfPts <= 0) return undefined;
  return halfPts / 2;
}

function parseAlignProp(xml: string): BlockStyle['align'] | undefined {
  const jcMatch = /<w:jc\b[^>]*\bw:val=["']([^"']+)["']/i.exec(xml);
  if (!jcMatch) return undefined;
  const val = jcMatch[1].toLowerCase();
  if (val === 'center') return 'center';
  if (val === 'right' || val === 'end') return 'right';
  if (val === 'both' || val === 'distribute') return 'justify';
  if (val === 'left' || val === 'start') return 'left';
  return undefined;
}

function parseVertAlignProp(xml: string): 'superscript' | 'subscript' | null | undefined {
  const m = /<w:vertAlign\b[^>]*\bw:val=["']([^"']+)["']/i.exec(xml);
  if (!m) return undefined;
  const v = m[1].toLowerCase();
  if (v === 'superscript') return 'superscript';
  if (v === 'subscript') return 'subscript';
  if (v === 'baseline') return null;
  return undefined;
}

function parseLetterSpacingProp(xml: string): number | undefined {
  const m = /<w:spacing\b[^>]*\bw:val=["'](-?\d+)["']/i.exec(xml);
  if (!m) return undefined;
  const twips = Number.parseInt(m[1], 10);
  if (!Number.isFinite(twips)) return undefined;
  const pt = Math.round((twips / 20) * 100) / 100;
  return Math.abs(pt) <= 24 ? pt : undefined;
}

function extractRPrPatch(rPrXml: string, theme: ThemeFonts): StylePatch {
  const patch: StylePatch = {};
  if (!rPrXml) return patch;

  const bold = parseToggleProp(rPrXml, 'b');
  if (bold !== undefined) patch.bold = bold;
  const italic = parseToggleProp(rPrXml, 'i');
  if (italic !== undefined) patch.italic = italic;
  const underline = parseUnderlineProp(rPrXml);
  if (underline !== undefined) patch.underline = underline;
  const strike = parseStrikeProp(rPrXml);
  if (strike !== undefined) patch.strike = strike;
  const allCaps = parseToggleProp(rPrXml, 'caps');
  if (allCaps !== undefined) patch.allCaps = allCaps;
  const smallCaps = parseToggleProp(rPrXml, 'smallCaps');
  if (smallCaps !== undefined) patch.smallCaps = smallCaps;
  const vertAlign = parseVertAlignProp(rPrXml);
  if (vertAlign !== undefined) patch.vertAlign = vertAlign;
  const letterSpacingPt = parseLetterSpacingProp(rPrXml);
  if (letterSpacingPt !== undefined) patch.letterSpacingPt = letterSpacingPt;
  const color = parseColorProp(rPrXml);
  if (color !== undefined) patch.color = color;
  const highlight = parseHighlightProp(rPrXml);
  if (highlight !== undefined) patch.highlight = highlight;
  const fontSizePt = parseFontSizeProp(rPrXml);
  if (fontSizePt !== undefined) patch.fontSizePt = fontSizePt;
  const fontFamily = extractFontFromRFonts(rPrXml, theme);
  if (fontFamily !== undefined) patch.fontFamily = fontFamily;

  return patch;
}

function extractPPrPatch(pPrXml: string): StylePatch {
  const patch: StylePatch = {};
  if (!pPrXml) return patch;
  const withoutRPr = pPrXml.replace(/<w:rPr(?:\s[^>]*?[^/])?>[\s\S]*?<\/w:rPr>/gi, '');
  const align = parseAlignProp(withoutRPr);
  if (align !== undefined) patch.align = align;
  const highlight = parseHighlightProp(withoutRPr);
  if (highlight !== undefined) patch.highlight = highlight;
  return patch;
}

function mergeStylePatches(...patches: Array<StylePatch | undefined>): StylePatch {
  const out: StylePatch = {};
  for (const p of patches) {
    if (!p) continue;
    if (p.bold !== undefined) out.bold = p.bold;
    if (p.italic !== undefined) out.italic = p.italic;
    if (p.underline !== undefined) out.underline = p.underline;
    if (p.strike !== undefined) out.strike = p.strike;
    if (p.allCaps !== undefined) out.allCaps = p.allCaps;
    if (p.smallCaps !== undefined) out.smallCaps = p.smallCaps;
    if (p.vertAlign !== undefined) out.vertAlign = p.vertAlign;
    if (p.letterSpacingPt !== undefined) out.letterSpacingPt = p.letterSpacingPt;
    if (p.color !== undefined) out.color = p.color;
    if (p.highlight !== undefined) out.highlight = p.highlight;
    if (p.fontSizePt !== undefined) out.fontSizePt = p.fontSizePt;
    if (p.align !== undefined) out.align = p.align;
    if (p.fontFamily !== undefined) out.fontFamily = p.fontFamily;
  }
  return out;
}

function patchToBlockStyle(patch: StylePatch, includeAlign = false): BlockStyle | undefined {
  const style: BlockStyle = {};
  if (includeAlign && patch.align) style.align = patch.align;
  if (patch.bold === true) style.bold = true;
  if (patch.italic === true) style.italic = true;
  if (patch.underline === true) style.underline = true;
  if (patch.strike === true) style.strike = true;
  if (patch.allCaps === true) style.allCaps = true;
  if (patch.smallCaps === true) style.smallCaps = true;
  if (patch.vertAlign) style.vertAlign = patch.vertAlign;
  if (patch.letterSpacingPt !== undefined && patch.letterSpacingPt !== 0) {
    style.letterSpacingPt = patch.letterSpacingPt;
  }
  if (patch.color) style.color = patch.color;
  if (patch.highlight) style.highlight = patch.highlight;
  if (patch.fontSizePt !== undefined) style.fontSizePt = patch.fontSizePt;
  if (patch.fontFamily) style.fontFamily = patch.fontFamily;
  return Object.keys(style).length > 0 ? style : undefined;
}

export function parseStylesFontContext(stylesXml: string, themeXml?: string): DocFontContext {
  const theme = themeXml ? parseThemeFonts(themeXml) : {};
  const directStyleFonts = new Map<string, string>();
  const directStylePatches = new Map<string, StylePatch>();
  const styleNames = new Map<string, string>();
  const basedOnMap = new Map<string, string>();
  let defaultParagraphStyleId: string | undefined;

  const docDefaultsBlock =
    /<w:docDefaults(?:\s[^>]*?[^/])?>([\s\S]*?)<\/w:docDefaults>/i.exec(stylesXml)?.[1] ?? '';
  const docDefaultRPr =
    /<w:rPrDefault(?:\s[^>]*?[^/])?>[\s\S]*?<w:rPr(?:\s[^>]*?[^/])?>([\s\S]*?)<\/w:rPr>[\s\S]*?<\/w:rPrDefault>/i.exec(
      docDefaultsBlock,
    )?.[1] ?? '';
  const docDefaultPPr =
    /<w:pPrDefault(?:\s[^>]*?[^/])?>[\s\S]*?<w:pPr(?:\s[^>]*?[^/])?>([\s\S]*?)<\/w:pPr>[\s\S]*?<\/w:pPrDefault>/i.exec(
      docDefaultsBlock,
    )?.[1] ?? '';
  const docDefaultStyle = mergeStylePatches(
    extractPPrPatch(docDefaultPPr),
    extractRPrPatch(docDefaultRPr, theme),
  );
  const docDefaultsFont = docDefaultStyle.fontFamily ?? extractFontFromRFonts(docDefaultsBlock, theme);

  const styleRegex = /<w:style(?:\s([^>]*?[^/]))?>([\s\S]*?)<\/w:style>/gi;
  let m: RegExpExecArray | null;
  while ((m = styleRegex.exec(stylesXml)) !== null) {
    const attrs = m[1] ?? '';
    const body = m[2];
    const idMatch = /\bw:styleId=["']([^"']+)["']/i.exec(attrs);
    if (!idMatch) continue;
    const styleId = idMatch[1].toLowerCase();

    if (/\bw:type=["']paragraph["']/i.test(attrs) && /\bw:default=["'](?:1|true)["']/i.test(attrs)) {
      defaultParagraphStyleId = styleId;
    }

    const nameMatch = /<w:name\b[^>]*\bw:val=["']([^"']+)["']/i.exec(body);
    if (nameMatch) {
      const nameVal = decodeXmlEntities(nameMatch[1]).trim();
      if (nameVal) styleNames.set(styleId, nameVal);
    }

    const basedOnMatch = /<w:basedOn\b[^>]*\bw:val=["']([^"']+)["']/i.exec(body);
    if (basedOnMatch) {
      basedOnMap.set(styleId, basedOnMatch[1].toLowerCase());
    }

    const pPrXml = /<w:pPr(?:\s[^>]*?[^/])?>([\s\S]*?)<\/w:pPr>/i.exec(body)?.[1] ?? '';
    const bodyWithoutPPr = body.replace(/<w:pPr(?:\s[^>]*?[^/])?>[\s\S]*?<\/w:pPr>/gi, '');
    const rPrXml = /<w:rPr(?:\s[^>]*?[^/])?>([\s\S]*?)<\/w:rPr>/i.exec(bodyWithoutPPr)?.[1] ?? '';
    const patch = mergeStylePatches(extractPPrPatch(pPrXml), extractRPrPatch(rPrXml, theme));
    if (Object.keys(patch).length > 0) {
      directStylePatches.set(styleId, patch);
    }

    const font = patch.fontFamily ?? extractFontFromRFonts(body, theme);
    if (font) {
      directStyleFonts.set(styleId, font);
    }
  }

  // Resolve <w:basedOn> inheritance chains root-to-child with cycle protection
  const styleFonts = new Map<string, string>();
  const stylePatches = new Map<string, StylePatch>();
  const allStyleIds = new Set([
    ...directStyleFonts.keys(),
    ...directStylePatches.keys(),
    ...basedOnMap.keys(),
    ...styleNames.keys(),
  ]);
  for (const id of allStyleIds) {
    const chain: string[] = [];
    let curr: string | undefined = id;
    const visited = new Set<string>();
    while (curr && !visited.has(curr)) {
      visited.add(curr);
      chain.push(curr);
      curr = basedOnMap.get(curr);
    }
    chain.reverse();

    const resolvedPatch = mergeStylePatches(...chain.map((sid) => directStylePatches.get(sid)));
    if (Object.keys(resolvedPatch).length > 0) {
      stylePatches.set(id, resolvedPatch);
    }

    // Resolve font walking child-to-root
    for (let i = chain.length - 1; i >= 0; i--) {
      const found = directStyleFonts.get(chain[i]);
      if (found) {
        styleFonts.set(id, found);
        break;
      }
    }
  }

  // Per ECMA-376 §17.7.2, paragraphs without explicit <w:pStyle> inherit from the default
  // paragraph style (usually Normal) before falling back to <w:docDefaults> and theme minor.
  const defaultStyleFont =
    (defaultParagraphStyleId ? styleFonts.get(defaultParagraphStyleId) : undefined) ??
    styleFonts.get('normal');
  const defaultFontFamily = defaultStyleFont ?? docDefaultsFont ?? theme.minor;

  return {
    theme,
    defaultFontFamily,
    styleFonts,
    defaultParagraphStyleId,
    docDefaultStyle: Object.keys(docDefaultStyle).length > 0 ? docDefaultStyle : undefined,
    stylePatches,
    styleNames,
  };
}

function extractRunText(rXml: string): string {
  let out = '';
  const tokenRegex = new RegExp(INLINE_TEXT_TOKEN_RE.source, 'g');
  let match: RegExpExecArray | null;
  while ((match = tokenRegex.exec(rXml)) !== null) {
    if (match[1] !== undefined) {
      out += decodeXmlEntities(match[1]);
    } else if (match[0].startsWith('<w:tab') || match[0].startsWith('<w:ptab')) {
      out += '\t';
    } else if (match[0].startsWith('<w:softHyphen')) {
      out += '\u00AD';
    } else {
      out += '\n';
    }
  }
  return out;
}

function extractRunStyleFromRPr(
  rPrXml: string,
  inheritedPatch: StylePatch,
  fontContext: DocFontContext,
): BlockStyle | undefined {
  let rStylePatch: StylePatch | undefined;
  let rStyleFont: string | undefined;
  if (rPrXml) {
    const rStyleMatch = /<w:rStyle\b[^>]*\bw:val=["']([^"']+)["']/i.exec(rPrXml);
    if (rStyleMatch) {
      const rStyleId = rStyleMatch[1].toLowerCase();
      rStylePatch = fontContext.stylePatches?.get(rStyleId);
      rStyleFont = fontContext.styleFonts.get(rStyleId);
    }
  }

  const directPatch = rPrXml ? extractRPrPatch(rPrXml, fontContext.theme) : undefined;
  const merged = mergeStylePatches(
    inheritedPatch,
    rStylePatch,
    rStyleFont && !rStylePatch?.fontFamily ? { fontFamily: rStyleFont } : undefined,
    directPatch,
  );
  return patchToBlockStyle(merged, false);
}

function runStyleSignature(style?: BlockStyle): string {
  if (!style) return '';
  return `${style.fontFamily ?? ''}|${style.fontSizePt ?? ''}|${style.bold ? 1 : 0}|${style.italic ? 1 : 0}|${style.underline ? 1 : 0}|${style.strike ? 1 : 0}|${style.allCaps ? 1 : 0}|${style.smallCaps ? 1 : 0}|${style.vertAlign ?? ''}|${style.letterSpacingPt ?? ''}|${style.color ?? ''}|${style.highlight ?? ''}`;
}

function pickTopWeighted<T>(map: Map<T, number>): T | undefined {
  let bestKey: T | undefined;
  let bestVal = -1;
  for (const [k, v] of map) {
    if (v > bestVal) {
      bestKey = k;
      bestVal = v;
    }
  }
  return bestKey;
}

/**
 * Extracts formatting summary and optional mixed-style runs from a <w:p> fragment.
 * Follows ECMA-376 §17.7.2 precedence: run <w:rPr> -> <w:rStyle> -> <w:pStyle> -> docDefaults,
 * ensuring paragraph-mark <w:pPr><w:rPr> never shadows actual text run fonts (e.g. Parnumation).
 */
function extractParagraphStyleAndRuns(
  pXml: string,
  fontContext: DocFontContext = EMPTY_FONT_CONTEXT,
): { style?: BlockStyle; runs?: DocRun[] } {
  const cleaned = pXml.replace(/<w:del\b[\s\S]*?<\/w:del>/g, '');
  const pPrXml = /<w:pPr(?:\s[^>]*?[^/])?>([\s\S]*?)<\/w:pPr>/i.exec(cleaned)?.[1] ?? '';
  const directPPrPatch = extractPPrPatch(pPrXml);

  const defaultStyleId = fontContext.defaultParagraphStyleId ?? 'normal';
  const defaultStylePatch = fontContext.stylePatches?.get(defaultStyleId);

  const pStyleMatch = /<w:pStyle\b[^>]*\bw:val=["']([^"']+)["']/i.exec(pPrXml);
  let styleName: string | undefined;
  let paragraphBasePatch: StylePatch;

  if (pStyleMatch) {
    const rawStyleId = decodeXmlEntities(pStyleMatch[1]).trim();
    const pStyleId = rawStyleId.toLowerCase();
    const pStylePatch = fontContext.stylePatches?.get(pStyleId);
    const pStyleFont = fontContext.styleFonts.get(pStyleId);

    paragraphBasePatch = pStylePatch
      ? mergeStylePatches(fontContext.docDefaultStyle, pStylePatch, directPPrPatch)
      : mergeStylePatches(
          fontContext.docDefaultStyle,
          defaultStylePatch,
          pStyleFont ? { fontFamily: pStyleFont } : undefined,
          directPPrPatch,
        );

    if (pStyleId !== defaultStyleId && pStyleId !== 'normal') {
      styleName = fontContext.styleNames?.get(pStyleId) ?? rawStyleId;
    }
  } else {
    paragraphBasePatch = mergeStylePatches(
      fontContext.docDefaultStyle,
      defaultStylePatch,
      directPPrPatch,
    );
  }

  if (!paragraphBasePatch.fontFamily && fontContext.defaultFontFamily) {
    paragraphBasePatch = { ...paragraphBasePatch, fontFamily: fontContext.defaultFontFamily };
  }

  const align = paragraphBasePatch.align;

  // Strip <w:pPr> before scanning <w:r> so paragraph-mark formatting never overrides run formatting
  const withoutPPr = cleaned.replace(/<w:pPr(?:\s[^>]*?[^/])?>[\s\S]*?<\/w:pPr>/gi, '');
  const runRegex = /<w:r(?:\s[^>]*?[^/])?>([\s\S]*?)<\/w:r>/g;

  const rawRuns: DocRun[] = [];
  const fontWeights = new Map<string, number>();
  const sizeWeights = new Map<number, number>();
  const colorWeights = new Map<string, number>();
  const highlightWeights = new Map<string, number>();
  let boldChars = 0;
  let italicChars = 0;
  let underlineChars = 0;
  let strikeChars = 0;
  let allCapsChars = 0;
  let smallCapsChars = 0;
  let totalVisibleChars = 0;

  let runMatch: RegExpExecArray | null;
  while ((runMatch = runRegex.exec(withoutPPr)) !== null) {
    const rBody = runMatch[1];
    const runText = extractRunText(rBody);
    if (!runText) continue;

    const rPrXml = /<w:rPr(?:\s[^>]*?[^/])?>([\s\S]*?)<\/w:rPr>/i.exec(rBody)?.[1] ?? '';
    const runStyle = extractRunStyleFromRPr(rPrXml, paragraphBasePatch, fontContext);
    rawRuns.push({ text: runText, style: runStyle });

    const weight = runText.replace(/\s+/g, '').length;
    if (weight > 0) {
      totalVisibleChars += weight;
      if (runStyle?.fontFamily) {
        fontWeights.set(runStyle.fontFamily, (fontWeights.get(runStyle.fontFamily) ?? 0) + weight);
      }
      const sizeKey = runStyle?.fontSizePt ?? -1;
      sizeWeights.set(sizeKey, (sizeWeights.get(sizeKey) ?? 0) + weight);
      const colorKey = runStyle?.color ?? '';
      colorWeights.set(colorKey, (colorWeights.get(colorKey) ?? 0) + weight);
      const hlKey = runStyle?.highlight ?? '';
      highlightWeights.set(hlKey, (highlightWeights.get(hlKey) ?? 0) + weight);
      if (runStyle?.bold) boldChars += weight;
      if (runStyle?.italic) italicChars += weight;
      if (runStyle?.underline) underlineChars += weight;
      if (runStyle?.strike) strikeChars += weight;
      if (runStyle?.allCaps) allCapsChars += weight;
      if (runStyle?.smallCaps) smallCapsChars += weight;
    }
  }

  const summary: BlockStyle = {};
  if (align) summary.align = align;
  if (styleName) summary.styleName = styleName;
  if (boldChars > 0 && boldChars * 2 >= totalVisibleChars) summary.bold = true;
  if (italicChars > 0 && italicChars * 2 >= totalVisibleChars) summary.italic = true;
  if (underlineChars > 0 && underlineChars * 2 >= totalVisibleChars) summary.underline = true;
  if (strikeChars > 0 && strikeChars * 2 >= totalVisibleChars) summary.strike = true;
  if (allCapsChars > 0 && allCapsChars * 2 >= totalVisibleChars) summary.allCaps = true;
  if (smallCapsChars > 0 && smallCapsChars * 2 >= totalVisibleChars) summary.smallCaps = true;

  const dominantColor = pickTopWeighted(colorWeights);
  if (dominantColor) summary.color = dominantColor;

  const dominantHighlight = pickTopWeighted(highlightWeights);
  if (dominantHighlight) summary.highlight = dominantHighlight;

  const dominantSize = pickTopWeighted(sizeWeights);
  if (dominantSize !== undefined && dominantSize > 0) summary.fontSizePt = dominantSize;

  let dominantFont = pickTopWeighted(fontWeights);
  if (!dominantFont) {
    // Fallback to <w:pPr><w:rPr> only if no text run yielded a font
    dominantFont = extractFontFromRFonts(pPrXml, fontContext.theme) ?? paragraphBasePatch.fontFamily;
  }
  if (dominantFont) summary.fontFamily = dominantFont;

  // Coalesce adjacent runs with identical style; only attach `runs` when a paragraph mixes styles
  let runs: DocRun[] | undefined;
  if (rawRuns.length > 1) {
    const merged: DocRun[] = [];
    for (const r of rawRuns) {
      const prev = merged[merged.length - 1];
      if (prev && runStyleSignature(prev.style) === runStyleSignature(r.style)) {
        prev.text += r.text;
      } else {
        merged.push({ ...r });
      }
    }
    // Trim leading line-breaks and trailing whitespace on outer runs to match extractParagraphText(),
    // while preserving leading horizontal tabs/spaces so indentation remains visible.
    while (merged.length > 0 && /^[\r\n]+$/.test(merged[0].text)) {
      merged.shift();
    }
    while (merged.length > 0 && merged[merged.length - 1].text.trim() === '') {
      merged.pop();
    }
    if (merged.length > 0) {
      merged[0] = { ...merged[0], text: merged[0].text.replace(/^[\r\n]+/, '') };
      merged[merged.length - 1] = {
        ...merged[merged.length - 1],
        text: merged[merged.length - 1].text.trimEnd(),
      };
    }
    const distinctFonts = new Set(merged.map((r) => r.style?.fontFamily ?? ''));
    const distinctSigs = new Set(merged.map((r) => runStyleSignature(r.style)));
    if (merged.length > 1 && (distinctFonts.size > 1 || distinctSigs.size > 1)) {
      runs = merged;
    }
  }

  return {
    style: Object.keys(summary).length > 0 ? summary : undefined,
    runs,
  };
}

/**
 * Extracts embedded image reference from a <w:p> if present via <a:blip r:embed="..."/>
 * or legacy VML <v:imagedata r:id="..."/>.
 */
function extractParagraphImage(
  pXml: string,
  rels: Map<string, string>,
  archive?: Record<string, Uint8Array>,
): DocImage | undefined {
  const blipMatch =
    /<a:blip\b[^>]*r:embed="([^"]+)"/i.exec(pXml) ??
    /<v:imagedata\b[^>]*r:id="([^"]+)"/i.exec(pXml);
  if (!blipMatch) return undefined;

  const rId = blipMatch[1];
  const archivePath = rels.get(rId);
  if (!archivePath) return undefined;

  const docPrMatch = /<wp:docPr\b([^>]+)\/?>/i.exec(pXml);
  let altText: string | undefined;
  if (docPrMatch) {
    const descr = /\bdescr="([^"]+)"/i.exec(docPrMatch[1]);
    const name = /\bname="([^"]+)"/i.exec(docPrMatch[1]);
    altText = decodeXmlEntities(descr?.[1] ?? name?.[1] ?? '').trim() || undefined;
  }

  const fileName = archivePath.split('/').pop() ?? archivePath;
  const mimeType = inferImageMime(fileName);
  const bytes = lookupArchiveEntry(archive, archivePath);
  const extent = extractImageExtentPt(pXml);

  if (!bytes) {
    return {
      fileName,
      mimeType,
      byteLength: 0,
      hash: rId,
      altText,
      ...extent,
    };
  }

  const hash = hashBytesFnv1a(bytes);
  // Inline base64 preview only for web-renderable images <= 2 MB to stay fast and memory-safe
  const canInline =
    bytes.byteLength <= 2 * 1024 * 1024 &&
    (mimeType === 'image/png' ||
      mimeType === 'image/jpeg' ||
      mimeType === 'image/gif' ||
      mimeType === 'image/webp' ||
      mimeType === 'image/svg+xml');

  return {
    fileName,
    mimeType,
    byteLength: bytes.byteLength,
    hash,
    altText,
    dataUrl: canInline ? `data:${mimeType};base64,${bytesToBase64(bytes)}` : undefined,
    ...extent,
  };
}

function detectParagraphKind(pXml: string, fontContext: DocFontContext = EMPTY_FONT_CONTEXT): BlockKind {
  const styleMatch = /<w:pStyle\b[^>]*w:val=["']([^"']+)["']/i.exec(pXml);
  if (styleMatch) {
    const rawVal = styleMatch[1].toLowerCase();
    const mappedName = fontContext.styleNames?.get(rawVal)?.toLowerCase() ?? rawVal;
    for (const val of [rawVal, mappedName]) {
      if (val === 'title' || val === 'heading1' || val === 'heading 1' || val === 'judul1') {
        return 'heading1';
      }
      if (val === 'heading2' || val === 'heading 2' || val === 'subtitle' || val === 'judul2') {
        return 'heading2';
      }
      if (val.startsWith('heading') || val.startsWith('judul')) {
        return 'heading3';
      }
      if (val.includes('list')) {
        return 'list';
      }
    }
  }
  if (/<w:numPr\b/.test(pXml)) {
    return 'list';
  }
  return 'paragraph';
}

function parseTableXml(
  tblXml: string,
  fontContext: DocFontContext = EMPTY_FONT_CONTEXT,
  stylesLayout: StylesPrintLayoutContext = EMPTY_STYLES_PRINT_LAYOUT,
  numberingTracker: DocxNumberingTracker = new DocxNumberingTracker(),
): {
  rows: string[][];
  cellStyles: Array<Array<BlockStyle | undefined>>;
  cellParagraphs?: Array<Array<TableCellParagraph[] | undefined>>;
} {
  const rows: string[][] = [];
  const cellStyles: Array<Array<BlockStyle | undefined>> = [];
  const cellParagraphs: Array<Array<TableCellParagraph[] | undefined>> = [];
  let hasRichCellParagraphs = false;

  const trRegex = /<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/g;
  let trMatch: RegExpExecArray | null;
  while ((trMatch = trRegex.exec(tblXml)) !== null) {
    const cells: string[] = [];
    const rowCellStyles: Array<BlockStyle | undefined> = [];
    const rowCellParagraphs: Array<TableCellParagraph[] | undefined> = [];
    const tcRegex = /<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/g;
    let tcMatch: RegExpExecArray | null;
    while ((tcMatch = tcRegex.exec(trMatch[1])) !== null) {
      const pTexts: string[] = [];
      const richParagraphs: TableCellParagraph[] = [];
      let dominantCellStyle: BlockStyle | undefined;
      let dominantCellWeight = -1;
      const pRegex = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g;
      let pMatch: RegExpExecArray | null;
      while ((pMatch = pRegex.exec(tcMatch[1])) !== null) {
        const pInner = pMatch[1];
        const t = extractParagraphText(pInner);
        if (t) {
          pTexts.push(t);
          const { style, runs } = extractParagraphStyleAndRuns(pInner, fontContext);
          const pLayout = extractParagraphPrintLayout(
            pMatch[0],
            stylesLayout,
            numberingTracker,
          );
          richParagraphs.push({
            text: t,
            ...(style ? { style } : {}),
            ...(runs ? { runs } : {}),
            ...(pLayout?.spaceBeforePt !== undefined ? { spaceBeforePt: pLayout.spaceBeforePt } : {}),
            ...(pLayout?.spaceAfterPt !== undefined ? { spaceAfterPt: pLayout.spaceAfterPt } : {}),
            ...(pLayout?.lineHeightMultiple !== undefined
              ? { lineHeightMultiple: pLayout.lineHeightMultiple }
              : {}),
            ...(pLayout?.lineHeightPt !== undefined ? { lineHeightPt: pLayout.lineHeightPt } : {}),
            ...(pLayout?.lineHeightRule !== undefined ? { lineHeightRule: pLayout.lineHeightRule } : {}),
            ...(pLayout?.indentLeftPt !== undefined ? { indentLeftPt: pLayout.indentLeftPt } : {}),
            ...(pLayout?.firstLineIndentPt !== undefined
              ? { firstLineIndentPt: pLayout.firstLineIndentPt }
              : {}),
            ...(pLayout?.listMarker ? { listMarker: pLayout.listMarker } : {}),
          });
          const weight = t.replace(/\s+/g, '').length;
          if (weight > dominantCellWeight) {
            if (style) {
              dominantCellStyle = style;
              dominantCellWeight = weight;
            }
          }
        }
      }
      let cellText = '';
      for (const t of pTexts) {
        if (!cellText) cellText = t;
        else if (cellText.endsWith('\u00AD')) cellText += t;
        else cellText += ` ${t}`;
      }
      cells.push(cellText);
      rowCellStyles.push(dominantCellStyle);

      // Attach rich multi-paragraph cell layout whenever cell has >1 paragraph, mixed runs, or list markers
      const isRich =
        richParagraphs.length > 1 ||
        richParagraphs.some((p) => Boolean(p.runs || p.listMarker || p.indentLeftPt));
      if (isRich) {
        hasRichCellParagraphs = true;
        rowCellParagraphs.push(richParagraphs);
      } else {
        rowCellParagraphs.push(undefined);
      }
    }
    if (cells.length > 0) {
      rows.push(cells);
      cellStyles.push(rowCellStyles);
      cellParagraphs.push(rowCellParagraphs);
    }
  }
  return {
    rows,
    cellStyles,
    ...(hasRichCellParagraphs ? { cellParagraphs } : {}),
  };
}

/**
 * Extracts top-level blocks (<w:p>, <w:tbl>, and embedded images) inside <w:body>
 * in linear O(N) scan without browser DOMParser dependency.
 */
export function extractBlocksFromDocumentXml(
  xml: string,
  rels: Map<string, string> = new Map(),
  archive?: Record<string, Uint8Array>,
  fontContext: DocFontContext = EMPTY_FONT_CONTEXT,
  stylesLayout: StylesPrintLayoutContext = EMPTY_STYLES_PRINT_LAYOUT,
  numberingTracker: DocxNumberingTracker = new DocxNumberingTracker(),
  settings: DocxSettingsContext = DEFAULT_DOCX_SETTINGS,
): DocBlock[] {
  const bodyMatch = /<w:body\b[^>]*>([\s\S]*)<\/w:body>/.exec(xml);
  const body = bodyMatch ? bodyMatch[1] : xml;

  const blocks: DocBlock[] = [];
  let blockId = 0;
  let pos = 0;
  const len = body.length;
  let pendingBreakBefore = false;
  let pendingRenderedBreak = false;
  let pendingSpacerPt = 0;
  let currentSectionIndex = 0;
  let pendingSectionBreak = false;

  while (pos < len) {
    const nextP = body.indexOf('<w:p', pos);
    const nextTbl = body.indexOf('<w:tbl', pos);

    let pPos = nextP;
    while (pPos !== -1) {
      const ch = body[pPos + 4];
      if (ch === '>' || ch === ' ' || ch === '/' || ch === '\t' || ch === '\n') break;
      pPos = body.indexOf('<w:p', pPos + 4);
    }

    let tblPos = nextTbl;
    while (tblPos !== -1) {
      const ch = body[tblPos + 6];
      if (ch === '>' || ch === ' ' || ch === '/' || ch === '\t' || ch === '\n') break;
      tblPos = body.indexOf('<w:tbl', tblPos + 6);
    }

    if (pPos === -1 && tblPos === -1) break;

    if (tblPos !== -1 && (pPos === -1 || tblPos < pPos)) {
      let depth = 1;
      let cursor = tblPos + 6;
      let endPos = -1;
      while (depth > 0 && cursor < len) {
        const openNext = body.indexOf('<w:tbl', cursor);
        const closeNext = body.indexOf('</w:tbl>', cursor);
        if (closeNext === -1) break;
        if (openNext !== -1 && openNext < closeNext) {
          const ch = body[openNext + 6];
          if (ch === '>' || ch === ' ' || ch === '\t' || ch === '\n') {
            depth++;
          }
          cursor = openNext + 6;
        } else {
          depth--;
          endPos = closeNext + 8;
          cursor = endPos;
        }
      }
      if (endPos === -1) break;

      const tblXml = body.slice(tblPos, endPos);
      const {
        rows: tableRows,
        cellStyles: tableCellStyles,
        cellParagraphs,
      } = parseTableXml(tblXml, fontContext, stylesLayout, numberingTracker);
      if (tableRows.length > 0) {
        const flatText = tableRows.map((r) => r.join(' | ')).join('\n');
        if (flatText.trim().length > 0) {
          const hasAnyCellStyle = tableCellStyles.some((row) => row.some(Boolean));
          const extractedTableLayout = extractTablePrintLayout(tblXml, stylesLayout);
          const tableLayout =
            extractedTableLayout || cellParagraphs
              ? {
                  ...extractedTableLayout,
                  ...(cellParagraphs ? { cellParagraphs } : {}),
                }
              : undefined;
          const tblRenderedBreak = /<w:lastRenderedPageBreak\b/i.test(tblXml);
          const tblPrintLayout =
            pendingBreakBefore ||
            pendingRenderedBreak ||
            tblRenderedBreak ||
            pendingSpacerPt > 0 ||
            pendingSectionBreak ||
            currentSectionIndex > 0
              ? {
                  ...(pendingBreakBefore ? { pageBreakBefore: true } : {}),
                  ...(pendingRenderedBreak || tblRenderedBreak
                    ? { lastRenderedPageBreak: true }
                    : {}),
                  ...(pendingSpacerPt > 0 ? { spaceBeforePt: Math.min(pendingSpacerPt, 360) } : {}),
                  ...(pendingSectionBreak ? { sectionBreakBefore: true } : {}),
                  ...(currentSectionIndex > 0 ? { sectionIndex: currentSectionIndex } : {}),
                }
              : undefined;
          blocks.push({
            id: blockId++,
            kind: 'table',
            text: flatText,
            tableRows,
            ...(hasAnyCellStyle ? { tableCellStyles } : {}),
            ...(tblPrintLayout ? { printLayout: tblPrintLayout } : {}),
            ...(tableLayout ? { tableLayout } : {}),
          });
          pendingBreakBefore = false;
          pendingRenderedBreak = false;
          pendingSpacerPt = 0;
          pendingSectionBreak = false;
        }
      }
      pos = endPos;
    } else {
      const tagEnd = body.indexOf('>', pPos);
      if (tagEnd === -1) break;
      if (body[tagEnd - 1] === '/') {
        pos = tagEnd + 1;
        continue;
      }
      const closeP = body.indexOf('</w:p>', tagEnd);
      if (closeP === -1) break;
      const pXml = body.slice(pPos, closeP + 6);
      const text = extractParagraphText(pXml);
      const image = extractParagraphImage(pXml, rels, archive);
      const { style, runs } = extractParagraphStyleAndRuns(pXml, fontContext);
      const sectBreak = detectParagraphSectionBreak(pXml);

      if (image && !text) {
        const printLayout = extractParagraphPrintLayout(
          pXml,
          stylesLayout,
          numberingTracker,
          pendingBreakBefore,
          pendingRenderedBreak,
          Math.min(pendingSpacerPt, 360),
          {
            defaultTabStopPt: settings.defaultTabStopPt,
            sectionIndex: currentSectionIndex,
            sectionBreakBefore: pendingSectionBreak,
          },
        );
        blocks.push({
          id: blockId++,
          kind: 'image',
          text: image.altText ? `[Gambar: ${image.altText}]` : `[Gambar: ${image.fileName}]`,
          image,
          style,
          ...(printLayout ? { printLayout } : {}),
        });
        pendingBreakBefore = false;
        pendingRenderedBreak = false;
        pendingSpacerPt = 0;
        pendingSectionBreak = false;
      } else if (text.length > 0) {
        const printLayout = extractParagraphPrintLayout(
          pXml,
          stylesLayout,
          numberingTracker,
          pendingBreakBefore,
          pendingRenderedBreak,
          Math.min(pendingSpacerPt, 360),
          {
            defaultTabStopPt: settings.defaultTabStopPt,
            sectionIndex: currentSectionIndex,
            sectionBreakBefore: pendingSectionBreak,
            hasTabChars: text.includes('\t'),
          },
        );
        let kind = detectParagraphKind(pXml, fontContext);
        if (kind === 'paragraph' && printLayout?.listMarker) {
          kind = 'list';
        }
        blocks.push({
          id: blockId++,
          kind,
          text,
          style,
          ...(runs ? { runs } : {}),
          image,
          ...(printLayout ? { printLayout } : {}),
        });
        pendingBreakBefore = false;
        pendingRenderedBreak = false;
        pendingSpacerPt = 0;
        pendingSectionBreak = false;
      } else {
        // Empty spacer paragraph: preserve explicit/rendered page breaks and authentic vertical height
        // onto the next visible block without polluting diff block counts.
        const brks = detectParagraphBreaks(pXml);
        if (brks.explicitBreak) {
          pendingBreakBefore = true;
          pendingSpacerPt = 0;
        }
        if (brks.renderedBreak) pendingRenderedBreak = true;
        if (!brks.explicitBreak && !sectBreak.hasSectPr && blocks.length > 0) {
          const emptyH = estimateEmptyParagraphHeightPt(
            pXml,
            stylesLayout,
            fontContext.docDefaultStyle?.fontSizePt ?? 11,
          );
          pendingSpacerPt = Math.min(360, pendingSpacerPt + emptyH);
        }
      }

      // In OOXML, <w:pPr><w:sectPr> closes the current section; the next block begins the new section.
      if (sectBreak.hasSectPr) {
        currentSectionIndex += 1;
        if (sectBreak.nextSectionStartsNewPage) {
          pendingSectionBreak = true;
          pendingSpacerPt = 0;
        }
      }

      pos = closeP + 6;
    }
  }

  return blocks;
}

function extractCoreMetadata(coreXml: string): DocMetadata {
  const grab = (tag: string): string | undefined => {
    const m = new RegExp(`<${tag}[^>]*>([\\s\\S]*?)<\\/${tag}>`, 'i').exec(coreXml);
    return m ? decodeXmlEntities(m[1].trim()) || undefined : undefined;
  };
  return {
    title: grab('dc:title'),
    creator: grab('dc:creator'),
    lastModifiedBy: grab('cp:lastModifiedBy'),
    modified: grab('dcterms:modified'),
  };
}

const MAX_DOCX_COMPRESSED_BYTES = 100 * 1024 * 1024; // 100 MB archive guard
const MAX_XML_ENTRY_BYTES = 50 * 1024 * 1024; // 50 MB uncompressed XML guard
const MAX_MEDIA_ENTRY_BYTES = 15 * 1024 * 1024; // 15 MB per embedded media file
const MAX_FONT_ENTRY_BYTES = 12 * 1024 * 1024; // 12 MB per embedded font file
const MAX_EMBEDDED_FONTS = 64;

function isValidFontHeader(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 12) return false;
  const b0 = bytes[0];
  const b1 = bytes[1];
  const b2 = bytes[2];
  const b3 = bytes[3];
  // TrueType (00 01 00 00)
  if (b0 === 0x00 && b1 === 0x01 && b2 === 0x00 && b3 === 0x00) return true;
  // OpenType CFF ("OTTO")
  if (b0 === 0x4f && b1 === 0x54 && b2 === 0x54 && b3 === 0x4f) return true;
  // Apple TrueType ("true")
  if (b0 === 0x74 && b1 === 0x72 && b2 === 0x75 && b3 === 0x65) return true;
  // TrueType Collection ("ttcf")
  if (b0 === 0x74 && b1 === 0x74 && b2 === 0x63 && b3 === 0x66) return true;
  // WOFF ("wOFF") / WOFF2 ("wOF2")
  if (b0 === 0x77 && b1 === 0x4f && b2 === 0x46 && (b3 === 0x46 || b3 === 0x32)) return true;
  return false;
}

function parseGuidKeyBytes(fontKey: string): Uint8Array | null {
  const hex = fontKey.replace(/[^0-9a-fA-F]/g, '');
  if (hex.length !== 32) return null;
  const keyBytes = new Uint8Array(16);
  for (let i = 0; i < 16; i++) {
    keyBytes[i] = parseInt(hex.slice(i * 2, i * 2 + 2), 16);
  }
  return keyBytes;
}

const WINDOWS_GUID_MIXED_ORDER = [3, 2, 1, 0, 5, 4, 7, 6, 8, 9, 10, 11, 12, 13, 14, 15];

function xorOdttfWithOrder(bytes: Uint8Array, keyBytes: Uint8Array, order: number[]): Uint8Array {
  const out = new Uint8Array(bytes);
  const limit = Math.min(32, out.byteLength);
  for (let i = 0; i < limit; i++) {
    out[i] ^= keyBytes[order[i % 16]];
  }
  return out;
}

const REVERSE_ORDER = [15, 14, 13, 12, 11, 10, 9, 8, 7, 6, 5, 4, 3, 2, 1, 0];
const FORWARD_ORDER = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15];

/**
 * De-obfuscates an OOXML embedded font (.odttf) using ECMA-376 reverse-GUID XOR
 * over the first 32 bytes (with mixed-endian and forward GUID fallbacks),
 * or returns unobfuscated TTF/OTF bytes directly.
 * Returns null if the resulting bytes do not carry a valid SFNT/WOFF header.
 */
export function deobfuscateOdttf(bytes: Uint8Array, fontKey?: string): Uint8Array | null {
  if (bytes.byteLength < 12) return null;
  if (isValidFontHeader(bytes)) return bytes;
  if (!fontKey) return null;

  const keyBytes = parseGuidKeyBytes(fontKey);
  if (!keyBytes) return null;

  for (const order of [REVERSE_ORDER, WINDOWS_GUID_MIXED_ORDER, FORWARD_ORDER]) {
    const candidate = xorOdttfWithOrder(bytes, keyBytes, order);
    if (isValidFontHeader(candidate)) return candidate;
  }

  return null;
}

const FONT_EMBED_VARIANTS: ReadonlyArray<{
  tag: string;
  weight: 'normal' | 'bold';
  style: 'normal' | 'italic';
}> = [
  { tag: 'embedRegular', weight: 'normal', style: 'normal' },
  { tag: 'embedBold', weight: 'bold', style: 'normal' },
  { tag: 'embedItalic', weight: 'normal', style: 'italic' },
  { tag: 'embedBoldItalic', weight: 'bold', style: 'italic' },
];

/**
 * Extracts embedded custom fonts from word/fontTable.xml + word/_rels/fontTable.xml.rels + word/fonts/*.
 */
export function extractEmbeddedFonts(
  fontTableXml: string,
  fontRels: Map<string, string>,
  archive: Record<string, Uint8Array>,
): EmbeddedFont[] {
  const fonts: EmbeddedFont[] = [];
  const fontBlockRegex = /<w:font(?:\s([^>]*?[^/]))?>([\s\S]*?)<\/w:font>/gi;
  let fontMatch: RegExpExecArray | null;

  while ((fontMatch = fontBlockRegex.exec(fontTableXml)) !== null) {
    if (fonts.length >= MAX_EMBEDDED_FONTS) break;
    const fontAttrs = fontMatch[1] ?? '';
    const nameMatch = /\bw:name=["']([^"']+)["']/i.exec(fontAttrs);
    if (!nameMatch) continue;
    const family = decodeXmlEntities(nameMatch[1]).trim();
    if (!family) continue;

    const body = fontMatch[2];
    for (const variant of FONT_EMBED_VARIANTS) {
      if (fonts.length >= MAX_EMBEDDED_FONTS) break;
      const embedMatch = new RegExp(`<w:${variant.tag}\\b([^>]+)\\/?>`, 'i').exec(body);
      if (!embedMatch) continue;

      const attrs = embedMatch[1];
      const rIdMatch = /\br:id=["']([^"']+)["']/i.exec(attrs);
      if (!rIdMatch) continue;
      const archivePath = fontRels.get(rIdMatch[1]);
      if (!archivePath) continue;

      const rawBytes = lookupArchiveEntry(archive, archivePath);
      if (!rawBytes || rawBytes.byteLength === 0) continue;

      const keyMatch = /\bw:fontKey=["']([^"']+)["']/i.exec(attrs);
      const data = deobfuscateOdttf(rawBytes, keyMatch?.[1]);
      if (!data) continue;

      const fileName = archivePath.split('/').pop() ?? archivePath;
      const hash = hashBytesFnv1a(data);
      fonts.push({
        family,
        weight: variant.weight,
        style: variant.style,
        fileName,
        hash,
        data,
      });
    }
  }

  return fonts;
}

/**
 * Parses a binary .docx file (Uint8Array) completely offline using fflate.
 * Uses selective ZIP filtering to prevent memory spikes from unused embedded binaries.
 */
export function parseDocxBuffer(
  buffer: Uint8Array,
  fileName: string,
  fileSize = buffer.byteLength,
): ParsedDocument {
  const startTime = typeof performance !== 'undefined' ? performance.now() : Date.now();

  if (buffer.byteLength === 0) {
    throw new Error(`Berkas "${fileName}" kosong (0 byte) dan tidak dapat diproses.`);
  }

  if (buffer.byteLength > MAX_DOCX_COMPRESSED_BYTES) {
    throw new Error(
      `Ukuran berkas "${fileName}" melebihi batas aman 100 MB untuk pemrosesan lokal di peramban.`,
    );
  }

  // Detect legacy Word 97-2003 OLE2 binary (.doc) magic header: D0 CF 11 E0
  if (
    buffer.byteLength >= 4 &&
    buffer[0] === 0xd0 &&
    buffer[1] === 0xcf &&
    buffer[2] === 0x11 &&
    buffer[3] === 0xe0
  ) {
    throw new Error(
      `Berkas "${fileName}" berformat .doc lama (Word 97–2003). Simpan ulang berkas sebagai .docx terlebih dahulu agar dapat dibandingkan di DocDiff.`,
    );
  }

  if (buffer.byteLength < 4 || buffer[0] !== 0x50 || buffer[1] !== 0x4b) {
    throw new Error(
      `Berkas "${fileName}" bukan dokumen DOCX yang valid. Pastikan Anda mengunggah berkas berformat .docx (Microsoft Word Open XML).`,
    );
  }

  let archive: Record<string, Uint8Array>;
  try {
    archive = unzipSync(buffer, {
      filter(file) {
        const lower = file.name.toLowerCase();
        if (
          lower === 'word/document.xml' ||
          lower === 'word/_rels/document.xml.rels' ||
          lower === 'word/styles.xml' ||
          lower === 'word/numbering.xml' ||
          lower === 'word/settings.xml' ||
          lower === 'word/fonttable.xml' ||
          lower === 'word/_rels/fonttable.xml.rels' ||
          lower === 'docprops/core.xml' ||
          (/^word\/(?:header|footer)\d*\.xml$/.test(lower)) ||
          (lower.startsWith('word/theme/') && lower.endsWith('.xml'))
        ) {
          return file.originalSize <= MAX_XML_ENTRY_BYTES;
        }
        if (lower.startsWith('word/media/')) {
          return file.originalSize <= MAX_MEDIA_ENTRY_BYTES;
        }
        if (lower.startsWith('word/fonts/')) {
          return file.originalSize <= MAX_FONT_ENTRY_BYTES;
        }
        return false;
      },
    });
  } catch {
    throw new Error(
      `Gagal mengekstrak arsip "${fileName}". Berkas mungkin rusak atau terenkripsi dengan kata sandi.`,
    );
  }

  const docXmlBytes = lookupArchiveEntry(archive, 'word/document.xml');
  if (!docXmlBytes) {
    throw new Error(
      `Struktur "word/document.xml" tidak ditemukan di dalam "${fileName}". Pastikan berkas merupakan dokumen .docx standar.`,
    );
  }

  const docRelsBytes = lookupArchiveEntry(archive, 'word/_rels/document.xml.rels');
  const rels = docRelsBytes ? parseRelationships(strFromU8(docRelsBytes)) : new Map<string, string>();

  const stylesBytes = lookupArchiveEntry(archive, 'word/styles.xml');
  const stylesXml = stylesBytes ? strFromU8(stylesBytes) : '';
  const themeBytes =
    lookupArchiveEntry(archive, 'word/theme/theme1.xml') ??
    Object.entries(archive).find(([k]) => /^word\/theme\/.*\.xml$/i.test(k))?.[1];
  const themeXml = themeBytes ? strFromU8(themeBytes) : undefined;
  const fontContext =
    stylesXml || themeXml ? parseStylesFontContext(stylesXml, themeXml) : EMPTY_FONT_CONTEXT;
  const stylesLayout = stylesXml
    ? parseStylesPrintLayoutContext(stylesXml)
    : EMPTY_STYLES_PRINT_LAYOUT;

  const settingsBytes = lookupArchiveEntry(archive, 'word/settings.xml');
  const settings = parseDocxSettings(settingsBytes ? strFromU8(settingsBytes) : undefined);

  const numberingBytes = lookupArchiveEntry(archive, 'word/numbering.xml');
  const numberingXml = numberingBytes ? strFromU8(numberingBytes) : undefined;
  const numberingTracker = new DocxNumberingTracker(numberingXml);

  const fontTableBytes = lookupArchiveEntry(archive, 'word/fontTable.xml');
  const fontTableXml = fontTableBytes ? strFromU8(fontTableBytes) : '';
  const fontRelsBytes = lookupArchiveEntry(archive, 'word/_rels/fontTable.xml.rels');
  const fontRels = fontRelsBytes
    ? parseRelationships(strFromU8(fontRelsBytes))
    : new Map<string, string>();
  const embeddedFonts =
    fontTableXml && fontRels.size > 0
      ? extractEmbeddedFonts(fontTableXml, fontRels, archive)
      : [];

  const docXml = strFromU8(docXmlBytes);
  const blocks = extractBlocksFromDocumentXml(
    docXml,
    rels,
    archive,
    fontContext,
    stylesLayout,
    numberingTracker,
    settings,
  );
  const pageLayout = extractDocumentPageLayout(docXml, rels, archive, settings);

  let metadata: DocMetadata = {};
  const coreXmlBytes = lookupArchiveEntry(archive, 'docProps/core.xml');
  if (coreXmlBytes) {
    metadata = extractCoreMetadata(strFromU8(coreXmlBytes));
  }

  let wordCount = 0;
  let tableCount = 0;
  let imageCount = 0;
  for (const b of blocks) {
    if (b.kind === 'table') tableCount++;
    if (b.kind === 'image' || b.image) imageCount++;
    if (b.kind !== 'image') {
      const words = b.text.trim().split(/\s+/);
      if (words[0]) wordCount += words.length;
    }
  }

  const endTime = typeof performance !== 'undefined' ? performance.now() : Date.now();

  return {
    fileName,
    fileSize,
    format: 'docx',
    blocks,
    wordCount,
    tableCount,
    imageCount,
    parseTimeMs: Math.max(1, Math.round((endTime - startTime) * 10) / 10),
    metadata,
    pageLayout,
    ...(embeddedFonts.length > 0 ? { embeddedFonts } : {}),
  };
}

export interface DocxBuildImage {
  fileName: string;
  altText?: string;
  bytes: Uint8Array;
}

export interface DocxBuildBlock {
  kind: BlockKind;
  text?: string;
  runs?: DocRun[];
  tableRows?: string[][];
  tableCellStyles?: Array<Array<BlockStyle | undefined>>;
  style?: BlockStyle;
  image?: DocxBuildImage;
}

function buildRunPrXml(style?: BlockStyle): string {
  if (!style) return '';
  const rPrParts: string[] = [];
  if (style.bold) rPrParts.push('<w:b/>');
  if (style.italic) rPrParts.push('<w:i/>');
  if (style.underline) rPrParts.push('<w:u w:val="single"/>');
  if (style.strike) rPrParts.push('<w:strike/>');
  if (style.color) {
    rPrParts.push(`<w:color w:val="${style.color.replace(/^#/, '')}"/>`);
  }
  if (style.highlight) {
    if (style.highlight.startsWith('#')) {
      rPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${style.highlight.slice(1)}"/>`);
    } else {
      rPrParts.push(`<w:highlight w:val="${escapeXml(style.highlight)}"/>`);
    }
  }
  if (style.fontSizePt) {
    rPrParts.push(`<w:sz w:val="${Math.round(style.fontSizePt * 2)}"/>`);
  }
  if (style.fontFamily) {
    rPrParts.push(`<w:rFonts w:ascii="${escapeXml(style.fontFamily)}"/>`);
  }
  return rPrParts.length > 0 ? `<w:rPr>${rPrParts.join('')}</w:rPr>` : '';
}

function buildRunContentXml(text: string): string {
  const tokens = text.split(/(\t|\u00AD|\n)/);
  let xml = '';
  for (const token of tokens) {
    if (!token) continue;
    if (token === '\t') xml += '<w:tab/>';
    else if (token === '\u00AD') xml += '<w:softHyphen/>';
    else if (token === '\n') xml += '<w:br/>';
    else xml += `<w:t xml:space="preserve">${escapeXml(token)}</w:t>`;
  }
  return xml;
}

/**
 * Generates a valid OOXML .docx binary archive (Uint8Array) locally in-memory,
 * including optional paragraph/run styles, per-cell table styles, and embedded media images.
 */
export function buildDocxBuffer(
  blocks: DocxBuildBlock[],
  metadata: DocMetadata = {},
): Uint8Array {
  const bodyParts: string[] = [];
  const files: Record<string, Uint8Array> = {};
  const docRels: string[] = [];
  let relIdx = 1;

  for (const b of blocks) {
    if (b.kind === 'table' && b.tableRows && b.tableRows.length > 0) {
      const trs = b.tableRows
        .map((row, rowIdx) => {
          const tcs = row
            .map((cell, colIdx) => {
              const cellStyle = b.tableCellStyles?.[rowIdx]?.[colIdx];
              const cellAlign = cellStyle?.align
                ? `<w:pPr><w:jc w:val="${cellStyle.align === 'justify' ? 'both' : cellStyle.align}"/></w:pPr>`
                : '';
              const cellRPr = buildRunPrXml(cellStyle);
              const cellContent = buildRunContentXml(cell);
              return `<w:tc><w:p>${cellAlign}<w:r>${cellRPr}${cellContent}</w:r></w:p></w:tc>`;
            })
            .join('');
          return `<w:tr>${tcs}</w:tr>`;
        })
        .join('');
      bodyParts.push(`<w:tbl>${trs}</w:tbl>`);
      continue;
    }

    if (b.kind === 'image' && b.image) {
      const rId = `rIdImg${relIdx++}`;
      const target = `media/${b.image.fileName}`;
      files[`word/${target}`] = b.image.bytes;
      docRels.push(
        `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${target}"/>`,
      );
      const alt = escapeXml(b.image.altText ?? b.image.fileName);
      bodyParts.push(
        `<w:p><w:r><w:drawing><wp:inline><wp:docPr id="${relIdx}" name="${escapeXml(b.image.fileName)}" descr="${alt}"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="${rId}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
      );
      continue;
    }

    const pPrParts: string[] = [];
    if (b.kind === 'heading1') pPrParts.push('<w:pStyle w:val="Heading1"/>');
    else if (b.kind === 'heading2') pPrParts.push('<w:pStyle w:val="Heading2"/>');
    else if (b.kind === 'heading3') pPrParts.push('<w:pStyle w:val="Heading3"/>');
    else if (b.kind === 'list') {
      pPrParts.push('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
    }
    if (b.style?.align) {
      const val = b.style.align === 'justify' ? 'both' : b.style.align;
      pPrParts.push(`<w:jc w:val="${val}"/>`);
    }
    const pPr = pPrParts.length > 0 ? `<w:pPr>${pPrParts.join('')}</w:pPr>` : '';

    if (b.runs && b.runs.length > 0) {
      const runsXml = b.runs
        .map((run) => {
          const mergedStyle: BlockStyle | undefined =
            b.style || run.style ? { ...b.style, ...run.style } : undefined;
          return `<w:r>${buildRunPrXml(mergedStyle)}${buildRunContentXml(run.text)}</w:r>`;
        })
        .join('');
      bodyParts.push(`<w:p>${pPr}${runsXml}</w:p>`);
      continue;
    }

    const text = b.text ?? '';
    const rPr = buildRunPrXml(b.style);
    const runContent = buildRunContentXml(text);

    bodyParts.push(`<w:p>${pPr}<w:r>${rPr}${runContent}</w:r></w:p>`);
  }

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    ${bodyParts.join('\n    ')}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="svg" ContentType="image/svg+xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`;

  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`;

  const coreXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/">
  <dc:title>${escapeXml(metadata.title ?? 'Dokumen DocDiff')}</dc:title>
  <dc:creator>${escapeXml(metadata.creator ?? 'Tim Operasional')}</dc:creator>
  <cp:lastModifiedBy>${escapeXml(metadata.lastModifiedBy ?? 'Tim Legal')}</cp:lastModifiedBy>
  <dcterms:modified>${escapeXml(metadata.modified ?? '2026-11-25T10:00:00Z')}</dcterms:modified>
</cp:coreProperties>`;

  files['[Content_Types].xml'] = strToU8(contentTypesXml);
  files['_rels/.rels'] = strToU8(relsXml);
  files['word/document.xml'] = strToU8(documentXml);
  files['docProps/core.xml'] = strToU8(coreXml);

  if (docRels.length > 0) {
    const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${docRels.join('\n  ')}
</Relationships>`;
    files['word/_rels/document.xml.rels'] = strToU8(docRelsXml);
  }

  return zipSync(files, { level: 1 });
}
