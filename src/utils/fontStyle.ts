import type { CSSProperties } from 'react';
import type { BlockStyle } from '../types/diff';

const SERIF_HINTS =
  /\b(serif|times|georgia|cambria|garamond|palatino|book antiqua|bookman|baskerville|didot|bodoni|constantia|century|charter|minion|merriweather|lora|playfair|pt serif|source serif|liberation serif|noto serif)\b/i;

const MONO_HINTS =
  /\b(mono|courier|consolas|menlo|monaco|lucida console|fira code|jetbrains|source code|inconsolata|roboto mono|ubuntu mono|liberation mono|dejavu sans mono)\b/i;

const EMBEDDED_FONT_PREFIX = '__docdiff_embed_';

/**
 * Strips unsafe CSS characters from an OOXML font family name.
 */
export function sanitizeFontFamilyName(rawFontFamily?: string): string | undefined {
  if (!rawFontFamily) return undefined;
  const cleaned = rawFontFamily
    .replace(/["'\\;{}<>`\r\n\t]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
  return cleaned || undefined;
}

/**
 * Internal CSS family alias used for @font-face rules extracted from .docx files.
 * Keeping embedded fonts behind an alias ensures locally installed complete OS fonts
 * are never shadowed or broken by Word-subsetted .odttf binaries, while still
 * automatically rendering embedded custom fonts on devices that lack them locally.
 */
export function buildEmbeddedFontFamilyAlias(cleanFontFamily: string): string {
  return `${EMBEDDED_FONT_PREFIX}${cleanFontFamily.toLowerCase()}`;
}

const METRIC_EQUIVALENT_FALLBACKS: Record<string, string> = {
  calibri: '"Carlito", "Liberation Sans", "Segoe UI"',
  'calibri light': '"Carlito", "Liberation Sans", "Segoe UI Light"',
  cambria: '"Caladea", "Liberation Serif", Georgia',
  'cambria math': '"Caladea", "Liberation Serif", Georgia',
  arial: '"Liberation Sans", "Arimo", "Helvetica Neue", Helvetica',
  'arial narrow': '"Liberation Sans Narrow", "Arial Narrow"',
  'times new roman': '"Liberation Serif", "Tinos", "Times"',
  'courier new': '"Liberation Mono", "Cousine", "Courier"',
  georgia: '"Gelasio", "Liberation Serif"',
  garamond: '"EB Garamond", "Liberation Serif"',
  consolas: '"Inconsolata", "Liberation Mono", "Courier New"',
  verdana: '"DejaVu Sans", "Liberation Sans"',
  tahoma: '"Liberation Sans", "DejaVu Sans"',
  aptos: '"Carlito", "Liberation Sans", "Inter", "Segoe UI"',
  'aptos display': '"Carlito", "Liberation Sans", "Inter", "Segoe UI"',
};

/**
 * Sanitizes an OOXML font family name and builds a safe CSS font-family stack:
 * 1. Exact local font family name (uses full native OS font if installed)
 * 2. Embedded DOCX font alias (uses extracted .odttf/.ttf if not installed locally)
 * 3. Metric-compatible open-source equivalent (e.g. Carlito for Calibri, Liberation Serif for Times New Roman)
 * 4. Matching generic fallback (serif, monospace, or sans-serif)
 */
export function buildDocumentFontStack(rawFontFamily?: string): string | undefined {
  const cleaned = sanitizeFontFamilyName(rawFontFamily);
  if (!cleaned) return undefined;

  const localQuoted = `"${cleaned}"`;
  const embeddedQuoted = `"${buildEmbeddedFontFamilyAlias(cleaned)}"`;
  const metricFallback = METRIC_EQUIVALENT_FALLBACKS[cleaned.toLowerCase()];
  const middle = metricFallback ? `, ${metricFallback}` : '';

  if (MONO_HINTS.test(cleaned)) {
    return `${localQuoted}, ${embeddedQuoted}${middle}, ui-monospace, "Courier New", monospace`;
  }
  if (SERIF_HINTS.test(cleaned)) {
    return `${localQuoted}, ${embeddedQuoted}${middle}, Georgia, "Times New Roman", serif`;
  }
  return `${localQuoted}, ${embeddedQuoted}${middle}, var(--font-sans), -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif`;
}

/**
 * Converts Word point sizes (pt) to clamped CSS pixels (11px–26px) so document
 * hierarchy is visible without distorting virtualized comparison rows.
 */
export function computeClampedFontSizePx(fontSizePt?: number): number | undefined {
  if (fontSizePt === undefined || !Number.isFinite(fontSizePt) || fontSizePt <= 0) {
    return undefined;
  }
  const px = Math.round(fontSizePt * (96 / 72) * 10) / 10;
  return Math.min(26, Math.max(11, px));
}

const WORD_HIGHLIGHT_MAP: Record<string, string> = {
  yellow: '#fef08a',
  green: '#bbf7d0',
  cyan: '#a5f3fc',
  magenta: '#f5d0fe',
  blue: '#bfdbfe',
  red: '#fecaca',
  darkblue: '#93c5fd',
  darkcyan: '#67e8f9',
  darkgreen: '#86efac',
  darkmagenta: '#e879f9',
  darkred: '#fca5a5',
  darkyellow: '#fde047',
  darkgray: '#cbd5e1',
  lightgray: '#e2e8f0',
  black: '#1e293b',
};

export function resolveHighlightCssColor(highlight?: string): string | undefined {
  if (!highlight) return undefined;
  const trimmed = highlight.trim();
  if (!trimmed) return undefined;
  if (/^#[0-9a-fA-F]{6}$/.test(trimmed)) return trimmed;
  return WORD_HIGHLIGHT_MAP[trimmed.toLowerCase()];
}

/**
 * Builds inline CSS properties for rendering document typography in "Gaya & Gambar" mode.
 */
export function buildBlockInlineStyle(
  style: BlockStyle | undefined,
  enabled: boolean,
  allowColor = true,
): CSSProperties | undefined {
  if (!enabled || !style) return undefined;
  const css: CSSProperties = {};
  const fontFamily = buildDocumentFontStack(style.fontFamily);
  if (fontFamily) {
    css.fontFamily = fontFamily;
  }
  const fontSize = computeClampedFontSizePx(style.fontSizePt);
  if (fontSize !== undefined) {
    css.fontSize = `${fontSize}px`;
  }
  if (allowColor && style.color) {
    css.color = style.color;
  }
  if (allowColor && style.highlight) {
    const bg = resolveHighlightCssColor(style.highlight);
    if (bg) {
      css.backgroundColor = bg;
      css.borderRadius = '2px';
    }
  }
  return Object.keys(css).length > 0 ? css : undefined;
}
