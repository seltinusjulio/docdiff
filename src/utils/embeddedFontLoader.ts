import { useEffect } from 'react';
import type { EmbeddedFont } from '../types/diff';
import { buildEmbeddedFontFamilyAlias, sanitizeFontFamilyName } from './fontStyle';

export function inferEmbeddedFontMimeAndFormat(bytes: Uint8Array): {
  mime: string;
  format: string;
} {
  if (bytes.byteLength >= 4) {
    const b0 = bytes[0];
    const b1 = bytes[1];
    const b2 = bytes[2];
    const b3 = bytes[3];
    if (b0 === 0x4f && b1 === 0x54 && b2 === 0x54 && b3 === 0x4f) {
      return { mime: 'font/otf', format: 'opentype' };
    }
    if (b0 === 0x77 && b1 === 0x4f && b2 === 0x46 && b3 === 0x32) {
      return { mime: 'font/woff2', format: 'woff2' };
    }
    if (b0 === 0x77 && b1 === 0x4f && b2 === 0x46 && b3 === 0x46) {
      return { mime: 'font/woff', format: 'woff' };
    }
  }
  return { mime: 'font/ttf', format: 'truetype' };
}

export function buildEmbeddedFontFaceRule(
  cleanFamily: string,
  blobUrl: string,
  weight: 'normal' | 'bold',
  style: 'normal' | 'italic',
  format: string,
): string {
  const alias = buildEmbeddedFontFamilyAlias(cleanFamily);
  return `@font-face {\n  font-family: "${alias}";\n  src: url("${blobUrl}") format("${format}");\n  font-weight: ${weight};\n  font-style: ${style};\n  font-display: swap;\n}`;
}

/**
 * Injects de-obfuscated embedded DOCX fonts into a managed <style> tag via CSS @font-face
 * and Blob URLs. Using CSS @font-face avoids Chrome's FontFace() constructor family-name
 * parsing quirks (e.g. font names containing digits/punctuation like "Parnumation 3.0")
 * and registers each font under an internal fallback alias so native OS fonts are never
 * shadowed by Word-subsetted .odttf binaries.
 */
export function useEmbeddedDocumentFonts(
  fontsA?: ReadonlyArray<EmbeddedFont>,
  fontsB?: ReadonlyArray<EmbeddedFont>,
): void {
  useEffect(() => {
    if (
      typeof document === 'undefined' ||
      typeof URL === 'undefined' ||
      typeof URL.createObjectURL !== 'function'
    ) {
      return undefined;
    }

    const combined = [...(fontsA ?? []), ...(fontsB ?? [])];
    if (combined.length === 0) return undefined;

    const uniqueFonts: EmbeddedFont[] = [];
    const seen = new Set<string>();
    for (const font of combined) {
      const cleanFamily = sanitizeFontFamilyName(font.family);
      if (!cleanFamily) continue;
      const dedupeKey = `${cleanFamily.toLowerCase()}|${font.weight}|${font.style}|${font.hash}`;
      if (seen.has(dedupeKey)) continue;
      seen.add(dedupeKey);
      uniqueFonts.push({ ...font, family: cleanFamily });
    }

    if (uniqueFonts.length === 0) return undefined;

    const objectUrls: string[] = [];
    const rules: string[] = [];

    for (const font of uniqueFonts) {
      try {
        const { mime, format } = inferEmbeddedFontMimeAndFormat(font.data);
        const buf = new ArrayBuffer(font.data.byteLength);
        new Uint8Array(buf).set(font.data);
        const blob = new Blob([buf], { type: mime });
        const url = URL.createObjectURL(blob);
        objectUrls.push(url);
        rules.push(buildEmbeddedFontFaceRule(font.family, url, font.weight, font.style, format));
      } catch {
        // Skip invalid font binary without affecting remaining fonts
      }
    }

    if (rules.length === 0) return undefined;

    const styleEl = document.createElement('style');
    styleEl.setAttribute('data-docdiff-embedded-fonts', 'true');
    styleEl.textContent = rules.join('\n');
    document.head.appendChild(styleEl);

    return () => {
      styleEl.remove();
      for (const url of objectUrls) {
        try {
          URL.revokeObjectURL(url);
        } catch {
          // Ignore cleanup errors
        }
      }
    };
  }, [fontsA, fontsB]);
}
