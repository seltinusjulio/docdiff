import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import type {
  BlockKind,
  BlockStyle,
  DocBlock,
  DocImage,
  DocMetadata,
  ParsedDocument,
} from '../types/diff';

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

/**
 * Parses word/_rels/document.xml.rels into a Map of rId -> normalized archive path (e.g. "word/media/image1.png").
 */
function parseRelationships(relsXml: string): Map<string, string> {
  const map = new Map<string, string>();
  const relRegex = /<Relationship\b([^>]+)\/?>/gi;
  let m: RegExpExecArray | null;
  while ((m = relRegex.exec(relsXml)) !== null) {
    const attrs = m[1];
    const idMatch = /\bId="([^"]+)"/i.exec(attrs);
    const targetMatch = /\bTarget="([^"]+)"/i.exec(attrs);
    if (idMatch && targetMatch) {
      let target = targetMatch[1].replace(/^\/+/, '');
      if (target.startsWith('../')) target = target.slice(3);
      else if (!target.startsWith('word/')) target = `word/${target}`;
      map.set(idMatch[1], target);
    }
  }
  return map;
}

/**
 * Extracts text from a single <w:p> XML fragment, respecting <w:t>, <w:tab/>, <w:br/>,
 * <w:softHyphen/>, and skipping <w:del> (Word tracked deletions).
 */
function extractParagraphText(pXml: string): string {
  const cleaned = pXml.replace(/<w:del\b[\s\S]*?<\/w:del>/g, '');
  let out = '';
  const tokenRegex =
    /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\s*\/>|<w:br(?:\s[^>]*)?\/>|<w:cr\s*\/>|<w:softHyphen\s*\/>/g;
  let match: RegExpExecArray | null;
  while ((match = tokenRegex.exec(cleaned)) !== null) {
    if (match[1] !== undefined) {
      out += decodeXmlEntities(match[1]);
    } else if (match[0].startsWith('<w:tab')) {
      out += '\t';
    } else if (match[0].startsWith('<w:softHyphen')) {
      out += '\u00AD';
    } else {
      out += '\n';
    }
  }
  return out.trim();
}

/**
 * Extracts lightweight formatting properties (<w:rPr> & <w:pPr>) from a paragraph fragment.
 */
function extractParagraphStyle(pXml: string): BlockStyle | undefined {
  const style: BlockStyle = {};
  const cleaned = pXml.replace(/<w:del\b[\s\S]*?<\/w:del>/g, '');

  // Bold: <w:b/> or <w:b w:val="1|true"/> (excluding explicit false/0)
  if (/<w:b(?:\s+w:val="(?:true|1)")?\s*\/>/i.test(cleaned)) {
    style.bold = true;
  }
  if (/<w:i(?:\s+w:val="(?:true|1)")?\s*\/>/i.test(cleaned)) {
    style.italic = true;
  }
  const uMatch = /<w:u\b[^>]*w:val="([^"]+)"/i.exec(cleaned);
  if (uMatch && uMatch[1].toLowerCase() !== 'none') {
    style.underline = true;
  }
  const colorMatch = /<w:color\b[^>]*w:val="([0-9a-fA-F]{6})"/i.exec(cleaned);
  if (colorMatch) {
    style.color = `#${colorMatch[1].toUpperCase()}`;
  }
  const szMatch = /<w:sz\b[^>]*w:val="(\d+)"/i.exec(cleaned);
  if (szMatch) {
    const halfPts = parseInt(szMatch[1], 10);
    if (!Number.isNaN(halfPts) && halfPts > 0) {
      style.fontSizePt = halfPts / 2;
    }
  }
  const jcMatch = /<w:jc\b[^>]*w:val="([^"]+)"/i.exec(cleaned);
  if (jcMatch) {
    const val = jcMatch[1].toLowerCase();
    if (val === 'center') style.align = 'center';
    else if (val === 'right' || val === 'end') style.align = 'right';
    else if (val === 'both' || val === 'distribute') style.align = 'justify';
    else if (val === 'left' || val === 'start') style.align = 'left';
  }
  const fontMatch = /<w:rFonts\b[^>]*w:ascii="([^"]+)"/i.exec(cleaned);
  if (fontMatch) {
    style.fontFamily = decodeXmlEntities(fontMatch[1]);
  }

  return Object.keys(style).length > 0 ? style : undefined;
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
  const bytes = archive?.[archivePath];

  if (!bytes) {
    return {
      fileName,
      mimeType,
      byteLength: 0,
      hash: rId,
      altText,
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
  };
}

function detectParagraphKind(pXml: string): BlockKind {
  const styleMatch = /<w:pStyle\b[^>]*w:val="([^"]+)"/i.exec(pXml);
  if (styleMatch) {
    const val = styleMatch[1].toLowerCase();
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
  if (/<w:numPr\b/.test(pXml)) {
    return 'list';
  }
  return 'paragraph';
}

function parseTableXml(tblXml: string): string[][] {
  const rows: string[][] = [];
  const trRegex = /<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/g;
  let trMatch: RegExpExecArray | null;
  while ((trMatch = trRegex.exec(tblXml)) !== null) {
    const cells: string[] = [];
    const tcRegex = /<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/g;
    let tcMatch: RegExpExecArray | null;
    while ((tcMatch = tcRegex.exec(trMatch[1])) !== null) {
      const pTexts: string[] = [];
      const pRegex = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g;
      let pMatch: RegExpExecArray | null;
      while ((pMatch = pRegex.exec(tcMatch[1])) !== null) {
        const t = extractParagraphText(pMatch[1]);
        if (t) pTexts.push(t);
      }
      cells.push(pTexts.join(' '));
    }
    if (cells.length > 0) {
      rows.push(cells);
    }
  }
  return rows;
}

/**
 * Extracts top-level blocks (<w:p>, <w:tbl>, and embedded images) inside <w:body>
 * in linear O(N) scan without browser DOMParser dependency.
 */
export function extractBlocksFromDocumentXml(
  xml: string,
  rels: Map<string, string> = new Map(),
  archive?: Record<string, Uint8Array>,
): DocBlock[] {
  const bodyMatch = /<w:body\b[^>]*>([\s\S]*)<\/w:body>/.exec(xml);
  const body = bodyMatch ? bodyMatch[1] : xml;

  const blocks: DocBlock[] = [];
  let blockId = 0;
  let pos = 0;
  const len = body.length;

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
      const tableRows = parseTableXml(tblXml);
      if (tableRows.length > 0) {
        const flatText = tableRows.map((r) => r.join(' | ')).join('\n');
        if (flatText.trim().length > 0) {
          blocks.push({
            id: blockId++,
            kind: 'table',
            text: flatText,
            tableRows,
          });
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
      const style = extractParagraphStyle(pXml);

      if (image && !text) {
        blocks.push({
          id: blockId++,
          kind: 'image',
          text: image.altText ? `[Gambar: ${image.altText}]` : `[Gambar: ${image.fileName}]`,
          image,
          style,
        });
      } else if (text.length > 0) {
        blocks.push({
          id: blockId++,
          kind: detectParagraphKind(pXml),
          text,
          style,
          image,
        });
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
        const name = file.name;
        if (
          name === 'word/document.xml' ||
          name === 'word/_rels/document.xml.rels' ||
          name === 'docProps/core.xml'
        ) {
          return file.originalSize <= MAX_XML_ENTRY_BYTES;
        }
        if (name.startsWith('word/media/')) {
          return file.originalSize <= MAX_MEDIA_ENTRY_BYTES;
        }
        return false;
      },
    });
  } catch {
    throw new Error(
      `Gagal mengekstrak arsip "${fileName}". Berkas mungkin rusak atau terenkripsi dengan kata sandi.`,
    );
  }

  const docXmlBytes = archive['word/document.xml'];
  if (!docXmlBytes) {
    throw new Error(
      `Struktur "word/document.xml" tidak ditemukan di dalam "${fileName}". Pastikan berkas merupakan dokumen .docx standar.`,
    );
  }

  const rels = archive['word/_rels/document.xml.rels']
    ? parseRelationships(strFromU8(archive['word/_rels/document.xml.rels']))
    : new Map<string, string>();

  const docXml = strFromU8(docXmlBytes);
  const blocks = extractBlocksFromDocumentXml(docXml, rels, archive);

  let metadata: DocMetadata = {};
  if (archive['docProps/core.xml']) {
    metadata = extractCoreMetadata(strFromU8(archive['docProps/core.xml']));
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
    blocks,
    wordCount,
    tableCount,
    imageCount,
    parseTimeMs: Math.max(1, Math.round((endTime - startTime) * 10) / 10),
    metadata,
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
  tableRows?: string[][];
  style?: BlockStyle;
  image?: DocxBuildImage;
}

/**
 * Generates a valid OOXML .docx binary archive (Uint8Array) locally in-memory,
 * including optional paragraph/run styles and embedded media images.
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
        .map((row) => {
          const tcs = row
            .map(
              (cell) =>
                `<w:tc><w:p><w:r><w:t xml:space="preserve">${escapeXml(cell)}</w:t></w:r></w:p></w:tc>`,
            )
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

    const text = b.text ?? '';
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

    const rPrParts: string[] = [];
    if (b.style?.bold) rPrParts.push('<w:b/>');
    if (b.style?.italic) rPrParts.push('<w:i/>');
    if (b.style?.underline) rPrParts.push('<w:u w:val="single"/>');
    if (b.style?.color) {
      rPrParts.push(`<w:color w:val="${b.style.color.replace(/^#/, '')}"/>`);
    }
    if (b.style?.fontSizePt) {
      rPrParts.push(`<w:sz w:val="${Math.round(b.style.fontSizePt * 2)}"/>`);
    }
    if (b.style?.fontFamily) {
      rPrParts.push(`<w:rFonts w:ascii="${escapeXml(b.style.fontFamily)}"/>`);
    }
    const rPr = rPrParts.length > 0 ? `<w:rPr>${rPrParts.join('')}</w:rPr>` : '';

    bodyParts.push(
      `<w:p>${pPr}<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`,
    );
  }

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    ${bodyParts.join('\n    ')}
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
