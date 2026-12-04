import { test } from 'vitest';
import assert from 'node:assert/strict';
import { strToU8, zipSync } from 'fflate';
import {
  buildDocxBuffer,
  decodeXmlEntities,
  deobfuscateOdttf,
  extractBlocksFromDocumentXml,
  parseDocxBuffer,
  parseStylesFontContext,
} from './docxParser';

test('decodeXmlEntities decodes standard and numeric XML entities', () => {
  assert.equal(decodeXmlEntities('PT A &amp; B &lt;2026&gt; &quot;Sah&quot; &#8212; OK'), 'PT A & B <2026> "Sah" — OK');
});

test('round-trips a real binary .docx with headings, lists, tables, and metadata', () => {
  const bytes = buildDocxBuffer(
    [
      { kind: 'heading1', text: 'Perjanjian Kerja Sama & NDA' },
      { kind: 'paragraph', text: 'Nilai kontrak sebesar Rp 100.000.000.' },
      { kind: 'list', text: 'Poin kepatuhan pertama.' },
      {
        kind: 'table',
        tableRows: [
          ['Item', 'Biaya'],
          ['Server', 'Rp 50.000.000'],
        ],
      },
    ],
    {
      title: 'PKS 2026',
      creator: 'Tim Legal',
    },
  );

  const parsed = parseDocxBuffer(bytes, 'pks-2026.docx');
  assert.equal(parsed.fileName, 'pks-2026.docx');
  assert.equal(parsed.blocks.length, 4);
  assert.equal(parsed.blocks[0].kind, 'heading1');
  assert.equal(parsed.blocks[0].text, 'Perjanjian Kerja Sama & NDA');
  assert.equal(parsed.blocks[2].kind, 'list');
  assert.equal(parsed.blocks[3].kind, 'table');
  assert.deepEqual(parsed.blocks[3].tableRows, [
    ['Item', 'Biaya'],
    ['Server', 'Rp 50.000.000'],
  ]);
  assert.equal(parsed.tableCount, 1);
  assert.equal(parsed.metadata.title, 'PKS 2026');
  assert.equal(parsed.metadata.creator, 'Tim Legal');
});

test('rejects invalid non-DOCX binary files with clear Indonesian error message', () => {
  const plainText = new TextEncoder().encode('Bukan file zip docx');
  assert.throws(
    () => parseDocxBuffer(plainText, 'catatan.txt'),
    /bukan dokumen DOCX yang valid/i,
  );
});

test('extracts OOXML formatting styles and embedded media images with deterministic hashes', () => {
  const svgA = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"><rect width="10" height="10"/></svg>');
  const svgB = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"><circle r="8"/></svg>');

  const docA = parseDocxBuffer(
    buildDocxBuffer([
      {
        kind: 'paragraph',
        text: 'Pasal Biaya Penting',
        style: { bold: true, italic: true, color: '#B91C1C', fontSizePt: 12, align: 'center' },
      },
      {
        kind: 'image',
        image: { fileName: 'diagram.svg', altText: 'Diagram A', bytes: svgA },
      },
    ]),
    'a.docx',
  );

  const docB = parseDocxBuffer(
    buildDocxBuffer([
      {
        kind: 'paragraph',
        text: 'Pasal Biaya Penting',
        style: { bold: false, fontSizePt: 11 },
      },
      {
        kind: 'image',
        image: { fileName: 'diagram.svg', altText: 'Diagram B', bytes: svgB },
      },
    ]),
    'b.docx',
  );

  assert.equal(docA.imageCount, 1);
  assert.equal(docA.blocks[0].style?.bold, true);
  assert.equal(docA.blocks[0].style?.italic, true);
  assert.equal(docA.blocks[0].style?.color, '#B91C1C');
  assert.equal(docA.blocks[0].style?.fontSizePt, 12);
  assert.equal(docA.blocks[0].style?.align, 'center');

  const imgA = docA.blocks[1].image;
  const imgB = docB.blocks[1].image;
  assert.ok(imgA && imgB);
  assert.equal(imgA.fileName, 'diagram.svg');
  assert.equal(imgA.altText, 'Diagram A');
  assert.ok(imgA.dataUrl?.startsWith('data:image/svg+xml;base64,'));
  assert.notEqual(imgA.hash, imgB.hash);
});

test('handles malformed out-of-range numeric XML entities without crashing', () => {
  assert.equal(decodeXmlEntities('A &#99999999; &#xFFFFFF; B'), 'A   B');
});

test('rejects empty files and legacy .doc (OLE2) binaries with actionable Indonesian messages', () => {
  assert.throws(() => parseDocxBuffer(new Uint8Array(0), 'kosong.docx'), /kosong/i);

  const ole2Header = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  assert.throws(
    () => parseDocxBuffer(ole2Header, 'surat-lama.doc'),
    /\.doc lama/i,
  );
});

test('preserves OOXML <w:softHyphen/> tags and literal soft hyphens as U+00AD without inserting spaces', () => {
  const xml = `
    <w:document><w:body>
      <w:p><w:r><w:t>per</w:t><w:softHyphen/><w:t>janjian</w:t></w:r></w:p>
      <w:p><w:r><w:t>per</w:t><w:softHyphen></w:softHyphen><w:t>ubahan</w:t></w:r></w:p>
      <w:p><w:r><w:t>ke&#xAD;sepakatan</w:t></w:r></w:p>
      <w:p><w:r><w:t>per</w:t><w:softHyphen/><w:br/><w:t>janjian</w:t></w:r></w:p>
      <w:tbl><w:tr><w:tc>
        <w:p><w:r><w:t>per</w:t><w:softHyphen/></w:r></w:p>
        <w:p><w:r><w:t>janjian</w:t></w:r></w:p>
      </w:tc></w:tr></w:tbl>
    </w:body></w:document>
  `;
  const blocks = extractBlocksFromDocumentXml(xml);
  assert.equal(blocks.length, 5);
  assert.equal(blocks[0].text, 'per\u00ADjanjian');
  assert.equal(blocks[1].text, 'per\u00ADubahan');
  assert.equal(blocks[2].text, 'ke\u00ADsepakatan');
  assert.equal(blocks[3].text, 'per\u00AD\njanjian');
  assert.equal(blocks[4].kind, 'table');
  assert.deepEqual(blocks[4].tableRows, [['per\u00ADjanjian']]);
});

test('resolves inherited font families from word/styles.xml and word/theme/theme1.xml', () => {
  const themeXml = `
    <a:theme><a:themeElements><a:fontScheme>
      <a:majorFont><a:latin typeface="Cambria"/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/></a:minorFont>
    </a:fontScheme></a:themeElements></a:theme>
  `;
  const stylesXml = `
    <w:styles>
      <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/></w:rPr></w:rPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:styleId="Heading1">
        <w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/></w:rPr>
      </w:style>
      <w:style w:type="paragraph" w:styleId="CodeBlock">
        <w:rPr><w:rFonts w:hAnsi="Courier New"/></w:rPr>
      </w:style>
    </w:styles>
  `;
  const docXml = `
    <w:document><w:body>
      <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Judul Utama</w:t></w:r></w:p>
      <w:p><w:r><w:t>Paragraf standar memakai default tema.</w:t></w:r></w:p>
      <w:p><w:pPr><w:pStyle w:val="CodeBlock"/></w:pPr><w:r><w:t>const x = 1;</w:t></w:r></w:p>
      <w:p><w:r><w:rPr><w:rFonts w:ascii="Times New Roman"/></w:rPr><w:t>Override manual.</w:t></w:r></w:p>
    </w:body></w:document>
  `;

  const ctx = parseStylesFontContext(stylesXml, themeXml);
  const blocks = extractBlocksFromDocumentXml(docXml, new Map(), undefined, ctx);

  assert.equal(blocks[0].style?.fontFamily, 'Cambria');
  assert.equal(blocks[1].style?.fontFamily, 'Calibri');
  assert.equal(blocks[2].style?.fontFamily, 'Courier New');
  assert.equal(blocks[3].style?.fontFamily, 'Times New Roman');
});

test('deobfuscateOdttf restores ECMA-376 XOR-obfuscated TTF/OTF headers and rejects invalid bytes', () => {
  const fontKey = '{6E9F2E43-7A82-4C11-9B10-1234567890AB}';
  const keyHex = '6E9F2E437A824C119B101234567890AB';
  const keyBytes = new Uint8Array(16);
  for (let i = 0; i < 16; i++) {
    keyBytes[i] = parseInt(keyHex.slice(i * 2, i * 2 + 2), 16);
  }

  // Construct minimal synthetic TrueType header (00 01 00 00) + payload (48 bytes)
  const plainTtf = new Uint8Array(48);
  plainTtf.set([0x00, 0x01, 0x00, 0x00, 0x00, 0x0c, 0x00, 0x80], 0);
  for (let i = 8; i < plainTtf.length; i++) plainTtf[i] = i;

  // Obfuscate first 32 bytes with ECMA-376 reverse-GUID byte order
  const odttf = new Uint8Array(plainTtf);
  for (let i = 0; i < 32; i++) {
    odttf[i] ^= keyBytes[15 - (i % 16)];
  }

  const restored = deobfuscateOdttf(odttf, fontKey);
  assert.ok(restored, 'Expected valid de-obfuscated TTF bytes');
  assert.deepEqual(restored, plainTtf);

  // Plain unobfuscated OpenType ("OTTO") passes through untouched
  const plainOtf = new Uint8Array(32);
  plainOtf.set([0x4f, 0x54, 0x54, 0x4f], 0);
  assert.deepEqual(deobfuscateOdttf(plainOtf), plainOtf);

  // Garbage bytes without matching header must return null
  assert.equal(deobfuscateOdttf(new Uint8Array(32).fill(0xaa), fontKey), null);
});

test('parseDocxBuffer extracts embedded custom fonts from word/fontTable.xml and word/fonts/*.odttf', () => {
  const fontKey = '{11223344-5566-7788-99AA-BBCCDDEEFF00}';
  const keyHex = '112233445566778899AABBCCDDEEFF00';
  const keyBytes = new Uint8Array(16);
  for (let i = 0; i < 16; i++) {
    keyBytes[i] = parseInt(keyHex.slice(i * 2, i * 2 + 2), 16);
  }

  const plainTtf = new Uint8Array(64);
  plainTtf.set([0x00, 0x01, 0x00, 0x00], 0);
  const odttf = new Uint8Array(plainTtf);
  for (let i = 0; i < 32; i++) {
    odttf[i] ^= keyBytes[15 - (i % 16)];
  }

  const docxBytes = zipSync({
    'word/document.xml': strToU8(
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="Brand Serif Custom"/></w:rPr><w:t>Judul Font Kustom</w:t></w:r></w:p></w:body></w:document>`,
    ),
    'word/fontTable.xml': strToU8(
      `<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:font w:name="Brand Serif Custom"><w:embedRegular r:id="rId1" w:fontKey="${fontKey}"/></w:font></w:fonts>`,
    ),
    'word/_rels/fontTable.xml.rels': strToU8(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font1.odttf"/></Relationships>`,
    ),
    'word/fonts/font1.odttf': odttf,
  });

  const parsed = parseDocxBuffer(docxBytes, 'custom-font.docx');
  assert.equal(parsed.blocks[0].style?.fontFamily, 'Brand Serif Custom');
  assert.equal(parsed.embeddedFonts?.length, 1);
  assert.equal(parsed.embeddedFonts?.[0].family, 'Brand Serif Custom');
  assert.equal(parsed.embeddedFonts?.[0].weight, 'normal');
  assert.equal(parsed.embeddedFonts?.[0].style, 'normal');
  assert.deepEqual(parsed.embeddedFonts?.[0].data, plainTtf);
});

test('paragraph-mark <w:pPr><w:rPr> Calibri does not shadow run-level Parnumation font', () => {
  const stylesXml = `
    <w:styles>
      <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr></w:rPrDefault></w:docDefaults>
    </w:styles>
  `;
  const docXml = `
    <w:document><w:body>
      <w:p>
        <w:pPr><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr></w:pPr>
        <w:r>
          <w:rPr><w:rFonts w:ascii="Parnumation 2" w:hAnsi="Parnumation 2"/></w:rPr>
          <w:t>j!j j 7 j6j 5 j.5 j6jj j 6 |5 5 j.5 j6jj j j 7|</w:t>
        </w:r>
      </w:p>
    </w:body></w:document>
  `;

  const ctx = parseStylesFontContext(stylesXml);
  const blocks = extractBlocksFromDocumentXml(docXml, new Map(), undefined, ctx);

  assert.equal(blocks.length, 1);
  assert.equal(blocks[0].style?.fontFamily, 'Parnumation 2');
});

test('resolves <w:rStyle> and <w:basedOn> inheritance chains and preserves mixed-font paragraph runs', () => {
  const stylesXml = `
    <w:styles>
      <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr></w:rPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:styleId="BaseNotasi">
        <w:rPr><w:rFonts w:ascii="Parnumation"/></w:rPr>
      </w:style>
      <w:style w:type="paragraph" w:styleId="BaitNotasi">
        <w:basedOn w:val="BaseNotasi"/>
      </w:style>
      <w:style w:type="character" w:styleId="CharNotasi">
        <w:rPr><w:rFonts w:ascii="Parnumation 3"/></w:rPr>
      </w:style>
    </w:styles>
  `;
  const docXml = `
    <w:document><w:body>
      <w:p>
        <w:pPr><w:pStyle w:val="BaitNotasi"/></w:pPr>
        <w:r><w:t>1 2 3 4 5</w:t></w:r>
      </w:p>
      <w:p>
        <w:r><w:t>S: </w:t></w:r>
        <w:r><w:rPr><w:rStyle w:val="CharNotasi"/></w:rPr><w:t>j!j j 7 j6j 5</w:t></w:r>
      </w:p>
    </w:body></w:document>
  `;

  const ctx = parseStylesFontContext(stylesXml);
  const blocks = extractBlocksFromDocumentXml(docXml, new Map(), undefined, ctx);

  assert.equal(blocks[0].style?.fontFamily, 'Parnumation');
  assert.equal(blocks[1].style?.fontFamily, 'Parnumation 3');
  assert.equal(blocks[1].runs?.length, 2);
  assert.equal(blocks[1].runs?.[0].style?.fontFamily, 'Calibri');
  assert.equal(blocks[1].runs?.[1].style?.fontFamily, 'Parnumation 3');
});

test('extracts per-cell font styles for tables containing Parnumation notation and lyric cells', () => {
  const stylesXml = `
    <w:styles>
      <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr></w:rPrDefault></w:docDefaults>
    </w:styles>
  `;
  const docXml = `
    <w:document><w:body>
      <w:tbl>
        <w:tr>
          <w:tc><w:p><w:r><w:rPr><w:rFonts w:ascii="Parnumation"/></w:rPr><w:t>j!j j 7 j6j 5</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Tuhan kasihanilah</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    </w:body></w:document>
  `;

  const ctx = parseStylesFontContext(stylesXml);
  const blocks = extractBlocksFromDocumentXml(docXml, new Map(), undefined, ctx);

  assert.equal(blocks.length, 1);
  assert.equal(blocks[0].kind, 'table');
  assert.equal(blocks[0].tableCellStyles?.[0]?.[0]?.fontFamily, 'Parnumation');
  assert.equal(blocks[0].tableCellStyles?.[0]?.[1]?.fontFamily, 'Calibri');
});

test('extracts embedded fonts with ./ relative rel targets, case-insensitive paths, mixed-endian GUID, and ignores altName fallback', () => {
  const fontKey = '{01020304-0506-0708-090A-0B0C0D0E0F10}';
  const keyHex = '0102030405060708090A0B0C0D0E0F10';
  const keyBytes = new Uint8Array(16);
  for (let i = 0; i < 16; i++) {
    keyBytes[i] = parseInt(keyHex.slice(i * 2, i * 2 + 2), 16);
  }
  const mixedOrder = [3, 2, 1, 0, 5, 4, 7, 6, 8, 9, 10, 11, 12, 13, 14, 15];

  const plainTtf = new Uint8Array(48);
  plainTtf.set([0x00, 0x01, 0x00, 0x00], 0);
  const odttf = new Uint8Array(plainTtf);
  for (let i = 0; i < 32; i++) {
    odttf[i] ^= keyBytes[mixedOrder[i % 16]];
  }

  const docxBytes = zipSync({
    'word/document.xml': strToU8(
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="Parnumation"/></w:rPr><w:t>j!j j 7</w:t></w:r></w:p></w:body></w:document>`,
    ),
    'word/fontTable.xml': strToU8(
      `<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:font w:name="Parnumation"><w:altName w:val="Arial"/><w:embedRegular r:id="rId1" w:fontKey="${fontKey}"/></w:font></w:fonts>`,
    ),
    'word/_rels/fontTable.xml.rels': strToU8(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="./fonts/Font1.ODTTF"/></Relationships>`,
    ),
    'word/fonts/font1.odttf': odttf,
  });

  const parsed = parseDocxBuffer(docxBytes, 'parnumation.docx');
  assert.equal(parsed.embeddedFonts?.length, 1);
  assert.equal(parsed.embeddedFonts?.[0].family, 'Parnumation');
  assert.deepEqual(parsed.embeddedFonts?.[0].data, plainTtf);
});

test('default Normal paragraph style font takes precedence over docDefaults Calibri', () => {
  const stylesXml = `
    <w:styles>
      <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr></w:rPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
        <w:rPr><w:rFonts w:ascii="Times New Roman"/></w:rPr>
      </w:style>
    </w:styles>
  `;
  const docXml = `
    <w:document><w:body>
      <w:p><w:r><w:t>Mazmur Tanggapan</w:t></w:r></w:p>
    </w:body></w:document>
  `;

  const ctx = parseStylesFontContext(stylesXml);
  const blocks = extractBlocksFromDocumentXml(docXml, new Map(), undefined, ctx);
  assert.equal(blocks[0].style?.fontFamily, 'Times New Roman');
});

test('inherits bold, size, color, align, and styleName from styles.xml and respects w:val="0" / auto overrides', () => {
  const stylesXml = `
    <w:styles>
      <w:docDefaults>
        <w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
      </w:docDefaults>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
        <w:name w:val="Normal"/>
      </w:style>
      <w:style w:type="paragraph" w:styleId="Heading1">
        <w:name w:val="Heading 1"/>
        <w:basedOn w:val="Normal"/>
        <w:pPr><w:jc w:val="center"/></w:pPr>
        <w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="32"/></w:rPr>
      </w:style>
    </w:styles>
  `;
  const docXml = `
    <w:document><w:body>
      <w:p>
        <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
        <w:r><w:t>Bab Satu</w:t></w:r>
      </w:p>
      <w:p>
        <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
        <w:r><w:rPr><w:b w:val="0"/><w:color w:val="auto"/></w:rPr><w:t>Judul Tanpa Tebal</w:t></w:r>
      </w:p>
    </w:body></w:document>
  `;

  const ctx = parseStylesFontContext(stylesXml);
  const blocks = extractBlocksFromDocumentXml(docXml, new Map(), undefined, ctx);

  assert.equal(blocks[0].style?.styleName, 'Heading 1');
  assert.equal(blocks[0].style?.bold, true);
  assert.equal(blocks[0].style?.color, '#2F5496');
  assert.equal(blocks[0].style?.fontSizePt, 16);
  assert.equal(blocks[0].style?.align, 'center');

  assert.equal(blocks[1].style?.styleName, 'Heading 1');
  assert.equal(blocks[1].style?.bold, undefined);
  assert.equal(blocks[1].style?.color, undefined);
  assert.equal(blocks[1].style?.fontSizePt, 16);
});

test('extracts strike, highlight/shading, and preserves minority inline styled runs without polluting paragraph summary', () => {
  const docXml = `
    <w:document><w:body>
      <w:p>
        <w:r><w:t>Perjanjian ini berlaku efektif untuk </w:t></w:r>
        <w:r><w:rPr><w:b/><w:color w:val="DC2626"/><w:highlight w:val="yellow"/></w:rPr><w:t>seluruh</w:t></w:r>
        <w:r><w:t> pihak yang menandatangani dokumen.</w:t></w:r>
      </w:p>
      <w:p>
        <w:r><w:rPr><w:strike/><w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/></w:rPr><w:t>Klausul dicoret</w:t></w:r>
      </w:p>
    </w:body></w:document>
  `;

  const blocks = extractBlocksFromDocumentXml(docXml);
  assert.equal(blocks.length, 2);

  // Minority styled word does not falsely mark the whole paragraph as bold/red/yellow
  assert.equal(blocks[0].style?.bold, undefined);
  assert.equal(blocks[0].style?.color, undefined);
  assert.equal(blocks[0].style?.highlight, undefined);
  assert.equal(blocks[0].runs?.length, 3);
  assert.equal(blocks[0].runs?.[1].text, 'seluruh');
  assert.equal(blocks[0].runs?.[1].style?.bold, true);
  assert.equal(blocks[0].runs?.[1].style?.color, '#DC2626');
  assert.equal(blocks[0].runs?.[1].style?.highlight, 'yellow');

  assert.equal(blocks[1].style?.strike, true);
  assert.equal(blocks[1].style?.highlight, '#FFF2CC');
});

test('preserves leading <w:tab/> and spaces without leaking <w:pPr><w:tabs> definitions and skips blank paragraphs', () => {
  const xml = `
    <w:document><w:body>
      <w:p>
        <w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>
        <w:r><w:tab/><w:t>Paragraf berindentasi tab.</w:t></w:r>
      </w:p>
      <w:p>
        <w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>
        <w:r><w:t xml:space="preserve">    Paragraf berindentasi spasi.</w:t></w:r>
      </w:p>
      <w:p>
        <w:r><w:tab/></w:r>
        <w:r><w:rPr><w:b/></w:rPr><w:t>Tebal</w:t></w:r>
        <w:r><w:t> biasa.</w:t></w:r>
      </w:p>
      <w:p><w:r><w:tab/><w:t xml:space="preserve">   </w:t></w:r></w:p>
    </w:body></w:document>
  `;

  const blocks = extractBlocksFromDocumentXml(xml);
  assert.equal(blocks.length, 3, 'Whitespace-only paragraph should still be skipped');
  assert.equal(blocks[0].text, '\tParagraf berindentasi tab.');
  assert.equal(blocks[1].text, '    Paragraf berindentasi spasi.');
  assert.equal(blocks[2].text, '\tTebal biasa.');
  assert.equal(blocks[2].runs?.[0].text, '\t');
  assert.equal(blocks[2].runs?.[1].text, 'Tebal');

  // Round-trip via buildDocxBuffer preserves leading and inline tabs
  const bytes = buildDocxBuffer([
    { kind: 'paragraph', text: '\tPasal 1:\tKetentuan Umum' },
  ]);
  const parsed = parseDocxBuffer(bytes, 'tab-roundtrip.docx');
  assert.equal(parsed.blocks[0].text, '\tPasal 1:\tKetentuan Umum');
});

