import { test } from 'vitest';
import assert from 'node:assert/strict';
import {
  buildDocxBuffer,
  decodeXmlEntities,
  extractBlocksFromDocumentXml,
  parseDocxBuffer,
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

test('preserves OOXML <w:softHyphen/> tags and literal soft hyphens as U+00AD', () => {
  const xml = `
    <w:document><w:body>
      <w:p><w:r><w:t>per</w:t><w:softHyphen/><w:t>janjian</w:t></w:r></w:p>
      <w:p><w:r><w:t>ke&#xAD;sepakatan</w:t></w:r></w:p>
    </w:body></w:document>
  `;
  const blocks = extractBlocksFromDocumentXml(xml);
  assert.equal(blocks.length, 2);
  assert.equal(blocks[0].text, 'per\u00ADjanjian');
  assert.equal(blocks[1].text, 'ke\u00ADsepakatan');
});
