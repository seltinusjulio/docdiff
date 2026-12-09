import assert from 'node:assert/strict';
import { strToU8, zipSync } from 'fflate';
import { test } from 'vitest';
import { parseDocxBuffer } from './docxParser';

function buildMinimalDocx(files: Record<string, string>): Uint8Array {
  const entries: Record<string, Uint8Array> = {};
  for (const [k, v] of Object.entries(files)) {
    entries[k] = strToU8(v);
  }
  return zipSync(entries, { level: 1 });
}

test('parseDocxBuffer extracts sectPr page size, landscape orientation, margins, columns, and header/footer', () => {
  const bytes = buildMinimalDocx({
    'word/document.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <w:body>
          <w:p>
            <w:pPr>
              <w:spacing w:before="240" w:after="160" w:line="360" w:lineRule="auto"/>
              <w:ind w:left="720" w:firstLine="360"/>
              <w:keepNext/>
              <w:shd w:val="clear" w:fill="EEF2FF"/>
            </w:pPr>
            <w:r><w:t>Paragraf Pertama</w:t></w:r>
          </w:p>
          <w:p><w:r><w:br w:type="page"/></w:r></w:p>
          <w:p>
            <w:r><w:lastRenderedPageBreak/><w:t>Paragraf Halaman Dua</w:t></w:r>
          </w:p>
          <w:sectPr>
            <w:headerReference w:type="default" r:id="rIdH1"/>
            <w:footerReference w:type="default" r:id="rIdF1"/>
            <w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>
            <w:pgMar w:top="1080" w:right="1440" w:bottom="1080" w:left="1440" w:header="540" w:footer="540"/>
            <w:cols w:num="2" w:space="720"/>
          </w:sectPr>
        </w:body>
      </w:document>`,
    'word/_rels/document.xml.rels': `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdH1" Target="header1.xml"/>
        <Relationship Id="rIdF1" Target="footer1.xml"/>
      </Relationships>`,
    'word/header1.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>RAHASIA — DOKUMEN INTERNAL</w:t></w:r></w:p>
      </w:hdr>`,
    'word/footer1.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Halaman </w:t></w:r><w:r><w:instrText> PAGE </w:instrText></w:r></w:p>
      </w:ftr>`,
  });

  const doc = parseDocxBuffer(bytes, 'test-layout.docx');
  assert.ok(doc.pageLayout, 'should populate pageLayout');
  assert.equal(doc.pageLayout.orientation, 'landscape');
  assert.equal(doc.pageLayout.widthPt, 792);
  assert.equal(doc.pageLayout.heightPt, 612);
  assert.equal(doc.pageLayout.marginTopPt, 54);
  assert.equal(doc.pageLayout.marginLeftPt, 72);
  assert.equal(doc.pageLayout.columns, 2);
  assert.equal(doc.pageLayout.columnGapPt, 36);
  assert.deepEqual(doc.pageLayout.header?.lines, ['RAHASIA — DOKUMEN INTERNAL']);
  assert.equal(doc.pageLayout.header?.align, 'right');
  assert.equal(doc.pageLayout.footer?.hasPageNumber, true);

  assert.equal(doc.blocks.length, 2);
  assert.equal(doc.blocks[0].printLayout?.spaceBeforePt, 12);
  assert.equal(doc.blocks[0].printLayout?.spaceAfterPt, 8);
  assert.equal(doc.blocks[0].printLayout?.lineHeightMultiple, 1.5);
  assert.equal(doc.blocks[0].printLayout?.indentLeftPt, 36);
  assert.equal(doc.blocks[0].printLayout?.firstLineIndentPt, 18);
  assert.equal(doc.blocks[0].printLayout?.keepWithNext, true);
  assert.equal(doc.blocks[0].printLayout?.shadingColor, '#EEF2FF');

  // Empty paragraph with <w:br w:type="page"/> propagates pageBreakBefore onto block[1]
  assert.equal(doc.blocks[1].printLayout?.pageBreakBefore, true);
  assert.equal(doc.blocks[1].printLayout?.lastRenderedPageBreak, true);
});

test('parseDocxBuffer resolves sequential list numbering, table grid widths, cell shading, and image EMU extents', () => {
  const bytes = buildMinimalDocx({
    'word/document.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <w:body>
          <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Butir satu</w:t></w:r></w:p>
          <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Butir dua</w:t></w:r></w:p>
          <w:tbl>
            <w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="6000"/></w:tblGrid>
            <w:tr>
              <w:tc><w:tcPr><w:shd w:val="clear" w:fill="1E293B"/></w:tcPr><w:p><w:r><w:t>Kode</w:t></w:r></w:p></w:tc>
              <w:tc><w:tcPr><w:shd w:val="clear" w:fill="1E293B"/></w:tcPr><w:p><w:r><w:t>Deskripsi</w:t></w:r></w:p></w:tc>
            </w:tr>
            <w:tr>
              <w:tc><w:p><w:r><w:t>A1</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>Item uji</w:t></w:r></w:p></w:tc>
            </w:tr>
          </w:tbl>
          <w:p>
            <w:r>
              <w:drawing>
                <wp:inline>
                  <wp:extent cx="3810000" cy="1905000"/>
                  <wp:docPr name="Diagram 1"/>
                  <a:blip r:embed="rIdImg1"/>
                </wp:inline>
              </w:drawing>
            </w:r>
          </w:p>
        </w:body>
      </w:document>`,
    'word/numbering.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:abstractNum w:abstractNumId="10">
          <w:lvl w:ilvl="0">
            <w:start w:val="1"/>
            <w:numFmt w:val="decimal"/>
            <w:lvlText w:val="%1."/>
          </w:lvl>
        </w:abstractNum>
        <w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num>
      </w:numbering>`,
    'word/_rels/document.xml.rels': `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdImg1" Target="media/diag.png"/>
      </Relationships>`,
    'word/media/diag.png': 'PNGDATA',
  });

  const doc = parseDocxBuffer(bytes, 'rich.docx');
  assert.equal(doc.blocks[0].printLayout?.listMarker, '1.');
  assert.equal(doc.blocks[1].printLayout?.listMarker, '2.');

  const tbl = doc.blocks[2];
  assert.equal(tbl.kind, 'table');
  assert.deepEqual(tbl.tableLayout?.colWidthsPt, [120, 300]);
  assert.equal(tbl.tableLayout?.cellShading?.[0]?.[0], '#1E293B');

  const img = doc.blocks[3];
  assert.equal(img.kind, 'image');
  assert.equal(img.image?.widthPt, 300); // 3,810,000 / 12,700 = 300pt
  assert.equal(img.image?.heightPt, 150); // 1,905,000 / 12,700 = 150pt
});
