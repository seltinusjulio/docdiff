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

test('preserves explicit 0pt spacing, exact lineRule, tabs/leaders/clear, run caps/vertAlign/letterSpacing, and settings.xml defaultTabStop', () => {
  const bytes = buildMinimalDocx({
    'word/settings.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:defaultTabStop w:val="540"/>
        <w:evenAndOddHeaders/>
      </w:settings>`,
    'word/styles.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:docDefaults>
          <w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:pPrDefault>
        </w:docDefaults>
        <w:style w:type="paragraph" w:styleId="TOCEntry">
          <w:pPr>
            <w:tabs>
              <w:tab w:val="left" w:pos="720"/>
              <w:tab w:val="right" w:pos="9000" w:leader="dot"/>
            </w:tabs>
          </w:pPr>
        </w:style>
      </w:styles>`,
    'word/document.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:p>
            <w:pPr>
              <w:pStyle w:val="TOCEntry"/>
              <w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/>
              <w:tabs><w:tab w:val="clear" w:pos="720"/></w:tabs>
              <w:pBdr>
                <w:top w:val="single" w:sz="8" w:color="1E293B"/>
                <w:bottom w:val="double" w:sz="6" w:color="2563EB"/>
              </w:pBdr>
            </w:pPr>
            <w:r><w:rPr><w:caps/><w:spacing w:val="40"/></w:rPr><w:t>Bab 1</w:t></w:r>
            <w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>a</w:t></w:r>
            <w:r><w:tab/><w:t>12</w:t></w:r>
          </w:p>
        </w:body>
      </w:document>`,
  });

  const doc = parseDocxBuffer(bytes, 'word-exact-spacing.docx');
  assert.equal(doc.pageLayout?.defaultTabStopPt, 27);
  assert.equal(doc.pageLayout?.evenAndOddHeaders, true);

  const b = doc.blocks[0];
  assert.equal(b.printLayout?.spaceBeforePt, 0);
  assert.equal(b.printLayout?.spaceAfterPt, 0);
  assert.equal(b.printLayout?.lineHeightPt, 14);
  assert.equal(b.printLayout?.lineHeightRule, 'exact');
  assert.equal(b.printLayout?.defaultTabStopPt, 27);
  // 720 twips (36pt) cleared; 9000 twips (450pt) right+dot remains
  assert.deepEqual(b.printLayout?.tabs, [{ posPt: 450, align: 'right', leader: 'dot' }]);
  assert.equal(b.printLayout?.borders?.top?.widthPt, 1);
  assert.equal(b.printLayout?.borders?.bottom?.style, 'double');
  assert.equal(b.runs?.[0].style?.allCaps, true);
  assert.equal(b.runs?.[0].style?.letterSpacingPt, 2);
  assert.equal(b.runs?.[1].style?.vertAlign, 'superscript');
});

test('distinguishes borderless vs styled Word tables, resolves vMerge rowSpans, cell margins, vAlign, and multi-paragraph cells', () => {
  const bytes = buildMinimalDocx({
    'word/styles.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="table" w:default="1" w:styleId="TableNormal">
          <w:tblPr>
            <w:tblCellMar>
              <w:top w:w="0" w:type="dxa"/>
              <w:left w:w="108" w:type="dxa"/>
              <w:bottom w:w="0" w:type="dxa"/>
              <w:right w:w="108" w:type="dxa"/>
            </w:tblCellMar>
          </w:tblPr>
        </w:style>
        <w:style w:type="table" w:styleId="TableGrid">
          <w:basedOn w:val="TableNormal"/>
          <w:tblPr>
            <w:tblBorders>
              <w:top w:val="single" w:sz="4" w:color="auto"/>
              <w:left w:val="single" w:sz="4" w:color="auto"/>
              <w:bottom w:val="single" w:sz="4" w:color="auto"/>
              <w:right w:val="single" w:sz="4" w:color="auto"/>
              <w:insideH w:val="single" w:sz="4" w:color="auto"/>
              <w:insideV w:val="single" w:sz="4" w:color="auto"/>
            </w:tblBorders>
          </w:tblPr>
        </w:style>
      </w:styles>`,
    'word/document.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:tbl>
            <w:tblPr><w:tblStyle w:val="TableNormal"/></w:tblPr>
            <w:tr>
              <w:tc><w:p><w:r><w:t>Pihak Pertama</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>Pihak Kedua</w:t></w:r></w:p></w:tc>
            </w:tr>
          </w:tbl>
          <w:tbl>
            <w:tblPr>
              <w:tblStyle w:val="TableGrid"/>
              <w:tblW w:w="4500" w:type="pct"/>
              <w:jc w:val="center"/>
            </w:tblPr>
            <w:tr>
              <w:trPr><w:trHeight w:val="480" w:hRule="exact"/></w:trPr>
              <w:tc>
                <w:tcPr><w:vMerge w:val="restart"/><w:vAlign w:val="center"/></w:tcPr>
                <w:p><w:r><w:t>Grup A</w:t></w:r></w:p>
              </w:tc>
              <w:tc>
                <w:p><w:r><w:t>Baris 1</w:t></w:r></w:p>
                <w:p><w:r><w:t>Baris 2</w:t></w:r></w:p>
              </w:tc>
            </w:tr>
            <w:tr>
              <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
              <w:tc><w:p><w:r><w:t>Item B</w:t></w:r></w:p></w:tc>
            </w:tr>
          </w:tbl>
        </w:body>
      </w:document>`,
  });

  const doc = parseDocxBuffer(bytes, 'tables-fidelity.docx');
  assert.equal(doc.blocks.length, 2);

  // Table 1 (TableNormal) stays authentically borderless with Word 0pt/5.4pt cell margins
  const borderless = doc.blocks[0];
  assert.equal(borderless.tableLayout?.hasBorders, false);
  assert.deepEqual(borderless.tableLayout?.cellMarginPt, { top: 0, right: 5.4, bottom: 0, left: 5.4 });

  // Table 2 (TableGrid) inherits borders, pct width, center align, vMerge rowSpans, vAlign, and multi-paragraph cells
  const grid = doc.blocks[1];
  assert.equal(grid.tableLayout?.hasBorders, true);
  assert.equal(grid.tableLayout?.tableWidthPct, 90);
  assert.equal(grid.tableLayout?.align, 'center');
  assert.deepEqual(grid.tableLayout?.cellRowSpans, [
    [2, 1],
    [0, 1],
  ]);
  assert.equal(grid.tableLayout?.cellVAlign?.[0]?.[0], 'center');
  assert.deepEqual(grid.tableLayout?.rowHeightsPt?.[0], { heightPt: 24, rule: 'exact' });
  assert.equal(grid.tableLayout?.cellParagraphs?.[0]?.[1]?.length, 2);
});

test('extracts multi-section portrait/landscape sectPr, titlePg first-page header, and numbering startOverride', () => {
  const bytes = buildMinimalDocx({
    'word/numbering.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:abstractNum w:abstractNumId="1">
          <w:lvl w:ilvl="0">
            <w:start w:val="1"/>
            <w:numFmt w:val="decimal"/>
            <w:lvlText w:val="%1."/>
          </w:lvl>
        </w:abstractNum>
        <w:num w:numId="5">
          <w:abstractNumId w:val="1"/>
          <w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/></w:lvlOverride>
        </w:num>
      </w:numbering>`,
    'word/_rels/document.xml.rels': `<?xml version="1.0" encoding="UTF-8"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdHDef" Target="header1.xml"/>
        <Relationship Id="rIdHFirst" Target="header2.xml"/>
      </Relationships>`,
    'word/header1.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:p><w:r><w:t>Header Umum</w:t></w:r></w:p>
      </w:hdr>`,
    'word/header2.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:p><w:r><w:t>Header Sampul</w:t></w:r></w:p>
      </w:hdr>`,
    'word/document.xml': `<?xml version="1.0" encoding="UTF-8"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <w:body>
          <w:p>
            <w:pPr>
              <w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr>
              <w:sectPr>
                <w:titlePg/>
                <w:headerReference w:type="default" r:id="rIdHDef"/>
                <w:headerReference w:type="first" r:id="rIdHFirst"/>
                <w:pgSz w:w="11906" w:h="16838"/>
              </w:sectPr>
            </w:pPr>
            <w:r><w:t>Bagian Potret</w:t></w:r>
          </w:p>
          <w:p><w:r><w:t>Lampiran Lanskap</w:t></w:r></w:p>
          <w:sectPr>
            <w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>
          </w:sectPr>
        </w:body>
      </w:document>`,
  });

  const doc = parseDocxBuffer(bytes, 'multi-section.docx');
  assert.equal(doc.blocks[0].printLayout?.listMarker, '4.');
  assert.equal(doc.pageLayout?.differentFirstPage, true);
  assert.deepEqual(doc.pageLayout?.firstPageHeader?.lines, ['Header Sampul']);
  assert.deepEqual(doc.pageLayout?.header?.lines, ['Header Umum']);
  assert.equal(doc.pageLayout?.sections?.length, 2);
  assert.equal(doc.pageLayout?.sections?.[0].orientation, 'portrait');
  assert.equal(doc.pageLayout?.sections?.[1].orientation, 'landscape');
  assert.equal(doc.blocks[1].printLayout?.sectionIndex, 1);
  assert.equal(doc.blocks[1].printLayout?.sectionBreakBefore, true);
});

