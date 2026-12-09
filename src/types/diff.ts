export type BlockKind =
  | 'heading1'
  | 'heading2'
  | 'heading3'
  | 'paragraph'
  | 'list'
  | 'table'
  | 'image';

export type CompareMode = 'text' | 'full';

export interface BlockStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  allCaps?: boolean;
  smallCaps?: boolean;
  vertAlign?: 'superscript' | 'subscript';
  letterSpacingPt?: number;
  color?: string;
  highlight?: string;
  fontSizePt?: number;
  align?: 'left' | 'center' | 'right' | 'justify';
  fontFamily?: string;
  styleName?: string;
}

export interface DocImage {
  fileName: string;
  mimeType: string;
  byteLength: number;
  hash: string;
  altText?: string;
  dataUrl?: string;
  /** Exact print width in typographic points (1 pt = 1/72 in) from <wp:extent cx> */
  widthPt?: number;
  /** Exact print height in typographic points (1 pt = 1/72 in) from <wp:extent cy> */
  heightPt?: number;
}

export interface DocRun {
  text: string;
  style?: BlockStyle;
}

export interface TabStopDef {
  posPt: number;
  align: 'left' | 'center' | 'right' | 'decimal';
  leader?: 'none' | 'dot' | 'hyphen' | 'underscore';
}

export interface BorderSideStyle {
  style: 'none' | 'single' | 'double' | 'dashed' | 'dotted';
  widthPt: number;
  color: string;
}

export interface BoxBorders {
  top?: BorderSideStyle;
  right?: BorderSideStyle;
  bottom?: BorderSideStyle;
  left?: BorderSideStyle;
}

export interface TableBorders extends BoxBorders {
  insideH?: BorderSideStyle;
  insideV?: BorderSideStyle;
}

export interface BlockPrintLayout {
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  /** Proportional line height multiple (e.g. 1.15, 1.5) from <w:spacing w:line> */
  lineHeightMultiple?: number;
  /** Exact/atLeast line height in pt when lineRule is exact/atLeast */
  lineHeightPt?: number;
  /** OOXML <w:spacing w:lineRule> ('auto' | 'exact' | 'atLeast') */
  lineHeightRule?: 'auto' | 'exact' | 'atLeast';
  indentLeftPt?: number;
  indentRightPt?: number;
  /** Positive for first-line indent, negative for hanging indent */
  firstLineIndentPt?: number;
  /** Explicit Word page break (<w:pageBreakBefore/> or <w:br w:type="page"/>) */
  pageBreakBefore?: boolean;
  /** Soft page break saved by Microsoft Word (<w:lastRenderedPageBreak/>) */
  lastRenderedPageBreak?: boolean;
  /** True when this block starts a new page-breaking Word section (<w:sectPr>) */
  sectionBreakBefore?: boolean;
  /** Zero-based index into DocPageLayout.sections when the document has multiple sections */
  sectionIndex?: number;
  /** Prevents orphaned headings at page bottom (<w:keepNext/>) */
  keepWithNext?: boolean;
  /** Paragraph background shading color (#RRGGBB) from <w:shd w:fill> */
  shadingColor?: string;
  /** Paragraph bottom border color (#RRGGBB) from <w:pBdr><w:bottom> */
  borderBottomColor?: string;
  /** Full 4-side OOXML paragraph borders from <w:pBdr> */
  borders?: BoxBorders;
  /** Rendered Word list marker (e.g. "•", "1.", "a.") resolved from numbering.xml */
  listMarker?: string;
  /** Zero-based list nesting level from <w:ilvl> */
  listLevel?: number;
  /** Optional list marker font/color/bold style from <w:lvl><w:rPr> */
  listMarkerStyle?: BlockStyle;
  /** Separator after list marker from <w:lvl><w:suff> */
  listSuffix?: 'tab' | 'space' | 'nothing';
  /** Paragraph tab stops from <w:pPr><w:tabs> (merged with style inheritance) */
  tabs?: TabStopDef[];
  /** Document default tab stop interval in pt (word/settings.xml <w:defaultTabStop>, default 36pt) */
  defaultTabStopPt?: number;
}

export interface TableCellParagraph {
  text: string;
  style?: BlockStyle;
  runs?: DocRun[];
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineHeightMultiple?: number;
  lineHeightPt?: number;
  lineHeightRule?: 'auto' | 'exact' | 'atLeast';
  indentLeftPt?: number;
  firstLineIndentPt?: number;
  listMarker?: string;
}

export interface TablePrintLayout {
  /** Column widths in points from <w:tblGrid><w:gridCol> */
  colWidthsPt?: number[];
  /** Explicit table width in pt from <w:tblW w:type="dxa"> */
  tableWidthPt?: number;
  /** Explicit table width in percentage (0–100) from <w:tblW w:type="pct"> */
  tableWidthPct?: number;
  /** Horizontal table alignment on the page from <w:tblPr><w:jc> */
  align?: 'left' | 'center' | 'right';
  /** Left table indent in pt from <w:tblInd> */
  indentLeftPt?: number;
  /** Default cell padding in pt from <w:tblCellMar> (Word default: 0pt top/bottom, 5.4pt left/right) */
  cellMarginPt?: { top: number; right: number; bottom: number; left: number };
  /** Whether the table renders visible grid borders */
  hasBorders?: boolean;
  /** Primary table border color (#RRGGBB) */
  borderColor?: string;
  /** Per-side table borders resolved from <w:tblStyle> + <w:tblBorders> */
  borders?: TableBorders;
  /** Per-cell background shading (#RRGGBB) from <w:tcPr><w:shd> */
  cellShading?: Array<Array<string | undefined>>;
  /** Per-cell horizontal column span from <w:gridSpan> */
  cellColSpans?: Array<Array<number>>;
  /** Per-cell vertical row span from <w:vMerge> (>1 = restart span, 0 = merged continuation) */
  cellRowSpans?: Array<Array<number>>;
  /** Per-cell border overrides from <w:tcPr><w:tcBorders> */
  cellBorders?: Array<Array<BoxBorders | undefined>>;
  /** Per-cell vertical alignment from <w:tcPr><w:vAlign> */
  cellVAlign?: Array<Array<'top' | 'center' | 'bottom' | undefined>>;
  /** Per-row height rules from <w:trPr><w:trHeight> */
  rowHeightsPt?: Array<{ heightPt: number; rule: 'exact' | 'atLeast' } | undefined>;
  /** Per-row repeating header flag from <w:trPr><w:tblHeader/> */
  headerRowFlags?: boolean[];
  /** Preserved multi-paragraph runs and alignment inside each table cell */
  cellParagraphs?: Array<Array<TableCellParagraph[] | undefined>>;
}

export interface HeaderFooterParagraph {
  text: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  style?: BlockStyle;
  runs?: DocRun[];
  tabs?: TabStopDef[];
  borderBottom?: BorderSideStyle;
  borderTop?: BorderSideStyle;
  hasPageField?: boolean;
  hasNumPagesField?: boolean;
}

export interface DocPageHeaderFooter {
  lines: string[];
  align?: 'left' | 'center' | 'right';
  hasPageNumber?: boolean;
  hasNumPages?: boolean;
  paragraphs?: HeaderFooterParagraph[];
}

export interface DocPageLayout {
  /** Physical page width in points (A4 = 595.3pt, Letter = 612pt) */
  widthPt: number;
  /** Physical page height in points (A4 = 841.9pt, Letter = 792pt) */
  heightPt: number;
  orientation: 'portrait' | 'landscape';
  marginTopPt: number;
  marginRightPt: number;
  marginBottomPt: number;
  marginLeftPt: number;
  headerDistancePt: number;
  footerDistancePt: number;
  columns?: number;
  columnGapPt?: number;
  defaultTabStopPt?: number;
  differentFirstPage?: boolean;
  evenAndOddHeaders?: boolean;
  header?: DocPageHeaderFooter;
  footer?: DocPageHeaderFooter;
  firstPageHeader?: DocPageHeaderFooter;
  firstPageFooter?: DocPageHeaderFooter;
  evenPageHeader?: DocPageHeaderFooter;
  evenPageFooter?: DocPageHeaderFooter;
  /** Per-section page setups when a document has multiple <w:sectPr> blocks */
  sections?: DocPageLayout[];
}

export interface DocBlock {
  id: number;
  kind: BlockKind;
  text: string;
  /** Structured table cells when kind === 'table' */
  tableRows?: string[][];
  /** Per-cell formatting summary when kind === 'table' */
  tableCellStyles?: Array<Array<BlockStyle | undefined>>;
  /** Extracted OOXML paragraph/run formatting summary */
  style?: BlockStyle;
  /** Per-run segments preserved when a paragraph mixes distinct fonts or styles */
  runs?: DocRun[];
  /** Extracted embedded image metadata and optional inline preview */
  image?: DocImage;
  /** Authentic OOXML print-layout geometry (spacing, indents, breaks, markers) */
  printLayout?: BlockPrintLayout;
  /** Authentic OOXML table print geometry (column widths, borders, cell shading) */
  tableLayout?: TablePrintLayout;
}

export interface DocMetadata {
  title?: string;
  creator?: string;
  lastModifiedBy?: string;
  modified?: string;
}

export interface EmbeddedFont {
  family: string;
  weight: 'normal' | 'bold';
  style: 'normal' | 'italic';
  fileName: string;
  hash: string;
  /** De-obfuscated TrueType/OpenType bytes ready for browser FontFace API */
  data: Uint8Array;
}

export type DocumentFormat = 'docx' | 'pdf';

export interface ParsedDocument {
  fileName: string;
  fileSize: number;
  format?: DocumentFormat;
  pageCount?: number;
  blocks: DocBlock[];
  wordCount: number;
  tableCount: number;
  imageCount: number;
  parseTimeMs: number;
  metadata: DocMetadata;
  embeddedFonts?: EmbeddedFont[];
  /** Authentic OOXML page setup (size, margins, columns, header/footer) for Word Print Layout */
  pageLayout?: DocPageLayout;
  /** Preserved raw PDF binary for full page-by-page visual canvas comparison */
  rawPdfBytes?: Uint8Array;
}

export type WordSpanType = 'equal' | 'insert' | 'delete';

export interface WordSpan {
  type: WordSpanType;
  text: string;
}

export type DiffRowType = 'equal' | 'insert' | 'delete' | 'modify';

export type TableCellDiffType = 'equal' | 'insert' | 'delete' | 'modify' | 'style-only';

export interface TableCellDiff {
  type: TableCellDiffType;
  oldText?: string;
  newText?: string;
  oldStyle?: BlockStyle;
  newStyle?: BlockStyle;
  oldSpans?: WordSpan[];
  newSpans?: WordSpan[];
  unifiedSpans?: WordSpan[];
  /** Human-readable formatting differences for this cell when compareMode === 'full' */
  styleChanges?: string[];
  /** True when cell text contains changed spaces or tabs */
  hasWhitespaceDiff?: boolean;
}

export interface TableDiffRow {
  type: DiffRowType;
  oldRowIndex?: number;
  newRowIndex?: number;
  cells: TableCellDiff[];
}

export interface TableDiff {
  columnCount: number;
  rows: TableDiffRow[];
  stats: {
    addedRows: number;
    removedRows: number;
    modifiedRows: number;
    modifiedCells: number;
    styleChangedCells: number;
  };
}

export interface DiffRow {
  id: number;
  type: DiffRowType;
  oldBlock?: DocBlock;
  newBlock?: DocBlock;
  oldNumber?: number;
  newNumber?: number;
  /** Fine-grained word spans for modified paragraphs */
  oldSpans?: WordSpan[];
  newSpans?: WordSpan[];
  /** Unified inline spans combining equal, delete, and insert */
  unifiedSpans?: WordSpan[];
  /** Structured row/cell/word/style diff for modified tables */
  tableDiff?: TableDiff;
  /** Human-readable formatting/image change notes when compareMode === 'full' */
  styleChanges?: string[];
  /** True when text is unchanged and only formatting/style changed */
  isStyleOnlyChange?: boolean;
  /** Change index (0-based) for changed rows, -1 for unchanged */
  changeIndex: number;
}

export interface DiffStats {
  totalRows: number;
  equalCount: number;
  addedCount: number;
  removedCount: number;
  modifiedCount: number;
  styleOnlyCount: number;
  imageChangeCount: number;
  totalChanges: number;
  similarityPercent: number;
  oldCharCount: number;
  newCharCount: number;
  charDiffDelta: number;
  charsAdded: number;
  charsRemoved: number;
  oldWordCount: number;
  newWordCount: number;
  wordDiffDelta: number;
  diffTimeMs: number;
}

export interface DiffOptions {
  mode: CompareMode;
  ignoreWhitespace: boolean;
  ignoreCase: boolean;
  ignoreSoftHyphen: boolean;
}

export interface DiffResult {
  rows: DiffRow[];
  changeRowIndices: number[];
  stats: DiffStats;
}

export type FilterType = 'all' | 'changes' | 'insert' | 'delete' | 'modify';
export type ViewMode = 'split' | 'unified' | 'visual';

export interface PdfExportOptions {
  scope: 'all' | 'changes';
  layout: 'split' | 'unified' | 'visual';
  includeSummary: boolean;
  includeLineNumbers: boolean;
  fileName: string;
}
