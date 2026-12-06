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
}

export interface DocRun {
  text: string;
  style?: BlockStyle;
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
