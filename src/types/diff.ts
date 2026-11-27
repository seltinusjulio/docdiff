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
  color?: string;
  fontSizePt?: number;
  align?: 'left' | 'center' | 'right' | 'justify';
  fontFamily?: string;
}

export interface DocImage {
  fileName: string;
  mimeType: string;
  byteLength: number;
  hash: string;
  altText?: string;
  dataUrl?: string;
}

export interface DocBlock {
  id: number;
  kind: BlockKind;
  text: string;
  /** Structured table cells when kind === 'table' */
  tableRows?: string[][];
  /** Extracted OOXML paragraph/run formatting summary */
  style?: BlockStyle;
  /** Extracted embedded image metadata and optional inline preview */
  image?: DocImage;
}

export interface DocMetadata {
  title?: string;
  creator?: string;
  lastModifiedBy?: string;
  modified?: string;
}

export interface ParsedDocument {
  fileName: string;
  fileSize: number;
  blocks: DocBlock[];
  wordCount: number;
  tableCount: number;
  imageCount: number;
  parseTimeMs: number;
  metadata: DocMetadata;
}

export type WordSpanType = 'equal' | 'insert' | 'delete';

export interface WordSpan {
  type: WordSpanType;
  text: string;
}

export type DiffRowType = 'equal' | 'insert' | 'delete' | 'modify';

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
export type ViewMode = 'split' | 'unified';

export interface PdfExportOptions {
  scope: 'all' | 'changes';
  layout: 'split' | 'unified';
  includeSummary: boolean;
  includeLineNumbers: boolean;
  fileName: string;
}
