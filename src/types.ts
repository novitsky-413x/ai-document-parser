/**
 * Shared types for ai-document-parser.
 */

import type { EmlAttachment } from './parse/eml.js';
import type { ResourceLimits } from './utils/limits.js';

export type { ResourceLimits };

export type ParseOutputMode = 'text' | 'structured' | 'ast' | 'chunks';

export type DocumentFormat =
  | 'docx'
  | 'xlsx'
  | 'xls'
  | 'pdf'
  | 'md'
  | 'html'
  | 'csv'
  | 'tsv'
  | 'doc'
  | 'pptx'
  | 'odt'
  | 'ods'
  | 'odp'
  | 'rtf'
  | 'epub'
  | 'fb2'
  | 'eml'
  | 'image';

export interface ChunkOptions {
  /** Maximum UTF-16 code units per chunk (default: 1200). A surrogate pair is kept intact even at a limit of 1. */
  maxChars?: number;
  /** Requested overlap in UTF-16 code units (default: 120); may shrink to avoid splitting a surrogate pair. */
  overlap?: number;
}

export interface DocumentChunk {
  index: number;
  text: string;
  page?: number;
  slide?: number;
  sheet?: string;
  chapter?: string;
  heading?: string;
}

export interface DocumentMetadata {
  title?: string;
  author?: string;
  pageCount?: number;
  slideCount?: number;
  sheetNames?: string[];
  chapterCount?: number;
}

export type ConvertFormat =
  | 'md'
  | 'html'
  | 'csv'
  | 'rtf'
  | 'epub'
  | 'fb2'
  | 'text'
  | 'chunks'
  | 'pdf'
  | 'docx'
  | 'odt'
  | 'ods'
  | 'odp';

export type DocumentInput = string | Buffer | Uint8Array | ArrayBuffer;

export type DocumentInputType = 'auto' | 'path' | 'text';

export type PdfPageStatus =
  | 'text'
  | 'ocr'
  | 'empty'
  | 'image_only'
  | 'graphics_only'
  | 'no_text'
  | 'error';

export type OcrEnabledMode = boolean | 'auto';

export type OcrRuntimeSource = 'options' | 'env' | 'bundled' | 'path';

export interface OcrWord {
  text: string;
  x: number;
  y: number;
  width: number;
  height: number;
  page: number;
}

export interface OcrRuntime {
  bin: string;
  libDir?: string;
  tessdataDir?: string;
  popplerBin?: string;
  bundled: boolean;
  source: OcrRuntimeSource;
}

export interface OcrRecognizeRequest {
  imagePath: string;
  page: number;
  languages: string[];
  psm: number;
  oem?: number;
  timeoutMs: number;
  runtime: OcrRuntime;
  /** A custom provider may use this to stop its own active work. */
  signal?: AbortSignal;
}

export interface OcrRecognizeResult {
  words: OcrWord[];
  warnings?: DocumentWarning[];
}

export interface OcrProvider {
  /** Recognize one raster image. The default provider shells out to Tesseract. */
  recognize(request: OcrRecognizeRequest): Promise<OcrRecognizeResult>;
}

export type OcrPdfRasterizer = 'auto' | 'pdfium' | 'pdftoppm';

export interface OcrOptions {
  /**
   * `'auto'` (default): OCR raster images and PDF pages that have no usable text layer.
   * `true`: OCR every PDF page (and images).
   * `false`: skip OCR entirely.
   */
  enabled?: OcrEnabledMode;
  /** Tesseract language codes, e.g. `['rus', 'eng']`. Default `['rus', 'eng']`. */
  languages?: string[];
  /** Path to the Tesseract binary. Overrides `ADP_TESSERACT`. */
  bin?: string;
  /** Directory containing `*.traineddata`. Overrides `ADP_TESSDATA` / `TESSDATA_PREFIX`. */
  tessdataDir?: string;
  /** Path to `pdftoppm` (Poppler). Overrides `ADP_PDFTOPPM`. */
  popplerBin?: string;
  /**
   * How scanned PDF pages are rendered to images for OCR.
   * `'auto'` (default): PDFium (WebAssembly, bundled with the package), falling back
   * to `pdftoppm` if PDFium cannot load or render a page.
   * `'pdfium'`: PDFium only. `'pdftoppm'`: Poppler only (previous behavior).
   */
  pdfRasterizer?: OcrPdfRasterizer;
  /** Tesseract page segmentation mode. Default 6. */
  psm?: number;
  /** Tesseract OCR engine mode. */
  oem?: number;
  /** Rasterization DPI for scanned PDF pages. Default 300. */
  dpi?: number;
  /** Max PDF pages to OCR in one call. Default 80. */
  pageCap?: number;
  /** Timeout in milliseconds for a Tesseract recognition call. Default 120000. */
  timeoutMs?: number;
  /** Replace the default Tesseract CLI provider (e.g. tesseract.js or a cloud engine). */
  provider?: OcrProvider;
}

export interface ParseProgress {
  phase: 'extract' | 'ocr';
  /** Actual one-based source page number. */
  page: number;
  /** Finished pages within this phase, including page-level failures. */
  completed: number;
  total: number;
}

export interface ParseOptions {
  /** Stop PDF extraction or OCR. Cancellation rejects with DocumentError('ABORTED'). */
  signal?: AbortSignal;
  /** Reports completed PDF text extraction or OCR pages separately. */
  onProgress?: (event: ParseProgress) => void;
  /** Default: 'text' */
  output?: ParseOutputMode;
  /** Explicit format hint (useful for extensionless buffers or raw strings). */
  format?: DocumentFormat;
  /**
   * How to interpret a string input:
   * - `'auto'` (default): infer path vs raw text heuristically.
   * - `'path'`: always treat string as a filesystem path.
   * - `'text'`: always treat string as raw inline document text.
   */
  inputType?: DocumentInputType;
  /** Override default resource limits (e.g. maxFileBytes, maxPdfPages). */
  limits?: Partial<ResourceLimits>;
  /** Chunking options when `output === 'chunks'`. */
  chunk?: ChunkOptions;
  /**
   * `false` skips OCR. `true` is the same as `{ enabled: 'auto' }` (historical
   * default: images and PDF pages without a usable text layer). Pass an
   * object to set languages, paths, or a custom provider.
   */
  ocr?: boolean | OcrOptions;
  extractAttachments?: boolean;
  /** When true, extract embedded/inline images into `result.images` (default: false). */
  extractImages?: boolean;
  includeRawContent?: boolean;
}

export interface ConvertOptions {
  ocr?: boolean | OcrOptions;
  extractAttachments?: boolean;
  generator?: Record<string, unknown>;
  /** Sheet name to export when converting a workbook to CSV (default: first sheet). */
  sheet?: string;
}

export interface DocumentWarning {
  code: string;
  message: string;
}

export interface DocumentResult {
  /** Detected / resolved format (e.g. docx, xlsx, pdf) */
  format: string;
  /** Plain text when output is text, or stringified structured/chunks */
  text: string;
  charCount: number;
  /** Path when input was a file path */
  path?: string;
  /** Structured agent-friendly payload when output === 'structured' */
  structured?:
    | DocxStructured
    | SpreadsheetStructured
    | LegacyDocStructured
    | PptxStructured
    | PdfStructured
    | EpubStructured
    | Fb2Structured
    | EmlStructured
    | CsvStructured
    | TsvStructured
    | HtmlStructured
    | MarkdownStructured
    | ImageStructured
    | Record<string, unknown>;
  /** Simplified document shape when output === 'ast' */
  ast?: DocumentAst;
  /** Plain-text chunks when output === 'chunks' (backwards-compatible string[]). */
  chunks?: string[];
  /** Provenance-aware chunks when output === 'chunks'. */
  richChunks?: DocumentChunk[];
  /** Lightweight document metadata extracted during parsing. */
  metadata?: DocumentMetadata;
  /** Extracted embedded/inline images when `extractImages: true`. */
  images?: ExtractedImage[];
  warnings?: DocumentWarning[];
}

export interface PdfPage {
  /** One-based page number matching the source PDF. */
  page: number;
  /** Page markdown/plain text emitted from the page's structural blocks. */
  text: string;
  /** Structural blocks belonging to this page. */
  blocks: ContentBlock[];
  /** Flattened plain-text paragraphs belonging to this page. */
  paragraphs: string[];
  /** True when OCR was used to recognize this page. */
  ocrUsed?: boolean;
  /** Diagnostic classification of how this page's content was obtained. */
  status?: PdfPageStatus;
  /** Error detail when `status === 'error'`. */
  error?: string;
}

export interface PdfStructured {
  format: 'pdf';
  pageCount: number;
  pages: PdfPage[];
  paragraphs: string[];
  blocks: ContentBlock[];
}

export interface EpubStructured {
  format: 'epub';
  paragraphs: string[];
  blocks: ContentBlock[];
  title?: string;
  chapters?: string[];
}

export interface Fb2Structured {
  format: 'fb2';
  paragraphs: string[];
  blocks: ContentBlock[];
  title?: string;
  chapters?: string[];
}

export interface EmlStructured {
  format: 'eml';
  subject?: string;
  from?: string;
  to?: string;
  cc?: string;
  date?: string;
  messageId?: string;
  paragraphs: string[];
  blocks: ContentBlock[];
  attachments: EmlAttachment[];
  /** Original HTML from the message, present only with includeRawContent. Untrusted. */
  html?: string;
}

export type { EmlAttachment };

export interface CsvStructured {
  format: 'csv';
  rows: string[][];
  delimiter?: string;
}

export interface TsvStructured {
  format: 'tsv';
  rows: string[][];
  delimiter?: string;
}

export interface ExtractedTable {
  headers: string[];
  rows: string[][];
  caption?: string;
  cells?: TableCell[][];
  /** Number of leading header rows when known. */
  headerRows?: number;
  sourcePage?: number;
  sourceSheet?: string;
  toMarkdown(): string;
  toCsv(): string;
}

export interface ExtractedImage {
  id: string;
  mediaType: string;
  alt?: string;
  width?: number;
  height?: number;
  data: Uint8Array;
  base64: string;
  dataUri: string;
  byteLength: number;
  source?: string;
}

export interface HtmlStructured {
  format: 'html';
  paragraphs: string[];
  blocks: ContentBlock[];
}

export interface MarkdownStructured {
  format: 'md';
  paragraphs: string[];
  blocks: ContentBlock[];
  raw: string;
}

export interface ImageStructured {
  format: 'image';
  paragraphs: string[];
  blocks: ContentBlock[];
}

export interface DocxStructured {
  format: 'docx';
  /** Flat plain-text paragraphs for surgical edit (replace). */
  paragraphs: string[];
  /** Structural blocks for convert → md/html. */
  blocks: ContentBlock[];
}

export interface SpreadsheetStructured {
  format: 'xlsx' | 'xls' | 'ods';
  sheets: Record<string, (string | number | boolean | null)[][]>;
}

export interface LegacyDocStructured {
  format: 'doc';
  paragraphs: string[];
  source: 'ai-document-parser-doc-binary';
}

export interface PptxStructured {
  format: 'pptx';
  /** Per-slide text blocks (DrawingML a:t runs grouped by a:p). */
  slides: string[][];
  /** Flat structural blocks for convert → md/html. */
  blocks: ContentBlock[];
}

/** Inline text run with optional emphasis / link. */
export type InlineRun = {
  text: string;
  bold?: boolean;
  italic?: boolean;
  /** When set, emit as markdown/HTML link. */
  href?: string;
  strike?: boolean;
  /** Inline code span. */
  code?: boolean;
  underline?: boolean;
  /** Font size in points (layout-aware writers: DOCX/ODT). */
  sizePt?: number;
  /** Font family name (first family of a CSS font-family list). */
  font?: string;
  /** Text color as RRGGBB hex (no leading #). */
  color?: string;
  /** Extra spacing between characters, in points. */
  letterSpacingPt?: number;
  /** Superscript text. */
  superscript?: boolean;
  /** Subscript text. */
  subscript?: boolean;
  /** Footnote/endnote reference identifier (e.g. 'fn1'). */
  footnoteRef?: string;
};

export type TextAlign = 'left' | 'center' | 'right' | 'justify';

/**
 * Paragraph-level layout (points). Produced by `format: 'html'` writes from
 * inline `style` / simple `<style>` rules; honoured by DOCX and ODT writers.
 * Line breaks inside a paragraph are `\n` in run text (same as DOCX `w:br` on read).
 */
export type BlockLayout = {
  align?: TextAlign;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  /** Line height as a multiple of the font size (1.5 = 150%). */
  lineHeight?: number;
  indentLeftPt?: number;
  indentRightPt?: number;
  firstLineIndentPt?: number;
  pageBreakBefore?: boolean;
};

/** Document defaults for layout-aware flow writers (DOCX/ODT). */
export type DocumentLayout = {
  font?: string;
  sizePt?: number;
  color?: string;
  lineHeight?: number;
  page?: {
    widthPt?: number;
    heightPt?: number;
    marginTopPt?: number;
    marginRightPt?: number;
    marginBottomPt?: number;
    marginLeftPt?: number;
  };
};

/** Rich table cell preserving spans, header status, alignment, and inline runs. */
export interface TableCell {
  text: string;
  runs?: InlineRun[];
  colspan?: number;
  rowspan?: number;
  isHeader?: boolean;
  align?: TextAlign;
}

/** Shared structural model for convert → md/html/docx. */
export type ContentBlock =
  | {
      type: 'heading';
      level: 1 | 2 | 3 | 4 | 5 | 6;
      runs: InlineRun[];
      layout?: BlockLayout;
    }
  | { type: 'paragraph'; runs: InlineRun[]; layout?: BlockLayout }
  | {
      type: 'list_item';
      level: number;
      ordered?: boolean;
      runs: InlineRun[];
      /** Starting number of the ordered list this item opens (e.g. `<ol start="4">`). */
      start?: number;
    }
  | {
      type: 'table';
      /** Backwards-compatible flat text grid. */
      rows: string[][];
      /** Rich cell matrix preserving colspan/rowspan, headers, alignment, and inline runs. */
      cells?: TableCell[][];
      /** Number of leading header rows (from <thead> or w:tblHeader). */
      headerRows?: number;
      /** Table caption (`<caption>`). */
      caption?: string;
    }
  | { type: 'thematic_break' }
  | { type: 'page_break' }
  | { type: 'code'; text: string; language?: string }
  | { type: 'blockquote'; blocks: ContentBlock[] }
  | {
      type: 'image';
      src: string;
      alt?: string;
      mediaType?: string;
      width?: number;
      height?: number;
    }
  | { type: 'footnote_def'; id: string; blocks: ContentBlock[] };

export type ConversionLossCode =
  | 'MERGED_TABLE_CELLS_FLATTENED'
  | 'TABLE_FORMATTING_DROPPED'
  | 'TABLES_FLATTENED'
  | 'EMBEDDED_IMAGES_DROPPED'
  | 'FOOTNOTES_DEGRADED'
  | 'NESTED_LIST_FLATTENED'
  | 'HYPERLINKS_DROPPED'
  | 'INLINE_FORMATTING_DROPPED'
  | 'PAGE_BREAKS_DROPPED'
  | 'LIST_START_NUMBER_DROPPED'
  | 'TABLE_CAPTION_DROPPED';

export type ConversionFidelity = 'lossless' | 'lossy';

export interface ConversionLoss {
  code: ConversionLossCode;
  feature: string;
  count: number;
  message: string;
  targetFormat?: ConvertFormat;
}

export interface ConvertResult {
  value: string | Uint8Array | unknown;
  messages: DocumentWarning[];
  format: ConvertFormat;
  /** Structured report of source features lost or degraded during conversion. */
  losses?: ConversionLoss[];
  /**
   * `'lossless'` means no tracked structural losses were detected during conversion
   * (see {@link ConversionLossCode}); `'lossy'` means at least one entry is in `losses`.
   */
  fidelity?: ConversionFidelity;
}

export type EditDocxOp =
  | {
      type: 'docx';
      op: 'replace';
      oldString: string;
      newString: string;
      replaceAll?: boolean;
    }
  | {
      type: 'docx';
      op: 'append';
      paragraphs: string[];
    };

export type EditSpreadsheetOp = {
  type: 'spreadsheet';
  op: 'patchCells';
  updates: Array<{
    sheet?: string;
    cell: string;
    value: string | number | boolean | null;
  }>;
};

export type EditPptxOp = {
  type: 'pptx';
  op: 'replace';
  oldString: string;
  newString: string;
  replaceAll?: boolean;
  /** One-based slide number. Omit to search all slides. */
  slide?: number;
  /** Also search notes slide parts. Default: false. */
  includeNotes?: boolean;
};

export type EditOdtOp = {
  type: 'odt';
  op: 'replace';
  oldString: string;
  newString: string;
  replaceAll?: boolean;
};

export type EditEpubOp = {
  type: 'epub';
  op: 'replace';
  oldString: string;
  newString: string;
  replaceAll?: boolean;
  /** One-based spine index or resolved XHTML part path. */
  chapter?: number | string;
};

export type EditFb2Op = {
  type: 'fb2';
  op: 'replace';
  oldString: string;
  newString: string;
  replaceAll?: boolean;
  /** One-based top-level section index (the same order as structured `chapters`). */
  section?: number;
};

export type EditRtfOp = {
  type: 'rtf';
  op: 'replace';
  oldString: string;
  newString: string;
  replaceAll?: boolean;
};

export type EditFlowOp =
  | {
      type: 'flow';
      op: 'rewrite';
      format: WriteMarkupFormat;
      content: string;
    }
  | {
      type: 'flow';
      op: 'rewrite';
      blocks: ContentBlock[];
    }
  | {
      type: 'flow';
      op: 'replace';
      oldString: string;
      newString: string;
      replaceAll?: boolean;
    };

export type EditDocumentOp =
  | EditDocxOp
  | EditSpreadsheetOp
  | EditPptxOp
  | EditOdtOp
  | EditEpubOp
  | EditFb2Op
  | EditRtfOp
  | EditFlowOp;

export interface EditResult {
  path: string;
  message: string;
  changes: number;
  /** Whether the original package was patched or fully regenerated. */
  mode?: 'surgical' | 'rewrite';
}

/** How `writeDocument` interpreted the payload (for agents / hosts). */
export type WriteMode = 'plain' | 'blocks' | 'markdown' | 'html';

/** Markup formats accepted on rich write (`format` + `content`). */
export type WriteMarkupFormat = 'markdown' | 'html';

/** Visual theme presets for PPTX write. */
export type PptxThemeId = 'office' | 'ocean' | 'slate';

/**
 * Create-from-scratch input.
 *
 * For flow formats (docx / odt / rtf / epub / fb2), exactly one of:
 * - `content` only → **plain** paragraphs (one line / array entry = one paragraph; MD markers are literal)
 * - `blocks` → structured {@link ContentBlock}s
 * - `format: 'markdown' | 'html'` + `content` → parse markup then emit rich OOXML / ODF / RTF / EPUB / PPTX
 */
export type WriteDocumentInput =
  | { type: 'docx'; content: string | string[] }
  | { type: 'docx'; blocks: ContentBlock[]; layout?: DocumentLayout }
  | { type: 'docx'; format: WriteMarkupFormat; content: string }
  | {
      type: 'xlsx' | 'xls';
      sheets: Record<string, (string | number | boolean | null)[][]>;
    }
  | {
      type: 'pdf';
      content: string;
      title?: string;
    }
  | { type: 'odt'; content: string | string[] }
  | { type: 'odt'; blocks: ContentBlock[]; layout?: DocumentLayout }
  | { type: 'odt'; format: WriteMarkupFormat; content: string }
  | { type: 'rtf'; content: string | string[] }
  | { type: 'rtf'; blocks: ContentBlock[] }
  | { type: 'rtf'; format: WriteMarkupFormat; content: string }
  | { type: 'epub'; content: string | string[]; title?: string }
  | { type: 'epub'; blocks: ContentBlock[]; title?: string }
  | {
      type: 'epub';
      format: WriteMarkupFormat;
      content: string;
      title?: string;
    }
  | { type: 'fb2'; content: string | string[]; title?: string }
  | { type: 'fb2'; blocks: ContentBlock[]; title?: string }
  | {
      type: 'fb2';
      format: WriteMarkupFormat;
      content: string;
      title?: string;
    }
  | { type: 'pptx'; content: string | string[]; theme?: PptxThemeId }
  | { type: 'pptx'; blocks: ContentBlock[]; theme?: PptxThemeId }
  | { type: 'pptx'; format: WriteMarkupFormat; content: string; theme?: PptxThemeId };

export interface WriteResult {
  path: string;
  message: string;
  /** What was actually emitted (for agents / hosts). */
  summary?: {
    mode: WriteMode;
    blockCounts?: Partial<Record<ContentBlock['type'], number>>;
    paragraphCount?: number;
  };
  warnings?: DocumentWarning[];
}

export type DocumentAst =
  | { type: 'flow'; format: string; blocks: unknown[] }
  | { type: 'workbook'; format: string; sheets: unknown[] }
  | { type: 'presentation'; format: string; slides: unknown[] };

export type DocumentErrorCode =
  | 'ABORTED'
  | 'UNSUPPORTED_FORMAT'
  | 'PARSE_FAILED'
  | 'CONVERT_FAILED'
  | 'EDIT_TARGET_NOT_FOUND'
  | 'MULTIPLE_MATCHES'
  | 'WRITE_FAILED'
  | 'LICENSE_PEER_MISSING'
  | 'LEGACY_DOC_LOW_FIDELITY'
  | 'INVALID_ARGUMENT'
  | 'FILE_NOT_FOUND'
  | 'IO_ERROR';
