/**
 * ai-document-parser — parse, convert, edit, and write office documents.
 *
 * Import from this package root (or subpaths).
 */

export { parseDocument, convertDocToDocx, detectFormat } from './parse/index.js';
export { chunkDocument } from './convert/emit.js';
export { streamPdf, type PdfStreamOptions, type PdfStreamEvent } from './parse/pdf.js';
export { DEFAULT_LIMITS } from './utils/limits.js';
export {
  resolveOcrRuntime,
  normalizeOcrOptions,
  tesseractOcrProvider,
  createTesseractOcrProvider,
  PDF_OCR_PAGE_CAP,
  DEFAULT_OCR_LANGUAGES,
} from './parse/pdf-ocr.js';
export { convertDocument } from './convert/index.js';
export {
  editDocument,
  editDocx,
  appendDocxParagraphs,
  readDocxStructured,
  updateSpreadsheetCells,
  readSpreadsheetStructured,
  editPptxText,
  editOdtText,
  editEpubText,
  editFb2Text,
  editRtfText,
  editFlowDocument,
} from './edit/index.js';
export {
  writeDocument,
  writeDocx,
  writePdf,
  writeSpreadsheet,
  writeDocxFromBlocks,
  writeOdtFromBlocks,
  writePptxFromBlocks,
} from './write/index.js';
export { extractTables } from './parse/tables.js';
export { detectDelimiter } from './parse/text-formats.js';
export { DocumentError } from './utils/errors.js';
export { getCapabilities } from './adapters/registry.js';

export type {
  DocumentFormat,
  DocumentInputType,
  PdfPageStatus,
  ParseOptions,
  EmlAttachment,
  EmlStructured,
  ParseProgress,
  ParseOutputMode,
  ChunkOptions,
  DocumentChunk,
  DocumentMetadata,
  ResourceLimits,
  ConvertFormat,
  ConvertOptions,
  OcrOptions,
  OcrEnabledMode,
  OcrRuntime,
  OcrRuntimeSource,
  OcrProvider,
  OcrPdfRasterizer,
  OcrRecognizeRequest,
  OcrRecognizeResult,
  OcrWord,
  ConvertResult,
  ConversionLoss,
  ConversionLossCode,
  ConversionFidelity,
  TableCell,
  DocumentInput,
  DocumentResult,
  DocumentWarning,
  DocxStructured,
  SpreadsheetStructured,
  LegacyDocStructured,
  PptxStructured,
  PdfPage,
  PdfStructured,
  EpubStructured,
  Fb2Structured,
  CsvStructured,
  TsvStructured,
  ExtractedTable,
  ExtractedImage,
  HtmlStructured,
  MarkdownStructured,
  ImageStructured,
  ContentBlock,
  InlineRun,
  BlockLayout,
  DocumentLayout,
  TextAlign,
  EditDocumentOp,
  EditDocxOp,
  EditSpreadsheetOp,
  EditPptxOp,
  EditOdtOp,
  EditEpubOp,
  EditRtfOp,
  EditFlowOp,
  EditResult,
  WriteDocumentInput,
  WriteMode,
  WriteMarkupFormat,
  PptxThemeId,
  WriteResult,
  DocumentErrorCode,
  DocumentAst,
} from './types.js';
export type {
  AdapterCapabilities,
  ConvertTarget,
  WriteCapabilityMode,
  EditCapabilityMode,
  EditCapabilityOperation,
} from './ir/types.js';
