export { parseDocument, convertDocToDocx } from './router.js';
export { streamPdf, type PdfStreamOptions, type PdfStreamEvent } from './pdf.js';
export { detectFormat, type DetectedFormat } from './detect.js';
export {
  readLegacyDoc,
  readLegacyDocBuffer,
} from './legacy-doc.js';
export {
  readPptxStructured,
  readPptxStructuredFromBuffer,
} from './pptx.js';
export {
  resolveOcrRuntime,
  normalizeOcrOptions,
  tesseractOcrProvider,
  createTesseractOcrProvider,
  PDF_OCR_PAGE_CAP,
  DEFAULT_OCR_LANGUAGES,
} from './pdf-ocr.js';


export { extractTables } from './tables.js';
export { detectDelimiter, parseCsv, parseTsv } from './text-formats.js';
