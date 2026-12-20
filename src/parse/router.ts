import { readFile } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import path from 'node:path';
import { DocumentError, wrapError } from '../utils/errors.js';
import { checkParseAbort } from './parse-control.js';
import { extOf, isPathLike } from '../utils/paths.js';
import { stripBom } from '../utils/text.js';
import {
  assertMaxBytes,
  DEFAULT_LIMITS,
  type ResourceLimits,
} from '../utils/limits.js';
import { readFileLimited } from '../utils/zip.js';
import type {
  ChunkOptions,
  ContentBlock,
  DocumentInput,
  DocumentMetadata,
  DocumentResult,
  DocumentWarning,
  ExtractedImage,
  ParseOptions,
  PdfPage,
} from '../types.js';
import { readLegacyDoc, readLegacyDocBuffer } from './legacy-doc.js';
import {
  readDocxStructured,
  readDocxStructuredFromBuffer,
} from '../edit/docx-ooxml.js';
import {
  readSpreadsheetStructuredAsync,
  readSpreadsheetStructuredFromBuffer,
  spreadsheetToText,
} from '../edit/spreadsheet.js';
import {
  assertSupportedParse,
  detectFormatFromBuffer,
  detectFormatFromText,
  formatFromExt,
  isZipBuffer,
  refineZipFormat,
  type DetectedFormat,
} from './detect.js';
import { extractImageText } from './image.js';
import { extractPdfText } from './pdf.js';
import {
  pptxToParagraphs,
  pptxToText,
  readPptxStructured,
  readPptxStructuredFromBuffer,
} from './pptx.js';
import {
  parseCsv,
  parseTsv,
  parseHtml,
  parseMarkdown,
  readTextFile,
} from './text-formats.js';
import {
  extractDocxImages,
  extractHtmlImages,
  extractEmlImages,
} from './images.js';
import { htmlToStructured, markdownToBlocks } from './html-blocks.js';
import { flattenBlocksToParagraphs } from '../convert/blocks.js';
import { buildDocumentChunks, chunkText } from '../convert/emit.js';
import { parseOdfBuffer } from './odf.js';
import { parseRtf } from './rtf.js';
import { parseEpub } from './epub.js';
import { parseFb2 } from './fb2.js';
import { parseEml } from './eml.js';
import { buildParsedCanonical } from '../ir/projections.js';
import { contentBlocksToFlow } from '../ir/projections.js';

function resolveLimits(partial?: Partial<ResourceLimits>): ResourceLimits {
  if (!partial) return DEFAULT_LIMITS;
  return {
    maxFileBytes: partial.maxFileBytes ?? DEFAULT_LIMITS.maxFileBytes,
    maxZipEntries: partial.maxZipEntries ?? DEFAULT_LIMITS.maxZipEntries,
    maxZipExpandedBytes: partial.maxZipExpandedBytes ?? DEFAULT_LIMITS.maxZipExpandedBytes,
    maxPdfPages: partial.maxPdfPages ?? DEFAULT_LIMITS.maxPdfPages,
    maxSpreadsheetCells: partial.maxSpreadsheetCells ?? DEFAULT_LIMITS.maxSpreadsheetCells,
  };
}

function toBuffer(input: DocumentInput, limits: ResourceLimits): Buffer | null {
  if (typeof input === 'string') return null;
  let buf: Buffer | null = null;
  if (Buffer.isBuffer(input)) buf = input;
  else if (input instanceof ArrayBuffer) buf = Buffer.from(input);
  else if (input instanceof Uint8Array) {
    buf = Buffer.from(input.buffer, input.byteOffset, input.byteLength);
  }
  if (buf) assertMaxBytes(buf.length, limits.maxFileBytes);
  return buf;
}

async function resolveInput(
  input: DocumentInput,
  options: ParseOptions,
  limits: ResourceLimits
): Promise<{ format: DetectedFormat; buf: Buffer | null; filePath: string | undefined }> {
  let buf = toBuffer(input, limits);
  const inputType = options.inputType ?? 'auto';
  let filePath: string | undefined;
  if (typeof input === 'string') {
    if (inputType === 'path') {
      filePath = input;
    } else if (inputType === 'text') {
      filePath = undefined;
    } else {
      filePath = isPathLike(input) ? input : undefined;
    }
  }

  if (filePath && !buf) {
    buf = await readFileLimited(filePath, limits);
  } else if (typeof input === 'string' && !filePath) {
    assertMaxBytes(Buffer.byteLength(input, 'utf8'), limits.maxFileBytes);
  }

  const format: DetectedFormat = options.format
    ? options.format
    : await resolveFormat(input, buf, filePath, limits, inputType);
  return { format, buf, filePath };
}

const BINARY_FORMATS = new Set(['docx', 'xlsx', 'xls', 'pptx', 'pdf', 'doc', 'odt', 'ods', 'odp', 'epub', 'image']);

async function resolveFormat(
  input: DocumentInput,
  buf: Buffer | null,
  filePath: string | undefined,
  limits: ResourceLimits,
  inputType: 'auto' | 'path' | 'text' = 'auto'
): Promise<DetectedFormat> {
  const fromExt = formatFromExt(filePath);

  if (buf) {
    const guessed = detectFormatFromBuffer(buf);
    if (guessed === 'docx' && isZipBuffer(buf)) {
      const refined = await refineZipFormat(buf, limits);
      if (fromExt && fromExt !== 'unknown' && BINARY_FORMATS.has(fromExt) && fromExt !== refined) {
        return refined;
      }
      return refined;
    }
    if (guessed && BINARY_FORMATS.has(guessed)) {
      if (fromExt === 'xls' && guessed === 'doc') return 'xls';
      if (fromExt === 'doc' && guessed === 'doc') return 'doc';
      if (fromExt && fromExt !== 'unknown' && fromExt !== guessed) return guessed;
      return guessed;
    }
  }

  if (fromExt && fromExt !== 'unknown') return fromExt;

  if (buf) {
    const guessed = detectFormatFromBuffer(buf);
    if (guessed) return guessed;
  }

  if (typeof input === 'string' && (inputType === 'text' || !filePath)) {
    return detectFormatFromText(input);
  }

  throw new DocumentError(
    'UNSUPPORTED_FORMAT',
    'Could not detect document format. Pass a path with a known extension or binary buffer.'
  );
}

/**
 * Parse a document into text, structured JSON (agent edit path), AST, or chunks.
 */
export async function parseDocument(
  input: DocumentInput,
  options: ParseOptions = {}
): Promise<DocumentResult> {
  const output = options.output ?? 'text';
  const limits = resolveLimits(options.limits);
  const chunkOptions = options.chunk;

  try {
    checkParseAbort(options.signal);
    const { format, buf, filePath } = await resolveInput(input, options, limits);
    checkParseAbort(options.signal);
    assertSupportedParse(format);

    // Legacy .doc
    if (format === 'doc') {
      const legacy = filePath
        ? await readLegacyDoc(filePath, limits)
        : await readLegacyDocBuffer(buf!);
      if (output === 'structured') {
        const structured = {
          format: 'doc' as const,
          paragraphs: legacy.paragraphs,
          source: legacy.source,
        };
        const text = JSON.stringify(structured, null, 2);
        return {
          format: 'doc',
          text,
          charCount: text.length,
          path: filePath,
          structured,
          warnings: [
            {
              code: 'LEGACY_DOC_LOW_FIDELITY',
              message:
                'Legacy .doc extraction is heuristic; formatting is not preserved.',
            },
          ],
        };
      }
      return finish(format, legacy.text, filePath, output, {
        paragraphs: legacy.paragraphs,
      }, undefined, undefined, chunkOptions);
    }

    // DOCX
    if (format === 'docx') {
      try {
        const structured = filePath
          ? await readDocxStructured(filePath, limits)
          : await readDocxStructuredFromBuffer(buf!, limits);
        const images = options.extractImages
          ? await extractDocxImages(buf ?? await readFileLimited(filePath!, limits), limits)
          : undefined;
        const text = structured.paragraphs.join('\n');
        if (output === 'structured') {
          const payload = JSON.stringify(structured, null, 2);
          return {
            format: 'docx',
            text: payload,
            charCount: payload.length,
            path: filePath,
            structured,
            ...(images ? { images } : {}),
          };
        }
        return finish('docx', text, filePath, output, {
          paragraphs: structured.paragraphs,
          blocks: structured.blocks,
        }, undefined, undefined, chunkOptions, images);
      } catch (err) {
        // ZIP might be xlsx/pptx without a reliable extension
        if (buf && isZipBuffer(buf)) {
          try {
            const refined = await refineZipFormat(buf, limits);
            if (refined === 'pptx') {
              const structured = await readPptxStructuredFromBuffer(buf, limits);
              return pptxResult(structured, filePath, output, chunkOptions);
            }
            if (refined === 'xlsx') {
              const structured = readSpreadsheetStructuredFromBuffer(buf, 'xlsx', limits);
              return spreadsheetResult(structured, filePath, output, chunkOptions);
            }
          } catch (fallbackErr) {
            if (fallbackErr instanceof DocumentError) throw fallbackErr;
            /* fall through */
          }
          try {
            const structured = readSpreadsheetStructuredFromBuffer(buf, 'xlsx', limits);
            return spreadsheetResult(structured, filePath, output, chunkOptions);
          } catch (fallbackErr) {
            if (fallbackErr instanceof DocumentError) throw fallbackErr;
            /* fall through */
          }
        }
        throw err;
      }
    }

    // PPTX
    if (format === 'pptx') {
      const structured = filePath
        ? await readPptxStructured(filePath, limits)
        : await readPptxStructuredFromBuffer(buf!, limits);
      return pptxResult(structured, filePath, output, chunkOptions);
    }

    // Spreadsheets
    if (format === 'xlsx' || format === 'xls') {
      const structured = filePath
        ? await readSpreadsheetStructuredAsync(filePath, limits)
        : readSpreadsheetStructuredFromBuffer(buf!, format, limits);
      return spreadsheetResult(structured, filePath, output, chunkOptions);
    }

    // PDF
    if (format === 'pdf') {
      const extracted = await extractPdfText(filePath ?? buf!, options.ocr, limits, options);
      return finish(
        'pdf',
        extracted.text,
        filePath,
        output,
        {
          pageCount: extracted.pageCount,
          pages: extracted.pages,
          paragraphs: extracted.paragraphs,
          blocks: extracted.blocks,
        },
        extracted.warnings,
        extracted.metadata,
        chunkOptions
      );
    }

    if (format === 'image') {
      const extracted = await extractImageText(filePath ?? buf!, options.ocr, options);
      return finish(
        'image',
        extracted.text,
        filePath,
        output,
        { paragraphs: extracted.paragraphs, blocks: extracted.blocks },
        extracted.warnings,
        undefined,
        chunkOptions
      );
    }

    // MD / HTML / CSV / TSV
    if (format === 'md' || format === 'html' || format === 'csv' || format === 'tsv') {
      const raw = stripBom(
        filePath != null
          ? await readTextFile(filePath)
          : buf
            ? buf.toString('utf8')
            : typeof input === 'string'
              ? input
              : ''
      );
      if (format === 'md') {
        const parsed = parseMarkdown(raw);
        const blocks = markdownToBlocks(parsed.text);
        const flatParas = flattenBlocksToParagraphs(blocks);
        const paragraphs = flatParas.length > 0 ? flatParas : parsed.paragraphs;
        if (output === 'structured') {
          const structured = {
            format: 'md' as const,
            paragraphs,
            blocks,
            raw: parsed.text,
          };
          const payload = JSON.stringify(structured, null, 2);
          return {
            format: 'md',
            text: payload,
            charCount: payload.length,
            path: filePath,
            structured,
          };
        }
        return finish('md', parsed.text, filePath, output, {
          paragraphs,
          blocks,
          raw: parsed.text,
        }, undefined, undefined, chunkOptions);
      }
      if (format === 'html') {
        const rich = htmlToStructured(raw);
        const plain = parseHtml(raw);
        const images = options.extractImages ? extractHtmlImages(raw, limits) : undefined;
        if (output === 'structured') {
          const structured = {
            format: 'html' as const,
            paragraphs: rich.paragraphs.length ? rich.paragraphs : plain.paragraphs,
            blocks: rich.blocks,
          };
          const payload = JSON.stringify(structured, null, 2);
          return {
            format: 'html',
            text: payload,
            charCount: payload.length,
            path: filePath,
            structured,
            ...(images ? { images } : {}),
          };
        }
        return finish('html', plain.text, filePath, output, {
          paragraphs: rich.paragraphs.length ? rich.paragraphs : plain.paragraphs,
          blocks: rich.blocks,
        }, undefined, undefined, chunkOptions, images);
      }
      if (format === 'tsv') {
        const parsed = parseTsv(raw, { maxCells: limits.maxSpreadsheetCells });
        if (output === 'structured') {
          const structured = { format: 'tsv' as const, rows: parsed.rows, delimiter: parsed.delimiter };
          const payload = JSON.stringify(structured, null, 2);
          return {
            format: 'tsv',
            text: payload,
            charCount: payload.length,
            path: filePath,
            structured,
          };
        }
        return finish('tsv', parsed.text, filePath, output, { rows: parsed.rows, delimiter: parsed.delimiter }, undefined, undefined, chunkOptions);
      }
      const parsed = parseCsv(raw, { maxCells: limits.maxSpreadsheetCells });
      if (output === 'structured') {
        const structured = { format: 'csv' as const, rows: parsed.rows, delimiter: parsed.delimiter };
        const payload = JSON.stringify(structured, null, 2);
        return {
          format: 'csv',
          text: payload,
          charCount: payload.length,
          path: filePath,
          structured,
        };
      }
      return finish('csv', parsed.text, filePath, output, { rows: parsed.rows, delimiter: parsed.delimiter }, undefined, undefined, chunkOptions);
    }

    if (format === 'eml') {
      const wantAttData = Boolean(output === 'structured' && options.extractAttachments);
      const wantImages = Boolean(options.extractImages);
      const parsed = parseEml(buf ?? Buffer.from(input as string, 'utf8'), wantAttData || wantImages);
      const images = wantImages ? extractEmlImages(parsed.attachments, limits) : undefined;
      const attachments = wantAttData
        ? parsed.attachments
        : parsed.attachments.map(({ contentBase64: _drop, ...meta }) => meta);
      const { text, html, attachments: _origAtt, ...headersOnly } = parsed;
      const rich = !text?.trim() && html !== undefined ? htmlToStructured(html) : undefined;
      const body = rich?.text ?? (text ?? '').replace(/\r\n/g, '\n').trim();
      const paragraphs = rich?.paragraphs ?? body.split(/\n\s*\n/).map((part) => part.trim()).filter(Boolean);
      const blocks: ContentBlock[] = rich?.blocks ?? paragraphs.map((part) => ({
        type: 'paragraph',
        runs: [{ text: part }],
      }));
      return finish('eml', body, filePath, output, {
        ...headersOnly,
        attachments,
        paragraphs,
        blocks,
        ...(options.includeRawContent && html !== undefined ? { html } : {}),
      }, undefined, { title: parsed.subject, author: parsed.from }, chunkOptions, images);
    }

    // OpenDocument / RTF / EPUB
    if (format === 'odt' || format === 'ods' || format === 'odp') {
      const parsedCanon = await parseOdfBuffer(buf!, format, limits);
      return canonicalResult(parsedCanon, filePath, output, chunkOptions);
    }

    if (format === 'rtf') {
      const raw = stripBom(
        filePath != null
          ? await readTextFile(filePath)
          : buf
            ? buf.toString('utf8')
            : typeof input === 'string'
              ? input
              : ''
      );
      const parsedCanon = parseRtf(raw);
      return canonicalResult(parsedCanon, filePath, output, chunkOptions);
    }

    if (format === 'epub') {
      const parsedCanon = await parseEpub(buf!, limits);
      return canonicalResult(parsedCanon, filePath, output, chunkOptions);
    }

    if (format === 'fb2') {
      const raw = stripBom(
        filePath != null
          ? await readTextFile(filePath)
          : buf
            ? buf.toString('utf8')
            : typeof input === 'string'
              ? input
              : ''
      );
      const parsedCanon = parseFb2(raw);
      return canonicalResult(parsedCanon, filePath, output, chunkOptions);
    }

    throw new DocumentError('UNSUPPORTED_FORMAT', `Unsupported format: ${format}`);
  } catch (err) {
    if (err instanceof DocumentError) throw err;
    throw wrapError('PARSE_FAILED', 'Failed to parse document', err);
  }
}

function canonicalMetadata(
  canonical: ReturnType<typeof buildParsedCanonical>['canonical']
): DocumentMetadata | undefined {
  const meta: DocumentMetadata = {};
  if (canonical.kind === 'flow') {
    if (canonical.title) meta.title = canonical.title;
    if (canonical.chapters?.length) meta.chapterCount = canonical.chapters.length;
  } else if (canonical.kind === 'workbook') {
    meta.sheetNames = canonical.sheets.map((s) => s.name);
  } else if (canonical.kind === 'presentation') {
    meta.slideCount = canonical.slides.length;
  }
  return Object.keys(meta).length > 0 ? meta : undefined;
}

function canonicalResult(
  parsed: ReturnType<typeof buildParsedCanonical>,
  filePath: string | undefined,
  output: string,
  chunkOptions?: ChunkOptions
): DocumentResult {
  const format = parsed.canonical.format;
  const metadata = canonicalMetadata(parsed.canonical);
  if (output === 'structured') {
    const payload = JSON.stringify(parsed.structured, null, 2);
    return {
      format,
      text: payload,
      charCount: payload.length,
      path: filePath,
      structured: parsed.structured,
      ...(metadata ? { metadata } : {}),
      warnings: parsed.warnings,
    };
  }
  if (output === 'ast') {
    const ast: import('../types.js').DocumentAst =
      parsed.canonical.kind === 'flow'
        ? { type: 'flow', format, blocks: parsed.canonical.blocks }
        : parsed.canonical.kind === 'workbook'
          ? { type: 'workbook', format, sheets: parsed.canonical.sheets }
          : { type: 'presentation', format, slides: parsed.canonical.slides };
    return {
      format,
      text: '',
      charCount: 0,
      path: filePath,
      ast,
      ...(metadata ? { metadata } : {}),
      warnings: parsed.warnings,
    };
  }
  if (output === 'chunks') {
    const s = parsed.structured as Record<string, unknown>;
    const richChunks = buildDocumentChunks(
      {
        text: parsed.plainText,
        blocks: Array.isArray(s.blocks) ? (s.blocks as ContentBlock[]) : undefined,
        paragraphs: Array.isArray(s.paragraphs) ? (s.paragraphs as string[]) : undefined,
        slides: Array.isArray(s.slides) ? (s.slides as string[][]) : undefined,
        sheets:
          s.sheets && typeof s.sheets === 'object' && !Array.isArray(s.sheets)
            ? (s.sheets as Record<string, (string | number | boolean | null)[][]>)
            : undefined,
        chapters: Array.isArray(s.chapters) ? (s.chapters as string[]) : undefined,
      },
      chunkOptions
    );
    // Legacy flat-text chunking, identical to the pre-provenance behavior.
    const chunks = chunkText(parsed.plainText, undefined, chunkOptions?.maxChars, chunkOptions?.overlap);
    const payload = JSON.stringify(chunks, null, 2);
    return {
      format,
      text: payload,
      charCount: payload.length,
      path: filePath,
      chunks,
      richChunks,
      ...(metadata ? { metadata } : {}),
      warnings: parsed.warnings,
    };
  }
  return {
    format,
    text: parsed.plainText,
    charCount: parsed.plainText.length,
    path: filePath,
    ...(metadata ? { metadata } : {}),
    warnings: parsed.warnings,
  };
}

function pptxResult(
  structured: Awaited<ReturnType<typeof readPptxStructured>>,
  filePath: string | undefined,
  output: string,
  chunkOptions?: ChunkOptions
): DocumentResult {
  const metadata: DocumentMetadata = { slideCount: structured.slides.length };
  if (output === 'structured') {
    const payload = JSON.stringify(structured, null, 2);
    return {
      format: 'pptx',
      text: payload,
      charCount: payload.length,
      path: filePath,
      structured,
      metadata,
    };
  }
  const text = pptxToText(structured);
  return finish(
    'pptx',
    text,
    filePath,
    output,
    {
      slides: structured.slides,
      paragraphs: pptxToParagraphs(structured),
      blocks: structured.blocks,
    },
    undefined,
    metadata,
    chunkOptions
  );
}

function spreadsheetResult(
  structured: Awaited<ReturnType<typeof readSpreadsheetStructuredAsync>>,
  filePath: string | undefined,
  output: string,
  chunkOptions?: ChunkOptions
): DocumentResult {
  const metadata: DocumentMetadata = { sheetNames: Object.keys(structured.sheets) };
  if (output === 'structured') {
    const payload = JSON.stringify(structured, null, 2);
    return {
      format: structured.format,
      text: payload,
      charCount: payload.length,
      path: filePath,
      structured,
      metadata,
    };
  }
  const text = spreadsheetToText(structured);
  return finish(
    structured.format,
    text,
    filePath,
    output,
    {
      sheets: structured.sheets,
    },
    undefined,
    metadata,
    chunkOptions
  );
}

function buildAstFromShape(
  format: string,
  shape: Record<string, unknown>
): import('../types.js').DocumentAst {
  if ((format === 'xlsx' || format === 'xls') && shape.sheets && typeof shape.sheets === 'object') {
    const sheets = Object.entries(
      shape.sheets as Record<string, (string | number | boolean | null)[][]>
    ).map(([name, rows]) => ({ name, rows }));
    return { type: 'workbook', format, sheets };
  }
  if (format === 'pptx' && Array.isArray(shape.slides)) {
    const slides = (shape.slides as string[][]).map((texts, index) => ({
      index,
      body: texts.map((t) => ({ type: 'paragraph', runs: [{ text: t }] })),
    }));
    return { type: 'presentation', format, slides };
  }
  if (format === 'csv' && Array.isArray(shape.rows)) {
    const rows = shape.rows as string[][];
    return {
      type: 'flow',
      format,
      blocks: rows.length
        ? [{ type: 'table', rows: rows.map((r) => r.map((c) => ({ text: c }))) }]
        : [],
    };
  }
  if (format === 'doc' && Array.isArray(shape.paragraphs)) {
    const paragraphs = shape.paragraphs as string[];
    return {
      type: 'flow',
      format,
      blocks: paragraphs.map((t) => ({ type: 'paragraph', runs: [{ text: t }] })),
    };
  }
  return {
    type: 'flow',
    format,
    blocks: contentBlocksToFlow((shape.blocks as ContentBlock[] | undefined) ?? []),
  };
}

function finish(
  format: string,
  text: string,
  filePath: string | undefined,
  output: string,
  shape: Record<string, unknown>,
  warnings?: DocumentWarning[],
  metadata?: DocumentMetadata,
  chunkOptions?: ChunkOptions,
  images?: ExtractedImage[]
): DocumentResult {
  const warn = warnings && warnings.length > 0 ? warnings : undefined;
  const metaField = metadata && Object.keys(metadata).length > 0 ? { metadata } : {};
  const imgField = images ? { images } : {};
  if (output === 'ast') {
    return {
      format,
      text: '',
      charCount: 0,
      path: filePath,
      ast: buildAstFromShape(format, shape),
      ...metaField,
      ...imgField,
      warnings: warn,
    };
  }
  if (output === 'chunks') {
    const richChunks = buildDocumentChunks(
      {
        text,
        pages: Array.isArray(shape.pages) ? (shape.pages as PdfPage[]) : undefined,
        slides: Array.isArray(shape.slides) ? (shape.slides as string[][]) : undefined,
        sheets:
          shape.sheets && typeof shape.sheets === 'object' && !Array.isArray(shape.sheets)
            ? (shape.sheets as Record<string, (string | number | boolean | null)[][]>)
            : undefined,
        blocks: Array.isArray(shape.blocks) ? (shape.blocks as ContentBlock[]) : undefined,
        paragraphs: Array.isArray(shape.paragraphs) ? (shape.paragraphs as string[]) : undefined,
        rows: Array.isArray(shape.rows) ? (shape.rows as string[][]) : undefined,
      },
      chunkOptions
    );
    // Legacy flat-text chunking, identical to the pre-provenance behavior.
    const chunks = chunkText(text, undefined, chunkOptions?.maxChars, chunkOptions?.overlap);
    const payload = JSON.stringify(chunks, null, 2);
    return {
      format,
      text: payload,
      charCount: payload.length,
      path: filePath,
      chunks,
      richChunks,
      ...metaField,
      ...imgField,
      warnings: warn,
    };
  }
  if (output === 'structured') {
    const structured = { format, ...shape };
    const payload = JSON.stringify(structured, null, 2);
    return {
      format,
      text: payload,
      charCount: payload.length,
      path: filePath,
      structured,
      ...metaField,
      ...imgField,
      warnings: warn,
    };
  }
  return {
    format,
    text,
    charCount: text.length,
    path: filePath,
    ...metaField,
    ...imgField,
    warnings: warn,
  };
}

export { convertDocToDocx } from './legacy-doc.js';
