import {
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  statSync,
  writeFileSync,
} from 'node:fs';
import { createRequire } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { DocumentError, wrapError } from '../utils/errors.js';
import {
  assertMaxBytes,
  assertMaxPdfPages,
  DEFAULT_LIMITS,
  type ResourceLimits,
} from '../utils/limits.js';
import { readFileLimited } from '../utils/zip.js';
import type {
  ContentBlock,
  DocumentChunk,
  DocumentInput,
  DocumentMetadata,
  DocumentWarning,
  OcrOptions,
  ParseOptions,
  PdfPage,
  PdfPageStatus,
} from '../types.js';
import { iterateTextChunks } from '../convert/emit.js';
import { openPdfiumRasterizer, type PdfPageRasterizer } from './pdf-raster.js';
import { emitMarkdownFromBlocks, flattenBlocksToParagraphs } from '../convert/blocks.js';
import { ensurePdfRuntimePolyfills } from './pdf-runtime-polyfills.js';
import { ocrPdfPages, ocrUsedMessage } from './pdf-ocr.js';
import { checkParseAbort, reportParseProgress, type ParseControl } from './parse-control.js';
import { normalizeOcrOptions } from './ocr-options.js';
import {
  countLetters,
  linesToBlocks,
  PDF_EMPTY_PAGE_LETTERS,
  wordsToLines,
  type PdfWord,
} from './pdf-structure.js';

const moduleDir = path.dirname(fileURLToPath(import.meta.url));
const moduleFile = fileURLToPath(import.meta.url);

function asarUnpackedTwin(p: string): string {
  return p
    .replace(`${path.sep}app.asar${path.sep}`, `${path.sep}app.asar.unpacked${path.sep}`)
    .replace(/[/\\]app\.asar$/, `${path.sep}app.asar.unpacked`);
}

function pdfjsRootCandidates(): string[] {
  const out: string[] = [];
  const add = (root: string | undefined | null) => {
    if (!root) return;
    out.push(path.join(root, 'node_modules', 'pdfjs-dist'));
  };
  const resourcesPath = (process as NodeJS.Process & { resourcesPath?: string }).resourcesPath;
  const resources = typeof resourcesPath === 'string' ? resourcesPath : '';
  if (resources) {
    add(path.join(resources, 'app.asar.unpacked'));
    add(path.join(resources, 'app.asar'));
    add(resources);
  }
  for (const start of [moduleDir, asarUnpackedTwin(moduleDir)]) {
    let dir = start;
    for (let i = 0; i < 10; i++) {
      add(dir);
      const parent = path.dirname(dir);
      if (parent === dir) break;
      dir = parent;
    }
  }
  add(process.cwd());
  return [...new Set(out)];
}

/** `app.asar/...` is visible to Electron fs but not to import()/stat. */
function isAsarArchivePath(p: string): boolean {
  return p.split(/[/\\]/).includes('app.asar');
}

function isPdfjsRoot(dir: string): boolean {
  if (!dir || isAsarArchivePath(dir)) return false;
  return (
    existsSync(path.join(dir, 'package.json')) &&
    existsSync(path.join(dir, 'legacy', 'build', 'pdf.mjs'))
  );
}

function copyOutOfAsar(src: string, dest: string): void {
  mkdirSync(dest, { recursive: true });
  for (const name of readdirSync(src)) {
    const from = path.join(src, name);
    const to = path.join(dest, name);
    if (statSync(from).isDirectory()) copyOutOfAsar(from, to);
    else writeFileSync(to, readFileSync(from));
  }
}

/** Electron can read pdfjs inside asar, but dynamic import() cannot. */
function materializePdfjsFromAsar(asarRoot: string): string {
  let version = 'unknown';
  try {
    const pkg = JSON.parse(readFileSync(path.join(asarRoot, 'package.json'), 'utf8')) as {
      version?: string;
    };
    if (pkg.version) version = pkg.version;
  } catch {
    // keep unknown
  }
  const dest = path.join(os.tmpdir(), `adp-pdfjs-${version}`);
  const probe = path.join(dest, 'legacy', 'build', 'pdf.mjs');
  if (!existsSync(probe)) copyOutOfAsar(asarRoot, dest);
  if (!existsSync(probe)) {
    throw new DocumentError(
      'PARSE_FAILED',
      'pdfjs-dist is inside app.asar and could not be copied out for import()'
    );
  }
  return dest;
}

/** Resolve pdfjs-dist from asar.unpacked or materialize it out of app.asar. */
export function resolvePdfjsRoot(): string {
  for (const candidate of pdfjsRootCandidates()) {
    if (isPdfjsRoot(candidate)) return candidate;
  }
  const resourcesPath = (process as NodeJS.Process & { resourcesPath?: string }).resourcesPath;
  const resources = typeof resourcesPath === 'string' ? resourcesPath : '';
  const requireFrom = existsSync(
    path.join(resources, 'app.asar.unpacked', 'package.json')
  )
    ? path.join(resources, 'app.asar.unpacked', 'package.json')
    : existsSync(path.join(process.cwd(), 'package.json'))
      ? path.join(process.cwd(), 'package.json')
      : moduleFile;
  const nodeRequire = createRequire(requireFrom);
  const resolved = path.dirname(nodeRequire.resolve('pdfjs-dist/package.json'));
  if (!isAsarArchivePath(resolved)) return resolved;
  return materializePdfjsFromAsar(resolved);
}

function pdfjsAssetUrl(root: string, subdir: string): string {
  return pathToFileURL(path.join(root, subdir) + path.sep).href;
}

export function classifyPdfPageStatus(info: {
  hasText: boolean;
  ocrUsed: boolean;
  hasImage: boolean;
  hasGraphics?: boolean;
  opListFailed?: boolean;
  error?: string;
}): PdfPageStatus {
  if (info.error) return 'error';
  if (info.ocrUsed && info.hasText) return 'ocr';
  if (info.hasText) return 'text';
  if (info.hasImage) return 'image_only';
  if (info.hasGraphics) return 'graphics_only';
  if (info.opListFailed) return 'no_text';
  return 'empty';
}

export interface PdfExtractResult {
  text: string;
  format: 'pdf';
  pageCount: number;
  pages: PdfPage[];
  blocks: ContentBlock[];
  paragraphs: string[];
  warnings: DocumentWarning[];
  metadata?: DocumentMetadata;
}

interface PdfTextItem {
  str?: string;
  transform?: number[];
  width?: number;
  height?: number;
}

function itemHeight(item: PdfTextItem): number {
  if (typeof item.height === 'number' && item.height > 0) return item.height;
  const tr = item.transform;
  if (tr && tr.length >= 4) {
    const h = Math.hypot(tr[2], tr[3]);
    if (h > 0) return h;
  }
  return 10;
}

function itemsToWords(items: PdfTextItem[], page: number): PdfWord[] {
  const words: PdfWord[] = [];
  for (const item of items) {
    const text = typeof item.str === 'string' ? item.str.trim() : '';
    if (!text) continue;
    const tr = item.transform;
    const width =
      typeof item.width === 'number' && item.width > 0 ? item.width : Math.max(4, text.length * 4);
    words.push({
      text,
      x: tr && typeof tr[4] === 'number' ? tr[4] : 0,
      y: tr && typeof tr[5] === 'number' ? tr[5] : 0,
      width,
      height: itemHeight(item),
      page,
    });
  }
  return words;
}

interface TextPageProxy {
  getTextContent(): Promise<{ items: unknown[] }>;
  getOperatorList?(): Promise<{ fnArray?: Iterable<number> }>;
  cleanup?(): boolean;
}

interface PdfProxy {
  numPages: number;
  getPage(page: number): Promise<TextPageProxy>;
  getMetadata?(): Promise<{ info?: Record<string, unknown> }>;
}

async function openPdfForReading(data: Uint8Array, signal?: AbortSignal) {
  checkParseAbort(signal);
  ensurePdfRuntimePolyfills();
  const pdfjsRoot = resolvePdfjsRoot();
  const pdfjs = await import(
    pathToFileURL(path.join(pdfjsRoot, 'legacy', 'build', 'pdf.mjs')).href
  );
  if (pdfjs.GlobalWorkerOptions) {
    pdfjs.GlobalWorkerOptions.workerSrc = pathToFileURL(
      path.join(pdfjsRoot, 'legacy', 'build', 'pdf.worker.mjs')
    ).href;
  }
  checkParseAbort(signal);
  const task = pdfjs.getDocument({
    data,
    useSystemFonts: false,
    isEvalSupported: false,
    useWasm: false,
    verbosity: 0,
    cMapPacked: true,
    cMapUrl: pdfjsAssetUrl(pdfjsRoot, 'cmaps'),
    standardFontDataUrl: pdfjsAssetUrl(pdfjsRoot, 'standard_fonts'),
    disableWorker: true,
  } as Parameters<typeof pdfjs.getDocument>[0]) as {
    promise: Promise<PdfProxy>;
    destroy(): Promise<void>;
  };

  let disposal: Promise<void> | undefined;
  const destroy = () => disposal ??= task.destroy().catch(() => undefined);
  const cancel = () => { void destroy(); };
  signal?.addEventListener('abort', cancel, { once: true });
  const close = async () => {
    signal?.removeEventListener('abort', cancel);
    await destroy();
  };

  const imageOpCodes = new Set<number>();
  const graphicsOpCodes = new Set<number>();
  const graphicsOps = new Set([
    'constructPath', 'stroke', 'closeStroke', 'fill', 'eoFill', 'fillStroke',
    'eoFillStroke', 'closeFillStroke', 'closeEOFillStroke', 'shadingFill', 'paintFormXObjectBegin',
  ]);
  if (pdfjs.OPS && typeof pdfjs.OPS === 'object') {
    for (const [key, val] of Object.entries(pdfjs.OPS as Record<string, unknown>)) {
      if (typeof val !== 'number') continue;
      if (/paint.*Image/i.test(key)) imageOpCodes.add(val);
      else if (graphicsOps.has(key)) graphicsOpCodes.add(val);
    }
  }

  return { promise: task.promise, close, imageOpCodes, graphicsOpCodes };
}

interface ReadPage {
  words: PdfWord[];
  thin: boolean;
  hasImage: boolean;
  hasGraphics: boolean;
  opListFailed: boolean;
  error?: string;
}

async function readPdfPage(
  loaded: PdfProxy,
  pageNum: number,
  imageOpCodes: Set<number>,
  graphicsOpCodes: Set<number>,
  signal?: AbortSignal
): Promise<ReadPage> {
  const result: ReadPage = {
    words: [], thin: false, hasImage: false, hasGraphics: false, opListFailed: false,
  };
  let page: TextPageProxy | undefined;
  try {
    page = await loaded.getPage(pageNum);
    checkParseAbort(signal);
    const content = await page.getTextContent();
    checkParseAbort(signal);
    result.words = itemsToWords(content.items as PdfTextItem[], pageNum);
    result.thin = result.words.reduce((sum, w) => sum + countLetters(w.text), 0) < PDF_EMPTY_PAGE_LETTERS;
    if (result.thin) {
      try {
        const operators = (await page.getOperatorList?.())?.fnArray;
        if (!operators) result.opListFailed = true;
        else {
          for (const op of operators) {
            if (imageOpCodes.has(op)) result.hasImage = true;
            else if (graphicsOpCodes.has(op)) result.hasGraphics = true;
          }
        }
      } catch {
        checkParseAbort(signal);
        result.opListFailed = true;
      }
    }
  } catch (pageErr) {
    checkParseAbort(signal);
    result.error = pageErr instanceof Error ? pageErr.message : String(pageErr);
  } finally {
    page?.cleanup?.();
  }
  checkParseAbort(signal);
  return result;
}

/**
 * Text layer via pdfjs, OCR (bundled or system Tesseract) only for pages with almost no letters,
 * then geometry → ContentBlock markdown.
 */
export async function extractPdfText(
  input: string | Buffer,
  ocr?: boolean | OcrOptions,
  limits: ResourceLimits = DEFAULT_LIMITS,
  control: ParseControl = {}
): Promise<PdfExtractResult> {
  const { signal } = control;
  checkParseAbort(signal);
  let reader: Awaited<ReturnType<typeof openPdfForReading>> | undefined;
  try {
    const data =
      typeof input === 'string'
        ? new Uint8Array(await readFileLimited(input, limits))
        : (assertMaxBytes(input.length, limits.maxFileBytes), new Uint8Array(input));
    reader = await openPdfForReading(data, signal);
    const loaded = await reader.promise;
    checkParseAbort(signal);
    assertMaxPdfPages(loaded.numPages, limits.maxPdfPages);

    const pageWords = new Map<number, PdfWord[]>();
    const thinPages: number[] = [];
    const imagePages = new Set<number>();
    const graphicsPages = new Set<number>();
    const opListFailedPages = new Set<number>();
    const pageErrors = new Map<number, string>();
    const warnings: DocumentWarning[] = [];

    for (let pageNum = 1; pageNum <= loaded.numPages; pageNum++) {
      const result = await readPdfPage(loaded, pageNum, reader.imageOpCodes, reader.graphicsOpCodes, signal);
      pageWords.set(pageNum, result.words);
      if (result.thin) thinPages.push(pageNum);
      if (result.hasImage) imagePages.add(pageNum);
      if (result.hasGraphics) graphicsPages.add(pageNum);
      if (result.opListFailed) opListFailedPages.add(pageNum);
      if (result.error !== undefined) {
        pageErrors.set(pageNum, result.error);
        warnings.push({
          code: 'PDF_PAGE_ERROR',
          message: `Failed to read PDF page ${pageNum}: ${result.error}`,
        });
      }
      reportParseProgress(control, { phase: 'extract', page: pageNum, completed: pageNum, total: loaded.numPages });
    }

    const ocrOptions = normalizeOcrOptions(ocr);
    const ocrUsedPages = new Set<number>();
    const pagesToOcr =
      ocrOptions.enabled === false
        ? []
        : ocrOptions.enabled === true
          ? Array.from({ length: loaded.numPages }, (_, i) => i + 1).filter(
              (p) => !pageErrors.has(p)
            )
          : thinPages;
    if (pagesToOcr.length) {
      let pdfPath = typeof input === 'string' ? input : '';
      let tmpDir: string | undefined;
      try {
        if (!pdfPath) {
          tmpDir = await mkdtemp(path.join(os.tmpdir(), 'adp-pdf-ocr-'));
          pdfPath = path.join(tmpDir, 'input.pdf');
          await writeFile(pdfPath, input, { signal });
        }
        const recognized = await ocrPdfPages(pdfPath, pagesToOcr, ocr, {}, control);
        for (const warning of recognized.warnings) warnings.push(warning);
        if (recognized.usedPages.length) {
          const byPage = new Map<number, PdfWord[]>();
          for (const word of recognized.words) {
            const list = byPage.get(word.page);
            if (list) list.push(word);
            else byPage.set(word.page, [word]);
          }
          for (const pageNum of recognized.usedPages) {
            pageWords.set(pageNum, byPage.get(pageNum) || []);
            ocrUsedPages.add(pageNum);
          }
          warnings.push(
            ocrUsedMessage(
              ocrOptions.enabled === true ? 'pdf-force' : 'pdf-auto',
              ocrOptions.languages,
              ocrOptions.dpi,
              recognized.usedPages
            )
          );
        }
      } finally {
        if (tmpDir) await rm(tmpDir, { recursive: true, force: true });
      }
    }

    const words: PdfWord[] = [];
    const pageNums = Array.from(pageWords.keys()).sort((a, b) => a - b);
    for (const pageNum of pageNums) {
      const list = pageWords.get(pageNum) || [];
      for (const word of list) words.push(word);
    }
    const structured = linesToBlocks(wordsToLines(words));
    for (const warning of structured.warnings) warnings.push(warning);
    const pages: PdfPage[] = [];
    for (let pageNum = 1; pageNum <= loaded.numPages; pageNum++) {
      const pageBlocks = structured.blocksByPage.get(pageNum) ?? [];
      const pageText = emitMarkdownFromBlocks(pageBlocks).trim();
      const pageParagraphs = flattenBlocksToParagraphs(pageBlocks);
      const errMsg = pageErrors.get(pageNum);
      const ocrUsed = ocrUsedPages.has(pageNum);
      const status = classifyPdfPageStatus({
        hasText: pageText.length > 0 || pageBlocks.length > 0,
        ocrUsed,
        hasImage: imagePages.has(pageNum),
        hasGraphics: graphicsPages.has(pageNum),
        opListFailed: opListFailedPages.has(pageNum),
        error: errMsg,
      });
      const entry: PdfPage = {
        page: pageNum,
        text: pageText,
        blocks: pageBlocks,
        paragraphs: pageParagraphs,
        status,
      };
      if (ocrUsed) entry.ocrUsed = true;
      if (errMsg) entry.error = errMsg;
      pages.push(entry);
    }

    const metadata: DocumentMetadata = { pageCount: loaded.numPages };
    if (typeof loaded.getMetadata === 'function') {
      try {
        const meta = await loaded.getMetadata();
        const info = meta?.info;
        if (info && typeof info.Title === 'string' && info.Title.trim()) {
          metadata.title = info.Title.trim();
        }
        if (info && typeof info.Author === 'string' && info.Author.trim()) {
          metadata.author = info.Author.trim();
        }
      } catch {
        // Ignore malformed PDF info dictionaries
      }
    }

    checkParseAbort(signal);
    const text = emitMarkdownFromBlocks(structured.blocks).trim();
    return {
      text,
      format: 'pdf',
      pageCount: loaded.numPages,
      pages,
      blocks: structured.blocks,
      paragraphs: flattenBlocksToParagraphs(structured.blocks),
      warnings,
      metadata,
    };
  } catch (err) {
    checkParseAbort(signal);
    if (err instanceof DocumentError) throw err;
    throw wrapError('PARSE_FAILED', 'Failed to parse PDF', err);
  } finally {
    await reader?.close();
  }
}

/** Public options for the bounded, pull-based PDF stream. */
export interface PdfStreamOptions extends Pick<ParseOptions, 'ocr' | 'signal' | 'onProgress' | 'limits' | 'chunk'> {
  output?: 'pages' | 'chunks';
  /** Stop after this many chunks (default 10,000). Does not apply in page mode. */
  maxChunks?: number;
}

export type PdfStreamEvent =
  | { type: 'page'; page: PdfPage; pageCount: number; warnings?: DocumentWarning[] }
  | { type: 'chunk'; chunk: DocumentChunk; pageCount: number; warnings?: DocumentWarning[] };

/**
 * Extract and yield one PDF page at a time; the next page is not read until requested.
 * The input bytes still back PDF.js; this is an output stream, not incremental byte ingestion.
 * Unlike batch parsing, a single-page stream cannot infer repeated headers across the document.
 * With auto OCR, the OCR progress total is an upper bound until all candidates are known.
 */
export async function* streamPdf(
  input: DocumentInput,
  options: PdfStreamOptions = {}
): AsyncGenerator<PdfStreamEvent> {
  const { signal, output = 'pages' } = options;
  checkParseAbort(signal);
  const maxChunks = options.maxChunks ?? 10_000;
  if (output !== 'pages' && output !== 'chunks') {
    throw new DocumentError('INVALID_ARGUMENT', 'PDF stream output must be pages or chunks');
  }
  if (output === 'chunks') {
    if (!Number.isSafeInteger(maxChunks) || maxChunks < 0) {
      throw new DocumentError('INVALID_ARGUMENT', 'maxChunks must be a non-negative safe integer');
    }
    const { maxChars, overlap } = options.chunk ?? {};
    if ((maxChars !== undefined && (!Number.isSafeInteger(maxChars) || maxChars < 1)) ||
        (overlap !== undefined && (!Number.isSafeInteger(overlap) || overlap < 0))) {
      throw new DocumentError('INVALID_ARGUMENT', 'Chunk size must be a positive integer and overlap non-negative');
    }
    if (maxChunks === 0) return;
  }
  const limits: ResourceLimits = {
    ...DEFAULT_LIMITS,
    maxFileBytes: options.limits?.maxFileBytes ?? DEFAULT_LIMITS.maxFileBytes,
    maxPdfPages: options.limits?.maxPdfPages ?? DEFAULT_LIMITS.maxPdfPages,
  };
  if (!Number.isSafeInteger(limits.maxFileBytes) || limits.maxFileBytes < 0 ||
      !Number.isSafeInteger(limits.maxPdfPages) || limits.maxPdfPages < 0) {
    throw new DocumentError('INVALID_ARGUMENT', 'PDF byte and page limits must be non-negative safe integers');
  }

  let reader: Awaited<ReturnType<typeof openPdfForReading>> | undefined;
  let tmpDir: string | undefined;
  let pdfium: Promise<PdfPageRasterizer> | undefined;
  let cleanup: Promise<void> | undefined;
  let waitingForConsumer = false;
  const close = () => cleanup ??= (async () => {
    try {
      await reader?.close();
    } finally {
      try {
        const rasterizer = await pdfium?.catch(() => undefined);
        rasterizer?.close();
      } finally {
        if (tmpDir) await rm(tmpDir, { recursive: true, force: true });
      }
    }
  })();
  const cancelWhilePaused = () => {
    if (waitingForConsumer) void close().catch(() => undefined);
  };
  signal?.addEventListener('abort', cancelWhilePaused, { once: true });
  try {
    let sourceBytes: Buffer;
    if (typeof input === 'string') {
      sourceBytes = await readFileLimited(input, limits);
    } else {
      assertMaxBytes(input.byteLength, limits.maxFileBytes);
      sourceBytes = Buffer.from(input instanceof ArrayBuffer ? new Uint8Array(input) : input);
    }
    checkParseAbort(signal);
    reader = await openPdfForReading(new Uint8Array(sourceBytes), signal);
    const loaded = await reader.promise;
    checkParseAbort(signal);
    const pageCount = loaded.numPages;
    assertMaxPdfPages(pageCount, limits.maxPdfPages);

    const ocr = normalizeOcrOptions(options.ocr);
    const ocrTotal = Math.min(pageCount, ocr.pageCap);
    let ocrAttempts = 0;
    let ocrUnavailable = false;
    let pdfPath: string | undefined;
    let languageProbe: Promise<DocumentWarning | undefined> | undefined;
    let index = 0;
    let ocrLimitReported = false;
    for (let pageNum = 1; pageNum <= pageCount; pageNum++) {
      checkParseAbort(signal);
      const content = await readPdfPage(loaded, pageNum, reader.imageOpCodes, reader.graphicsOpCodes, signal);
      reportParseProgress(options, { phase: 'extract', page: pageNum, completed: pageNum, total: pageCount });
      const warnings: DocumentWarning[] = [];
      if (content.error !== undefined) {
        warnings.push({ code: 'PDF_PAGE_ERROR', message: 'Failed to read PDF page ' + pageNum + ': ' + content.error });
      }
      let ocrUsed = false;
      if (content.error === undefined && !ocrUnavailable &&
          (ocr.enabled === true || (ocr.enabled === 'auto' && content.thin))) {
        if (ocrAttempts < ocrTotal) {
          if (!pdfPath) {
            // The original path/caller's buffer can change while the stream is
            // paused. OCR must rasterize the exact bytes opened by PDF.js.
            tmpDir = await mkdtemp(path.join(os.tmpdir(), 'adp-pdf-stream-'));
            pdfPath = path.join(tmpDir, 'input.pdf');
            await writeFile(pdfPath, sourceBytes, { signal });
          }
          const result = await ocrPdfPages(pdfPath, [pageNum], options.ocr, {
            cacheLanguageProbe: (probe) => languageProbe ??= probe(),
            openPdfRasterizer: async (filename) => {
              const rasterizer = await (pdfium ??= openPdfiumRasterizer(filename));
              return { renderPage: rasterizer.renderPage.bind(rasterizer), close() {} };
            },
          }, { signal });
          warnings.push(...result.warnings);
          ocrUnavailable = result.warnings.some(({ code }) => code === 'PDF_OCR_UNAVAILABLE' || code === 'OCR_LANG_MISSING');
          if (result.usedPages.includes(pageNum)) {
            content.words = result.words.map((word) => ({ ...word, page: pageNum }));
            ocrUsed = true;
          }
          reportParseProgress(options, { phase: 'ocr', page: pageNum, completed: ++ocrAttempts, total: ocrTotal });
        } else if (!ocrLimitReported) {
          ocrLimitReported = true;
          warnings.push({ code: 'PDF_OCR_TRUNCATED', message: 'PDF stream reached its OCR page limit (' + ocrTotal + ').' });
        }
      }

      const structured = linesToBlocks(wordsToLines(content.words));
      warnings.push(...structured.warnings);
      const blocks = structured.blocksByPage.get(pageNum) ?? [];
      const text = emitMarkdownFromBlocks(blocks).trim();
      const page: PdfPage = {
        page: pageNum,
        text,
        blocks,
        paragraphs: flattenBlocksToParagraphs(blocks),
        status: classifyPdfPageStatus({
          ...content,
          ocrUsed,
          hasText: text.length > 0 || blocks.length > 0,
        }),
        ...(ocrUsed ? { ocrUsed } : {}),
        ...(content.error !== undefined ? { error: content.error } : {}),
      };
      checkParseAbort(signal);
      if (output === 'pages') {
        waitingForConsumer = true;
        yield { type: 'page', page, pageCount, ...(warnings.length ? { warnings } : {}) };
        waitingForConsumer = false;
        checkParseAbort(signal);
      } else {
        const heading = blocks.find((block) => block.type === 'heading');
        const label = heading?.runs.map(({ text: part }) => part).join('').trim();
        let first = true;
        for (const piece of iterateTextChunks(text, undefined, options.chunk?.maxChars, options.chunk?.overlap)) {
          checkParseAbort(signal);
          const chunk: DocumentChunk = { index: index++, text: piece, page: pageNum, ...(label ? { heading: label } : {}) };
          const atLimit = index >= maxChunks;
          if (atLimit) await close();
          checkParseAbort(signal);
          waitingForConsumer = true;
          yield { type: 'chunk', chunk, pageCount, ...(first && warnings.length ? { warnings } : {}) };
          waitingForConsumer = false;
          checkParseAbort(signal);
          if (atLimit) return;
          first = false;
        }
      }
    }
  } catch (error) {
    checkParseAbort(signal);
    throw wrapError('PARSE_FAILED', 'Failed to stream PDF', error);
  } finally {
    signal?.removeEventListener('abort', cancelWhilePaused);
    await close();
  }
}
