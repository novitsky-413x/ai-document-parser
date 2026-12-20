import { execFile } from 'node:child_process';
import { existsSync } from 'node:fs';
import { mkdtemp, rm } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { checkParseAbort, reportParseProgress, type ParseControl } from './parse-control.js';
import type {
  DocumentWarning,
  OcrOptions,
  OcrProvider,
  OcrRecognizeRequest,
  OcrRecognizeResult,
  OcrRuntime,
  OcrWord,
} from '../types.js';
import type { PdfWord } from './pdf-structure.js';
import {
  openPdfiumRasterizer,
  type PdfPageRasterizer,
  type PdfRasterizerFactory,
} from './pdf-raster.js';
import {
  DEFAULT_PDFTOPPM_TIMEOUT_MS,
  languageFlag,
  normalizeOcrOptions,
  PDF_OCR_PAGE_CAP,
  type ResolvedOcrOptions,
} from './ocr-options.js';
import {
  hasAllOcrLanguages,
  listInstalledOcrLanguages,
  missingOcrLanguages,
  ocrLangMissingWarning,
  ocrProcessEnv,
  resolveOcrRuntime,
  type OcrCommandRunner,
  type ResolveOcrRuntimeOptions,
} from './ocr-runtime.js';

export { PDF_OCR_PAGE_CAP, DEFAULT_OCR_LANGUAGES, normalizeOcrOptions } from './ocr-options.js';
export { resolveOcrRuntime, ocrProcessEnv, listInstalledOcrLanguages } from './ocr-runtime.js';
export type { OcrRuntime } from '../types.js';

export interface OcrPagesResult {
  words: PdfWord[];
  warnings: DocumentWarning[];
  usedPages: number[];
}

/** Test / host seam for spawning Tesseract and pdftoppm. */
export interface OcrEngineHooks {
  /** Opens a PDF with the primary (PDFium) rasterizer. `null` simulates PDFium being unavailable. */
  openPdfRasterizer?: PdfRasterizerFactory | null;
  run?: OcrCommandRunner;
  existsSync?: (filePath: string) => boolean;
  resolveRuntime?: (input?: ResolveOcrRuntimeOptions) => OcrRuntime;
  /** A streaming caller can memoize this probe for its unchanged OCR settings. */
  cacheLanguageProbe?: (probe: () => Promise<DocumentWarning | undefined>) => Promise<DocumentWarning | undefined>;
}

const defaultRun: OcrCommandRunner = async (cmd, args, env, timeout, signal) => {
  checkParseAbort(signal);
  // execFile can report an abort before the process has released open files.
  // Wait for close before allowing the caller to remove the work directory.
  let closed: Promise<void> | undefined;
  try {
    return await new Promise<{ stdout: string; stderr: string }>((resolve, reject) => {
      const child = execFile(cmd, args, {
        encoding: 'utf8',
        env,
        timeout,
        signal,
        killSignal: 'SIGKILL',
        maxBuffer: 16 * 1024 * 1024,
      }, (err, stdout, stderr) => {
        if (err) reject(err);
        else resolve({ stdout, stderr });
      });
      closed = new Promise((done) => { child.once('close', () => done()); });
    });
  } finally {
    await closed;
    checkParseAbort(signal);
  }
};

function uniqueSorted(pages: number[]): number[] {
  const sorted = pages.slice().sort((a, b) => a - b);
  const out: number[] = [];
  for (const page of sorted) {
    if (out[out.length - 1] !== page) out.push(page);
  }
  return out;
}

function tsvToWords(tsv: string, page: number): PdfWord[] {
  const rows = tsv.split(/\n/);
  const words: PdfWord[] = [];
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (!row || (i === 0 && row.indexOf('level') === 0)) continue;
    const cols = row.split('\t');
    if (cols.length < 12 || cols[0] !== '5') continue;
    const text = cols.slice(11).join('\t').trim();
    if (!text) continue;
    const left = Number(cols[6]);
    const top = Number(cols[7]);
    const width = Number(cols[8]);
    const height = Number(cols[9]);
    if (!isFinite(left) || !isFinite(top)) continue;
    words.push({
      text,
      x: left,
      y: -top,
      width: width > 0 ? width : 1,
      height: height > 0 ? height : 10,
      page,
    });
  }
  return words;
}

function isMissingBinary(err: unknown): boolean {
  const code = (err as NodeJS.ErrnoException).code;
  const msg = err instanceof Error ? err.message : String(err);
  return code === 'ENOENT' || msg.indexOf('ENOENT') !== -1;
}

function errorMessage(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

function mentions(err: unknown, token: string): boolean {
  return errorMessage(err).toLowerCase().indexOf(token.toLowerCase()) !== -1;
}

export function tesseractRecognizeArgs(request: OcrRecognizeRequest): string[] {
  const args = [request.imagePath, 'stdout', '-l', languageFlag(request.languages), '--psm', String(request.psm)];
  if (request.oem != null) args.push('--oem', String(request.oem));
  if (request.runtime.tessdataDir) args.push('--tessdata-dir', request.runtime.tessdataDir);
  args.push('tsv');
  return args;
}

export function createTesseractOcrProvider(hooks: OcrEngineHooks = {}): OcrProvider {
  const run = hooks.run ?? defaultRun;
  return {
    async recognize(request: OcrRecognizeRequest): Promise<OcrRecognizeResult> {
      const env = ocrProcessEnv(request.runtime);
      const out = await run(request.runtime.bin, tesseractRecognizeArgs(request), env, request.timeoutMs, request.signal);
      return { words: tsvToWords(out.stdout, request.page) };
    },
  };
}

export const tesseractOcrProvider: OcrProvider = createTesseractOcrProvider();

async function checkRequestedLanguages(
  runtime: OcrRuntime,
  options: ResolvedOcrOptions,
  hooks: OcrEngineHooks,
  signal?: AbortSignal
): Promise<DocumentWarning | undefined> {
  const run = hooks.run ?? defaultRun;
  const exists = hooks.existsSync ?? existsSync;
  const listed = await listInstalledOcrLanguages(runtime, run, options.timeoutMs, signal);
  checkParseAbort(signal);
  let installed = listed.languages;
  if (!installed.length && runtime.tessdataDir) {
    installed = options.languages.filter((lang) =>
      hasAllOcrLanguages(runtime.tessdataDir!, [lang], exists)
    );
  }
  if (installed.length) {
    const missing = missingOcrLanguages(options.languages, installed);
    if (missing.length) return ocrLangMissingWarning(missing, installed);
    return undefined;
  }
  return listed.warning;
}

async function rasterizePdfPage(
  pdfPath: string,
  page: number,
  tmp: string,
  options: ResolvedOcrOptions,
  runtime: OcrRuntime,
  hooks: OcrEngineHooks,
  signal?: AbortSignal
): Promise<string> {
  const run = hooks.run ?? defaultRun;
  const exists = hooks.existsSync ?? existsSync;
  const poppler = runtime.popplerBin || (process.platform === 'win32' ? 'pdftoppm.exe' : 'pdftoppm');
  const base = path.join(tmp, 'page-' + page);
  await run(
    poppler,
    ['-png', '-r', String(options.dpi), '-f', String(page), '-l', String(page), '-singlefile', pdfPath, base],
    ocrProcessEnv(runtime),
    DEFAULT_PDFTOPPM_TIMEOUT_MS,
    signal
  );
  checkParseAbort(signal);
  const img = base + '.png';
  if (!exists(img)) {
    throw new Error('pdftoppm did not create an image for page ' + page);
  }
  return img;
}

export async function ocrPdfPages(
  pdfPath: string,
  pages: number[],
  ocr?: boolean | OcrOptions,
  hooks: OcrEngineHooks = {},
  control: ParseControl = {}
): Promise<OcrPagesResult> {
  const { signal } = control;
  checkParseAbort(signal);
  const warnings: DocumentWarning[] = [];
  const words: PdfWord[] = [];
  const usedPages: number[] = [];
  const options = normalizeOcrOptions(ocr);
  if (options.enabled === false || !pages.length) return { words, warnings, usedPages };

  const resolve = hooks.resolveRuntime ?? resolveOcrRuntime;
  const runtime = resolve({
    languages: options.languages,
    bin: options.bin,
    tessdataDir: options.tessdataDir,
    popplerBin: options.popplerBin,
    existsSync: hooks.existsSync,
  });

  const provider = options.provider ?? createTesseractOcrProvider(hooks);
  const usingCustom = Boolean(options.provider);

  if (!usingCustom) {
    const probe = () => checkRequestedLanguages(runtime, options, hooks, signal);
    const langWarning = await (hooks.cacheLanguageProbe ? hooks.cacheLanguageProbe(probe) : probe());
    checkParseAbort(signal);
    if (langWarning) {
      warnings.push(langWarning);
      if (langWarning.code === 'OCR_LANG_MISSING') return { words, warnings, usedPages };
    }
  }

  const sorted = uniqueSorted(pages);
  let todo = sorted;
  if (sorted.length > options.pageCap) {
    todo = sorted.slice(0, options.pageCap);
    warnings.push({
      code: 'PDF_OCR_TRUNCATED',
      message:
        'OCR ran only on the first ' +
        options.pageCap +
        ' of ' +
        sorted.length +
        ' pages that need recognition.',
    });
  }

  const mode = options.pdfRasterizer;
  let pdfium: PdfPageRasterizer | undefined;
  let pdfiumError: string | undefined;
  if (mode !== 'pdftoppm') {
    const open = hooks.openPdfRasterizer === undefined ? openPdfiumRasterizer : hooks.openPdfRasterizer;
    try {
      if (!open) throw new Error('PDFium rasterizer is not available');
      pdfium = await open(pdfPath);
    } catch (err) {
      checkParseAbort(signal);
      pdfiumError = errorMessage(err).slice(0, 300);
      if (mode === 'pdfium') {
        warnings.push({
          code: 'PDF_OCR_UNAVAILABLE',
          message: 'PDFium (WebAssembly) could not open the PDF for OCR: ' + pdfiumError,
        });
        return { words, warnings, usedPages };
      }
    }
  }
  let fallbackNoted = false;
  const noteFallback = () => {
    if (fallbackNoted || !pdfiumError) return;
    fallbackNoted = true;
    warnings.push({
      code: 'PDF_OCR_RASTER_FALLBACK',
      message: 'PDFium could not render pages (' + pdfiumError + '); pdftoppm was used instead.',
    });
  };
  const viaPdftoppm = async (page: number, dir: string): Promise<string> => {
    const img = await rasterizePdfPage(pdfPath, page, dir, options, runtime, hooks, signal);
    noteFallback();
    return img;
  };

  let tmp: string | undefined;
  try {
    checkParseAbort(signal);
    tmp = await mkdtemp(path.join(os.tmpdir(), 'adp-ocr-'));
    for (const [index, page] of todo.entries()) {
      checkParseAbort(signal);
      try {
        let img: string;
        if (pdfium) {
          try {
            img = await pdfium.renderPage(page, options.dpi, path.join(tmp, 'page-' + page + '.png'));
          } catch (err) {
            checkParseAbort(signal);
            if (mode === 'pdfium') throw err;
            pdfiumError = 'page ' + page + ': ' + errorMessage(err).slice(0, 300);
            img = await viaPdftoppm(page, tmp);
          }
        } else {
          img = await viaPdftoppm(page, tmp);
        }
        checkParseAbort(signal);
        const recognized = await provider.recognize({
          imagePath: img,
          page,
          languages: options.languages,
          psm: options.psm,
          oem: options.oem,
          timeoutMs: options.timeoutMs,
          runtime,
          signal,
        });
        checkParseAbort(signal);
        if (recognized.warnings) {
          for (const warning of recognized.warnings) warnings.push(warning);
        }
        const pageWords = recognized.words as PdfWord[];
        if (pageWords.length) {
          for (const word of pageWords) words.push({ ...word, page: word.page || page });
          usedPages.push(page);
        }
      } catch (err) {
        checkParseAbort(signal);
        if (isMissingBinary(err)) {
          const missingPoppler = mentions(err, 'pdftoppm');
          warnings.push({
            code: 'PDF_OCR_UNAVAILABLE',
            message: missingPoppler
              ? 'pdftoppm was not found (Poppler) and PDFium could not render the page' +
                (pdfiumError ? ' (' + pdfiumError + ')' : '') +
                '. Scanned-PDF OCR uses the bundled PDFium (WebAssembly) first and pdftoppm as a fallback. Set popplerBin, ADP_PDFTOPPM, or install poppler-utils.'
              : 'OCR is unavailable: no bundled resources/ocr (run `node scripts/fetch-ocr-runtime.mjs`) and no tesseract on PATH. Set bin / ADP_TESSERACT to use a custom binary.',
          });
          // A missing runtime cannot recover on later pages.
          return { words, warnings, usedPages };
        }
        warnings.push({
          code: 'PDF_OCR_FAILED',
          message: 'Tesseract failed to recognize page ' + page + ': ' + errorMessage(err).slice(0, 300),
        });
        // Keep going so a single bad page does not drop the rest.
      }
      reportParseProgress(control, { phase: 'ocr', page, completed: index + 1, total: todo.length });
    }
  } finally {
    try { pdfium?.close(); }
    finally { if (tmp) await rm(tmp, { recursive: true, force: true }); }
  }
  return { words, warnings, usedPages };
}

/** Recognize one raster image (png/jpeg/tiff/gif/webp/bmp). */
export async function ocrImageFile(
  imagePath: string,
  ocr?: boolean | OcrOptions,
  hooks: OcrEngineHooks = {},
  control: ParseControl = {}
): Promise<{
  words: PdfWord[];
  warnings: DocumentWarning[];
}> {
  const { signal } = control;
  checkParseAbort(signal);
  const warnings: DocumentWarning[] = [];
  const options = normalizeOcrOptions(ocr);
  if (options.enabled === false) return { words: [], warnings };

  const resolve = hooks.resolveRuntime ?? resolveOcrRuntime;
  const runtime = resolve({
    languages: options.languages,
    bin: options.bin,
    tessdataDir: options.tessdataDir,
    popplerBin: options.popplerBin,
    existsSync: hooks.existsSync,
  });

  const provider = options.provider ?? createTesseractOcrProvider(hooks);
  if (!options.provider) {
    const langWarning = await checkRequestedLanguages(runtime, options, hooks, signal);
    if (langWarning) {
      warnings.push(langWarning);
      if (langWarning.code === 'OCR_LANG_MISSING') return { words: [], warnings };
    }
  }

  try {
    const recognized = await provider.recognize({
      imagePath,
      page: 1,
      languages: options.languages,
      psm: options.psm,
      oem: options.oem,
      timeoutMs: options.timeoutMs,
      runtime,
      signal,
    });
    checkParseAbort(signal);
    if (recognized.warnings) {
      for (const warning of recognized.warnings) warnings.push(warning);
    }
    reportParseProgress(control, { phase: 'ocr', page: 1, completed: 1, total: 1 });
    return { words: recognized.words as PdfWord[], warnings };
  } catch (err) {
    checkParseAbort(signal);
    if (isMissingBinary(err)) {
      warnings.push({
        code: 'IMAGE_OCR_UNAVAILABLE',
        message:
          'OCR is unavailable: no bundled resources/ocr (run `node scripts/fetch-ocr-runtime.mjs`) and no tesseract on PATH. Set bin / ADP_TESSERACT to use a custom binary.',
      });
      return { words: [], warnings };
    }
    warnings.push({
      code: 'IMAGE_OCR_FAILED',
      message: 'Tesseract failed to recognize the image: ' + errorMessage(err).slice(0, 300),
    });
    return { words: [], warnings };
  }
}

export function ocrUsedMessage(
  kind: 'pdf-auto' | 'pdf-force' | 'image',
  languages: readonly string[],
  dpi: number,
  pages?: number[]
): DocumentWarning {
  const langs = languageFlag(languages);
  if (kind === 'image') {
    return {
      code: 'IMAGE_OCR_USED',
      message: 'Image text recognized with Tesseract (' + langs + ').',
    };
  }
  const prefix =
    kind === 'pdf-force'
      ? 'Pages were recognized with Tesseract ('
      : 'Pages without a text layer were recognized with Tesseract (';
  return {
    code: 'PDF_OCR_USED',
    message: prefix + langs + ', ' + dpi + ' dpi): ' + (pages ?? []).join(', ') + '.',
  };
}

// Re-export word type alias used by hosts that imported PdfWord-shaped OCR output.
export type { OcrWord };
