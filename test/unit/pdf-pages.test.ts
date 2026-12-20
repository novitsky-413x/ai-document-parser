import { describe, it } from 'node:test';
import { spawnSync } from 'node:child_process';
import assert from 'node:assert/strict';
import os from 'node:os';
import path from 'node:path';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { jsPDF } from 'jspdf';
import { parseDocument, type DocumentChunk, type ParseProgress, type PdfStructured } from '../../src/index.js';
import { classifyPdfPageStatus, streamPdf } from '../../src/parse/pdf.js';
import { resolveOcrRuntime } from '../../src/parse/ocr-runtime.js';
import { linesToBlocks, type PdfLine, type PdfWord } from '../../src/parse/pdf-structure.js';

function makeWord(text: string, x: number, y: number, page: number, height = 10): PdfWord {
  return { text, x, y, width: text.length * 5, height, page };
}

function makeLine(text: string, y: number, page: number, height = 10, gapXs: number[] = []): PdfLine {
  const words = text.split(/\s+/).map((w, i) => makeWord(w, 40 + i * 40, y, page, height));
  return { page, x: 40, y, height, text, words, gapXs };
}

async function createMultiPagePdf(filePath: string): Promise<Buffer> {
  const doc = new jsPDF({ unit: 'pt', format: 'a4' });
  const fontPath = path.resolve(process.cwd(), 'fonts', 'DejaVuSans.ttf');
  const fontB64 = (await readFile(fontPath)).toString('base64');
  doc.addFileToVFS('DejaVuSans.ttf', fontB64);
  doc.addFont('DejaVuSans.ttf', 'DejaVuSans', 'normal');
  doc.setFont('DejaVuSans', 'normal');
  doc.setProperties({
    title: 'Multi-Page Audit Report',
    author: 'Parser Test Suite',
  });

  // Page 1: heading + body text
  doc.setFontSize(22);
  doc.text('Executive Summary', 48, 72);
  doc.setFontSize(11);
  doc.text('First page paragraph with clear readable content for extraction.', 48, 110);

  // Page 2: intentionally blank page
  doc.addPage();

  // Page 3: English + Cyrillic text
  doc.addPage();
  doc.setFontSize(11);
  doc.text('Third page conclusion and Cyrillic verification: Привет мир.', 48, 90);

  const buf = Buffer.from(doc.output('arraybuffer'));
  await writeFile(filePath, buf);
  return buf;
}

describe('PDF structured pages and page boundaries', () => {
  it('streams a page before extracting or recognizing later pages and preserves the actual source page', { timeout: 10_000 }, async () => {
    const doc = new jsPDF();
    doc.text('First page has sufficient extractable text', 20, 20);
    doc.addPage();
    const input = new Uint8Array(doc.output('arraybuffer'));
    const ocrPages: number[] = [];
    const extractionPages: number[] = [];
    let releaseOcr!: () => void;
    const ocrGate = new Promise<void>((resolve) => { releaseOcr = resolve; });
    const stream = streamPdf(input, {
      ocr: { provider: {
        async recognize(request) {
          ocrPages.push(request.page);
          await ocrGate;
          return { words: [makeWord('Recognized second page', 30, -30, request.page)] };
        },
      } },
      onProgress(event) { if (event.phase === 'extract') extractionPages.push(event.page); },
    });
    try {
      const first = await stream.next();
      assert.equal(first.done, false);
      assert.equal(first.value?.type, 'page');
      if (first.value?.type !== 'page') assert.fail('Expected first page');
      assert.equal(first.value.pageCount, 2);
      assert.equal(first.value.page.page, 1);
      assert.match(first.value.page.text, /First page/);
      assert.deepEqual(extractionPages, [1]);
      assert.deepEqual(ocrPages, []);
      const secondPromise = stream.next();
      releaseOcr();
      const second = await secondPromise;
      if (second.value?.type !== 'page') assert.fail('Expected second page');
      assert.equal(second.value.page.page, 2);
      assert.equal(second.value.page.status, 'ocr');
      assert.match(second.value.page.text, /Recognized second page/);
      assert.deepEqual(ocrPages, [2]);
      assert.equal((await stream.next()).done, true);
    } finally {
      releaseOcr();
      await stream.return(undefined);
    }
  });

  it('uses the original file bytes for later OCR if the source path is replaced', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-stream-test-'));
    const filename = path.join(dir, 'input.pdf');
    const original = new jsPDF();
    original.text('Read this page without OCR before replacement', 20, 20);
    original.addPage();
    await writeFile(filename, Buffer.from(original.output('arraybuffer')));
    const stream = streamPdf(filename, {
      ocr: { pdfRasterizer: 'pdfium', provider: {
        async recognize(request) {
          return { words: [makeWord('Originally captured second page', 30, -30, request.page)] };
        },
      } },
    });
    try {
      assert.equal((await stream.next()).value?.type, 'page');
      const replacement = new jsPDF();
      replacement.text('Replacement file has only one page', 20, 20);
      await writeFile(filename, Buffer.from(replacement.output('arraybuffer')));
      const second = (await stream.next()).value;
      if (second?.type !== 'page') assert.fail('Expected second page');
      assert.equal(second.page.page, 2);
      assert.equal(second.page.status, 'ocr');
      assert.equal(second.page.text, 'Originally captured second page');
    } finally {
      await stream.return(undefined);
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('cancels active streaming OCR and waits for the provider before removing its raster', async () => {
    const doc = new jsPDF();
    const controller = new AbortController();
    let raster: string | undefined;
    let providerSettled = false;
    const stream = streamPdf(Buffer.from(doc.output('arraybuffer')), {
      signal: controller.signal,
      ocr: { enabled: true, pdfRasterizer: 'pdfium', provider: {
        async recognize(request) {
          assert.equal(request.signal, controller.signal);
          raster = request.imagePath;
          controller.abort();
          await readFile(raster);
          providerSettled = true;
          return { words: [] };
        },
      } },
    });
    await assert.rejects(stream.next(), { code: 'ABORTED' });
    assert.ok(providerSettled && raster);
    await assert.rejects(readFile(raster), { code: 'ENOENT' });
  });

  it('stops chunk generation at the hard output limit without requesting the following page', async () => {
    const doc = new jsPDF();
    doc.text('abcdefghij ABCDEFGHIJ UVWXYZ', 20, 20);
    doc.addPage();
    doc.text('Next page should not be read', 20, 20);
    const input = doc.output('arraybuffer');
    const visited: number[] = [];
    const chunks: DocumentChunk[] = [];
    for await (const event of streamPdf(input, {
      output: 'chunks', maxChunks: 2, chunk: { maxChars: 4, overlap: 0 }, ocr: false,
      onProgress(event) { visited.push(event.page); },
    })) {
      assert.equal(event.type, 'chunk');
      if (event.type === 'chunk') chunks.push(event.chunk);
    }
    assert.equal(chunks.length, 2);
    assert.deepEqual(chunks.map(({ index, page, text }) => [index, page, text]), [
      [0, 1, 'abcd'], [1, 1, 'efgh'],
    ]);
    assert.deepEqual(visited, [1]);
    await assert.rejects(streamPdf(input, { limits: { maxPdfPages: 1 } }).next(), { code: 'PARSE_FAILED' });
    await assert.rejects(streamPdf(input, { limits: { maxFileBytes: 1 } }).next(), { code: 'PARSE_FAILED' });
    await assert.rejects(streamPdf(input, { output: 'chunks', maxChunks: Infinity }).next(), { code: 'INVALID_ARGUMENT' });
  });

  it('cleans OCR work on early iterator return; aborting a paused stream cannot advance it', async () => {
    const doc = new jsPDF();
    doc.addPage();
    const input = Buffer.from(doc.output('arraybuffer'));
    const controller = new AbortController();
    const seen: string[] = [];
    const stream = streamPdf(input, {
      signal: controller.signal,
      ocr: { enabled: true, provider: {
        async recognize({ imagePath, page }) {
          seen.push(imagePath);
          await readFile(imagePath);
          return { words: [makeWord('OCR result', 30, -30, page)] };
        },
      } },
    });
    const first = await stream.next();
    assert.equal(first.value?.type, 'page');
    assert.equal(seen.length, 1);
    controller.abort();
    await assert.rejects(stream.next(), { code: 'ABORTED' });
    await assert.rejects(readFile(seen[0]), { code: 'ENOENT' });

    const early = streamPdf(input, { ocr: false });
    assert.equal((await early.next()).done, false);
    await early.return(undefined);
    assert.equal((await early.next()).done, true);
    await assert.rejects(streamPdf('nonexistent.pdf', { signal: AbortSignal.abort() }).next(), { code: 'ABORTED' });
  });


  it('cancels before opening a file and stops after the first page when requested', async () => {
    const pre = AbortSignal.abort();
    await assert.rejects(parseDocument('never-opened.pdf', { signal: pre }), { code: 'ABORTED' });

    const doc = new jsPDF();
    doc.text('First page', 20, 20);
    doc.addPage();
    doc.text('Second page', 20, 20);
    const buffer = Buffer.from(doc.output('arraybuffer'));
    const controller = new AbortController();
    const seen: ParseProgress[] = [];
    await assert.rejects(parseDocument(buffer, {
      ocr: false,
      signal: controller.signal,
      onProgress(event) { seen.push(event); controller.abort(); },
    }), { code: 'ABORTED' });
    assert.deepEqual(seen, [{ phase: 'extract', page: 1, completed: 1, total: 2 }]);
    const progress: ParseProgress[] = [];
    const parsed = await parseDocument(buffer, {
      ocr: false, onProgress: (event) => progress.push(event),
    });
    assert.equal(parsed.metadata?.pageCount, 2);
    assert.deepEqual(progress, [
      { phase: 'extract', page: 1, completed: 1, total: 2 },
      { phase: 'extract', page: 2, completed: 2, total: 2 },
    ]);
  });

  it('stops active PDF OCR, waits for provider cleanup and never starts another page', async () => {
    const doc = new jsPDF();
    doc.addPage();
    const buffer = Buffer.from(doc.output('arraybuffer'));
    const controller = new AbortController();
    const calls: number[] = [];
    let imagePath = '';
    let inputPath = '';
    let cleaned = false;
    await assert.rejects(parseDocument(buffer, {
      signal: controller.signal,
      ocr: { enabled: true, pdfRasterizer: 'pdfium', provider: {
        async recognize(request) {
          calls.push(request.page);
          imagePath = request.imagePath;
          assert.equal(request.signal, controller.signal);
          controller.abort();
          // The raster must still be there until the active provider settles.
          await readFile(imagePath);
          cleaned = true;
          return { words: [] };
        },
      } },
    }), { code: 'ABORTED' });
    assert.deepEqual(calls, [1]);
    assert.ok(cleaned);
    await assert.rejects(readFile(imagePath), { code: 'ENOENT' });
    const progress: ParseProgress[] = [];
    await parseDocument(buffer, {
      onProgress: (event) => progress.push(event),
      ocr: { enabled: true, pageCap: 1, provider: {
        async recognize(request) {
          inputPath = request.imagePath;
          return { words: [] };
        },
      } },
    });
    assert.ok(inputPath);
    assert.deepEqual(progress.filter((e) => e.phase === 'ocr'), [
      { phase: 'ocr', page: 1, completed: 1, total: 1 },
    ]);
  });
  it('emits structured.pages and pageCount 1:1 with source PDF (including blank pages) for both path and Buffer', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-pdf-pages-'));
    try {
      const pdfPath = path.join(dir, 'multipage.pdf');
      const pdfBuf = await createMultiPagePdf(pdfPath);

      for (const input of [pdfPath, pdfBuf] as const) {
        const res = await parseDocument(input, { output: 'structured', ocr: false });
        assert.equal(res.format, 'pdf');
        assert.equal(res.metadata?.pageCount, 3);
        assert.equal(res.metadata?.title, 'Multi-Page Audit Report');
        assert.equal(res.metadata?.author, 'Parser Test Suite');

        const structured = res.structured as PdfStructured;
        assert.equal(structured.format, 'pdf');
        assert.equal(structured.pageCount, 3);
        assert.equal(structured.pages.length, 3);

        // Page 1
        assert.equal(structured.pages[0].page, 1);
        assert.equal(structured.pages[0].status, 'text');
        assert.match(structured.pages[0].text, /Executive Summary/);
        assert.match(structured.pages[0].text, /First page paragraph/);
        assert.ok(structured.pages[0].blocks.length > 0);
        assert.ok(structured.pages[0].paragraphs.length > 0);

        // Page 2 (blank) keeps 1:1 page number alignment
        assert.equal(structured.pages[1].page, 2);
        assert.equal(structured.pages[1].status, 'empty');
        assert.equal(structured.pages[1].text, '');
        assert.deepEqual(structured.pages[1].blocks, []);
        assert.deepEqual(structured.pages[1].paragraphs, []);

        // Page 3 (English + Cyrillic)
        assert.equal(structured.pages[2].page, 3);
        assert.equal(structured.pages[2].status, 'text');
        assert.match(structured.pages[2].text, /Third page conclusion/);
        assert.match(structured.pages[2].text, /Привет мир/);
        assert.ok(structured.pages[2].blocks.length > 0);

        // Backwards-compatible top-level blocks and paragraphs still populated
        assert.ok(structured.blocks.length >= 2);
        assert.ok(structured.paragraphs.length >= 2);
      }
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('does not merge trailing hyphens across page boundaries while still joining same-page hyphens', () => {
    const lines: PdfLine[] = [
      makeLine('Same-page docu-', 700, 1),
      makeLine('ment stays joined.', 686, 1),
      makeLine('End of page one hyper-', 100, 1),
      makeLine('link on page two.', 700, 2),
    ];
    const result = linesToBlocks(lines);
    const p1 = result.blocksByPage.get(1) ?? [];
    const p2 = result.blocksByPage.get(2) ?? [];
    assert.ok(p1.length >= 1);
    assert.ok(p2.length >= 1);
    const p1Text = JSON.stringify(p1);
    const p2Text = JSON.stringify(p2);
    assert.match(p1Text, /document stays joined/);
    assert.match(p1Text, /hyper-/);
    assert.match(p2Text, /link on page two/);
    assert.doesNotMatch(p1Text, /hyperlink/);
  });

  it('preserves blocksByPage alignment after dropping repeated headers across three pages', () => {
    const lines: PdfLine[] = [
      makeLine('CONFIDENTIAL HEADER', 780, 1),
      makeLine('Body on page one.', 700, 1),
      makeLine('CONFIDENTIAL HEADER', 780, 2),
      makeLine('Body on page two.', 700, 2),
      makeLine('CONFIDENTIAL HEADER', 780, 3),
      makeLine('Body on page three.', 700, 3),
    ];
    const result = linesToBlocks(lines);
    assert.equal(result.blocksByPage.size, 3);
    assert.match(JSON.stringify(result.blocksByPage.get(1)), /Body on page one/);
    assert.match(JSON.stringify(result.blocksByPage.get(2)), /Body on page two/);
    assert.match(JSON.stringify(result.blocksByPage.get(3)), /Body on page three/);
    assert.doesNotMatch(JSON.stringify(result.blocks), /CONFIDENTIAL HEADER/);
  });

  it('emits PDF_TABLE_HEURISTIC warning in English', () => {
    const lines: PdfLine[] = [
      makeLine('ColA ColB ColC', 700, 1, 10, [100, 200]),
      makeLine('Val1 Val2 Val3', 685, 1, 10, [100, 200]),
      makeLine('Val4 Val5 Val6', 670, 1, 10, [100, 200]),
    ];
    const result = linesToBlocks(lines);
    const warn = result.warnings.find((w) => w.code === 'PDF_TABLE_HEURISTIC');
    assert.ok(warn, 'expected PDF_TABLE_HEURISTIC warning');
    assert.doesNotMatch(warn.message, /[\u0400-\u04FF]/);
    assert.match(warn.message, /PDF tables/i);
  });

  it('classifies all seven PdfPage statuses accurately (text, ocr, empty, image_only, graphics_only, no_text, error)', () => {
    assert.equal(
      classifyPdfPageStatus({ hasText: true, ocrUsed: false, hasImage: false }),
      'text'
    );
    assert.equal(
      classifyPdfPageStatus({ hasText: true, ocrUsed: true, hasImage: true }),
      'ocr'
    );
    assert.equal(
      classifyPdfPageStatus({ hasText: false, ocrUsed: false, hasImage: false }),
      'empty'
    );
    assert.equal(
      classifyPdfPageStatus({ hasText: false, ocrUsed: false, hasImage: true }),
      'image_only'
    );
    assert.equal(
      classifyPdfPageStatus({ hasText: false, ocrUsed: true, hasImage: true }),
      'image_only'
    );
    assert.equal(
      classifyPdfPageStatus({ hasText: false, ocrUsed: false, hasImage: false, hasGraphics: true }),
      'graphics_only'
    );
    assert.equal(
      classifyPdfPageStatus({ hasText: false, ocrUsed: false, hasImage: false, opListFailed: true }),
      'no_text'
    );
    assert.equal(
      classifyPdfPageStatus({ hasText: false, ocrUsed: false, hasImage: false, error: 'corrupt stream' }),
      'error'
    );
  });

  it('distinguishes vector graphics-only PDF page (graphics_only) from truly blank page (empty)', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-pdf-vec-'));
    try {
      const pdfPath = path.join(dir, 'vector-and-blank.pdf');
      const doc = new jsPDF({ unit: 'pt', format: 'a4' });
      // Page 1: vector drawing only (filled rectangle, no text, no raster image)
      doc.setFillColor(40, 120, 200);
      doc.rect(40, 40, 220, 140, 'F');
      // Page 2: truly blank
      doc.addPage();
      await writeFile(pdfPath, Buffer.from(doc.output('arraybuffer')));

      const res = await parseDocument(pdfPath, { output: 'structured', ocr: false });
      const structured = res.structured as PdfStructured;
      assert.equal(structured.pageCount, 2);
      assert.equal(structured.pages[0].status, 'graphics_only');
      assert.equal(structured.pages[0].text, '');
      assert.equal(structured.pages[1].status, 'empty');
      assert.equal(structured.pages[1].text, '');
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('3-page PDF regression: page 1 trailing hyphen, page 2 blank, page 3 new text stays aligned with no cross-page merge', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-pdf-3page-'));
    try {
      const pdfPath = path.join(dir, 'three-pages.pdf');
      const doc = new jsPDF({ unit: 'pt', format: 'a4' });
      doc.setFontSize(12);
      doc.text('Opening line ending with docu-', 48, 80);
      doc.addPage(); // Page 2: blank
      doc.addPage();
      doc.text('ment continuation on page three.', 48, 80);
      await writeFile(pdfPath, Buffer.from(doc.output('arraybuffer')));

      const res = await parseDocument(pdfPath, { output: 'structured', ocr: false });
      const structured = res.structured as PdfStructured;
      assert.equal(structured.pageCount, 3);
      assert.equal(structured.pages.length, 3);

      assert.equal(structured.pages[0].status, 'text');
      assert.match(structured.pages[0].text, /docu-/);
      assert.doesNotMatch(structured.pages[0].text, /document/);

      assert.equal(structured.pages[1].status, 'empty');
      assert.equal(structured.pages[1].text, '');

      assert.equal(structured.pages[2].status, 'text');
      assert.match(structured.pages[2].text, /ment continuation on page three/);

      // Backwards-compatible top-level paragraphs/blocks preserved
      assert.ok(structured.blocks.length >= 2);
      assert.ok(structured.paragraphs.length >= 2);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('marks image-only PDF page as image_only when OCR is off, and ocr when OCR recognizes it', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-pdf-img-'));
    try {
      const pdfPath = path.join(dir, 'image-only.pdf');
      const doc = new jsPDF({ unit: 'pt', format: 'a4' });
      const pngDataUrl = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8/5+hHgAHggJ/PchI7wAAAABJRU5ErkJggg==';
      doc.addImage(pngDataUrl, 'PNG', 50, 50, 200, 120);
      await writeFile(pdfPath, Buffer.from(doc.output('arraybuffer')));

      // Without OCR -> image_only
      const noOcr = await parseDocument(pdfPath, { output: 'structured', ocr: false });
      const sNoOcr = noOcr.structured as PdfStructured;
      assert.equal(sNoOcr.pageCount, 1);
      assert.equal(sNoOcr.pages[0].status, 'image_only');
      assert.equal(sNoOcr.pages[0].text, '');
      assert.equal(sNoOcr.pages[0].ocrUsed, undefined);

      // With custom OCR provider -> status: 'ocr' and ocrUsed: true
      const withProvider = await parseDocument(pdfPath, {
        output: 'structured',
        ocr: {
          enabled: 'auto',
          provider: {
            async recognize(req) {
              return {
                words: [
                  { text: 'Recognized', x: 20, y: 100, width: 80, height: 12, page: req.page },
                  { text: 'scan', x: 110, y: 100, width: 40, height: 12, page: req.page },
                ],
              };
            },
          },
        },
      });
      const sOcr = withProvider.structured as PdfStructured;
      assert.equal(sOcr.pages[0].status, 'ocr');
      assert.equal(sOcr.pages[0].ocrUsed, true);
      assert.match(sOcr.pages[0].text, /Recognized scan/);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('live Tesseract OCR populates structured.pages with status ocr and ocrUsed true when runtime is available', async (t) => {
    const runtime = resolveOcrRuntime({});
    const probe = runtime ? spawnSync(runtime.bin, ['--version'], { stdio: 'ignore' }) : null;
    if (!runtime || !probe || probe.status !== 0) {
      t.skip('Tesseract runtime not available (set ADP_OCR_ROOT or ADP_TESSERACT)');
      return;
    }
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-pdf-live-ocr-'));
    try {
      const pdfPath = path.join(dir, 'live-ocr.pdf');
      const doc = new jsPDF({ unit: 'pt', format: 'a4' });
      doc.setFontSize(20);
      doc.text('OCR STATUS VERIFICATION 42', 60, 100);
      await writeFile(pdfPath, Buffer.from(doc.output('arraybuffer')));

      // Force OCR on page 1 via enabled: true
      const res = await parseDocument(pdfPath, {
        output: 'structured',
        ocr: { enabled: true, languages: ['eng'] },
      });
      const structured = res.structured as PdfStructured;
      assert.equal(structured.pageCount, 1);
      assert.equal(structured.pages[0].status, 'ocr');
      assert.equal(structured.pages[0].ocrUsed, true);
      assert.match(structured.pages[0].text, /OCR STATUS VERIFICATION 42/);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
