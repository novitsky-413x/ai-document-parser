import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import os from 'node:os';
import path from 'node:path';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { jsPDF } from 'jspdf';
import { chunkText } from '../../src/convert/emit.js';
import {
  chunkDocument,
  parseDocument,
  writeDocument,
  type DocumentChunk,
} from '../../src/index.js';

describe('Provenance-aware chunks and DocumentAst parity', () => {
  it('keeps UTF-16 surrogate pairs intact at both chunk boundaries', () => {
    const texts = (text: string, maxChars: number, overlap: number) =>
      chunkDocument({ format: 'md', text, charCount: text.length }, { maxChars, overlap })
        .map((chunk) => chunk.text);
    const emoji = '\u{1F600}';

    assert.deepEqual(texts('A' + emoji + 'B', 2, 0), ['A', emoji, 'B']);
    assert.deepEqual(texts('A' + emoji + 'B', 3, 1), ['A' + emoji, 'B']);
    assert.deepEqual(texts(emoji + emoji + 'B', 1, 0), [emoji, emoji, 'B']);
    assert.deepEqual(texts('AB' + emoji + 'CD', 4, 2), ['AB' + emoji, emoji + 'CD', 'CD']);
    assert.deepEqual(texts('ABCDE', 3, 1), ['ABC', 'CDE', 'E']);
  });

  it('chunks multi-page PDF with page provenance and respects custom chunk options', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-chunks-pdf-'));
    try {
      const pdfPath = path.join(dir, 'pages.pdf');
      const doc = new jsPDF({ unit: 'pt', format: 'a4' });
      doc.setFontSize(12);
      doc.text('Alpha paragraph on page one '.repeat(10), 40, 80, { maxWidth: 500 });
      doc.addPage(); // blank page 2
      doc.addPage();
      doc.text('Omega paragraph on page three '.repeat(10), 40, 80, { maxWidth: 500 });
      await writeFile(pdfPath, Buffer.from(doc.output('arraybuffer')));

      const res = await parseDocument(pdfPath, {
        output: 'chunks',
        ocr: false,
        chunk: { maxChars: 120, overlap: 20 },
      });
      // Backwards-compatible string[] chunks + JSON text
      assert.ok(Array.isArray(res.chunks) && res.chunks.length >= 4);
      assert.ok(res.chunks.every((s) => typeof s === 'string' && s.length > 0 && s.length <= 120));
      assert.deepEqual(JSON.parse(res.text), res.chunks);

      // Provenance-aware richChunks
      const rich = res.richChunks as DocumentChunk[];
      assert.ok(rich.length >= 2);
      rich.forEach((c, idx) => {
        assert.equal(c.index, idx);
        assert.ok(c.text.length > 0 && c.text.length <= 120);
        assert.ok(c.page === 1 || c.page === 3, `unexpected page ${c.page}`);
      });
      assert.ok(rich.some((c) => c.page === 1));
      assert.ok(rich.some((c) => c.page === 3));
      assert.ok(!rich.some((c) => c.page === 2));

      // chunkDocument() works on already-parsed structured & text results
      const structuredRes = await parseDocument(pdfPath, { output: 'structured', ocr: false });
      const fromStructured = chunkDocument(structuredRes, { maxChars: 120, overlap: 20 });
      assert.equal(fromStructured.length, rich.length);
      assert.equal(fromStructured[0].page, 1);

      const textRes = await parseDocument(pdfPath, { output: 'text', ocr: false });
      const fromText = chunkDocument(textRes, { maxChars: 120, overlap: 20 });
      assert.ok(fromText.length >= 2);
      assert.equal(fromText[0].index, 0);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('produces sheet, slide, and chapter provenance for XLSX, PPTX, and EPUB chunks + metadata', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-chunks-multi-'));
    try {
      const xlsxPath = path.join(dir, 'book.xlsx');
      await writeDocument(xlsxPath, {
        type: 'xlsx',
        sheets: {
          Summary: [
            ['Metric', 'Value'],
            ['Revenue', 125000],
          ],
          Metrics: [
            ['Region', 'Score'],
            ['EMEA', 98],
          ],
        },
      });
      const xlsxChunks = await parseDocument(xlsxPath, { output: 'chunks' });
      assert.deepEqual(xlsxChunks.metadata?.sheetNames, ['Summary', 'Metrics']);
      assert.ok(xlsxChunks.richChunks?.some((c) => c.sheet === 'Summary' && /Revenue/.test(c.text)));
      assert.ok(xlsxChunks.richChunks?.some((c) => c.sheet === 'Metrics' && /EMEA/.test(c.text)));

      const pptxPath = path.join(dir, 'deck.pptx');
      await writeDocument(pptxPath, {
        type: 'pptx',
        format: 'markdown',
        content: '# Slide One\n\nFirst slide body.\n\n# Slide Two\n\nSecond slide body.',
      });
      const pptxChunks = await parseDocument(pptxPath, { output: 'chunks' });
      assert.equal(pptxChunks.metadata?.slideCount, 2);
      assert.ok(pptxChunks.richChunks?.some((c) => c.slide === 1));
      assert.ok(pptxChunks.richChunks?.some((c) => c.slide === 2));

      const epubPath = path.join(dir, 'book.epub');
      await writeDocument(epubPath, {
        type: 'epub',
        title: 'Two Chapters',
        format: 'markdown',
        content: '# Chapter One\n\nOpening paragraph.\n\n# Chapter Two\n\nClosing paragraph.',
      });
      const epubChunks = await parseDocument(epubPath, { output: 'chunks' });
      assert.equal(epubChunks.metadata?.chapterCount, 2);
      assert.ok(epubChunks.richChunks?.some((c) => c.heading === 'Chapter One'));
      assert.ok(epubChunks.richChunks?.some((c) => c.heading === 'Chapter Two'));
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('returns populated DocumentAst across xlsx, pptx, csv, pdf, docx, and md', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-ast-parity-'));
    try {
      const xlsxPath = path.join(dir, 'data.xlsx');
      await writeDocument(xlsxPath, {
        type: 'xlsx',
        sheets: { SheetA: [['K', 'V'], ['a', 1]] },
      });
      const xlsxAst = await parseDocument(xlsxPath, { output: 'ast' });
      assert.equal(xlsxAst.ast?.type, 'workbook');
      assert.equal(xlsxAst.ast?.format, 'xlsx');
      assert.equal((xlsxAst.ast as { sheets: unknown[] }).sheets.length, 1);

      const pptxPath = path.join(dir, 'slides.pptx');
      await writeDocument(pptxPath, {
        type: 'pptx',
        format: 'markdown',
        content: '# Intro\n\nHello world',
      });
      const pptxAst = await parseDocument(pptxPath, { output: 'ast' });
      assert.equal(pptxAst.ast?.type, 'presentation');
      assert.equal(pptxAst.ast?.format, 'pptx');
      assert.ok((pptxAst.ast as { slides: unknown[] }).slides.length >= 1);

      const csvAst = await parseDocument('a,b\n1,2\n', { output: 'ast', format: 'csv' });
      assert.equal(csvAst.ast?.type, 'flow');
      assert.equal(csvAst.ast?.format, 'csv');
      assert.equal((csvAst.ast as { blocks: unknown[] }).blocks.length, 1);

      const pdfPath = path.join(dir, 'one.pdf');
      await writeDocument(pdfPath, { type: 'pdf', content: 'PDF AST body line' });
      const pdfAst = await parseDocument(pdfPath, { output: 'ast', ocr: false });
      assert.equal(pdfAst.ast?.type, 'flow');
      assert.ok((pdfAst.ast as { blocks: unknown[] }).blocks.length >= 1);

      const docxPath = path.join(dir, 'doc.docx');
      await writeDocument(docxPath, { type: 'docx', format: 'markdown', content: '# Hi\n\nBody' });
      const docxAst = await parseDocument(docxPath, { output: 'ast' });
      assert.equal(docxAst.ast?.type, 'flow');
      assert.ok((docxAst.ast as { blocks: unknown[] }).blocks.length >= 2);

      const mdAst = await parseDocument('# Heading\n\nParagraph', { output: 'ast', format: 'md' });
      assert.equal(mdAst.ast?.type, 'flow');
      assert.ok((mdAst.ast as { blocks: unknown[] }).blocks.length >= 2);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('keeps legacy flat-text chunks for multi-sheet XLSX while richChunks split per sheet', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-chunks-xlsx-flat-'));
    try {
      const xlsxPath = path.join(dir, 'two-sheets.xlsx');
      await writeDocument(xlsxPath, {
        type: 'xlsx',
        sheets: {
          Alpha: [['Key', 'Value'], ['one', 1], ['two', 2]],
          Beta: [['Region', 'Score'], ['EMEA', 98], ['APAC', 87]],
        },
      });
      const opts = { maxChars: 30, overlap: 5 };
      const textRes = await parseDocument(xlsxPath, { output: 'text' });
      const res = await parseDocument(xlsxPath, { output: 'chunks', chunk: opts });
      assert.deepEqual(res.chunks, chunkText(textRes.text, undefined, opts.maxChars, opts.overlap));
      assert.deepEqual(JSON.parse(res.text), res.chunks);
      const rich = res.richChunks as DocumentChunk[];
      assert.ok(rich.some((c) => c.sheet === 'Alpha'));
      assert.ok(rich.some((c) => c.sheet === 'Beta'));
      assert.ok(rich.every((c) => c.sheet === 'Alpha' || c.sheet === 'Beta'));
      assert.ok(!rich.some((c) => /Alpha/.test(c.text) && /EMEA/.test(c.text)));
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('maintains parity between output: chunks and chunkDocument(structured) for CSV rows and paragraph-only structured results', async () => {
    const csvInput = 'Name,City\nAda,London\nGrace,New York\n';
    const csvChunksRes = await parseDocument(csvInput, {
      inputType: 'text',
      format: 'csv',
      output: 'chunks',
    });
    const csvStructRes = await parseDocument(csvInput, {
      inputType: 'text',
      format: 'csv',
      output: 'structured',
    });
    const csvFromStruct = chunkDocument(csvStructRes).map((c) => c.text);
    assert.deepEqual(csvFromStruct, csvChunksRes.richChunks?.map((c) => c.text));
    assert.deepEqual(csvFromStruct, csvChunksRes.chunks);
    assert.doesNotMatch(csvFromStruct[0], /^\{/); // never JSON-wrapped

    // Paragraph-only structured result (e.g. LegacyDocStructured)
    const legacyStructured = {
      format: 'doc',
      text: JSON.stringify({
        format: 'doc',
        paragraphs: ['First legacy paragraph.', 'Second legacy paragraph.'],
        source: 'ai-document-parser-doc-binary',
      }),
      charCount: 120,
      structured: {
        format: 'doc' as const,
        paragraphs: ['First legacy paragraph.', 'Second legacy paragraph.'],
        source: 'ai-document-parser-doc-binary' as const,
      },
    };
    const docChunks = chunkDocument(legacyStructured).map((c) => c.text);
    assert.deepEqual(docChunks, ['First legacy paragraph.\n\nSecond legacy paragraph.']);
    assert.doesNotMatch(docChunks[0], /^\{/);
  });
});
