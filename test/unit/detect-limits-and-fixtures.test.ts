import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import os from 'node:os';
import path from 'node:path';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { jsPDF } from 'jspdf';
import {
  DEFAULT_LIMITS,
  DocumentError,
  detectFormat,
  parseDocument,
  writeDocument,
  type CsvStructured,
  type HtmlStructured,
} from '../../src/index.js';

describe('detectFormat, format hints, resource limits, fixtures, and CLI', () => {
  it('detects format for paths, Buffer, Uint8Array, ArrayBuffer, and empty buffers', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-detect-'));
    try {
      assert.equal(await detectFormat('nonexistent-report.docx'), 'docx');
      assert.equal(await detectFormat('deck.pptx'), 'pptx');
      assert.equal(await detectFormat(Buffer.alloc(0)), 'unknown');

      const docxPath = path.join(dir, 'sample.docx');
      await writeDocument(docxPath, { type: 'docx', content: 'Hello' });
      const docxBuf = await readFile(docxPath);
      assert.equal(await detectFormat(docxPath), 'docx');
      assert.equal(await detectFormat(docxBuf), 'docx');
      assert.equal(await detectFormat(new Uint8Array(docxBuf)), 'docx');
      const ab = docxBuf.buffer.slice(docxBuf.byteOffset, docxBuf.byteOffset + docxBuf.byteLength);
      assert.equal(await detectFormat(ab), 'docx');

      const pdfPath = path.join(dir, 'sample.pdf');
      await writeDocument(pdfPath, { type: 'pdf', content: 'Hello PDF' });
      const pdfBuf = await readFile(pdfPath);
      assert.equal(await detectFormat(pdfBuf), 'pdf');

      const xlsxPath = path.join(dir, 'sample.xlsx');
      await writeDocument(xlsxPath, { type: 'xlsx', sheets: { S1: [['A'], ['1']] } });
      const xlsxBuf = await readFile(xlsxPath);
      assert.equal(await detectFormat(xlsxBuf), 'xlsx');
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('honors ParseOptions.format hint for extensionless buffers and raw strings', async () => {
    const rawCsv = Buffer.from('col1,col2\nval1,val2\n', 'utf8');
    const res = await parseDocument(rawCsv, { format: 'csv', output: 'structured' });
    assert.equal(res.format, 'csv');
    const structured = res.structured as CsvStructured;
    assert.deepEqual(structured.rows, [
      ['col1', 'col2'],
      ['val1', 'val2'],
    ]);

    const rawHtml = 'Hello <b>bold</b> world';
    const htmlRes = await parseDocument(rawHtml, { format: 'html', output: 'text' });
    assert.equal(htmlRes.format, 'html');
    assert.match(htmlRes.text, /Hello bold world/);
  });

  it('enforces limits.maxFileBytes on both file paths and Buffer/Uint8Array/ArrayBuffer inputs', async () => {
    assert.ok(DEFAULT_LIMITS.maxFileBytes > 0);
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-limits-'));
    try {
      const mdPath = path.join(dir, 'big.md');
      const payload = '# Heading\n\n' + 'x'.repeat(200);
      await writeFile(mdPath, payload, 'utf8');

      await assert.rejects(
        () => parseDocument(mdPath, { limits: { maxFileBytes: 50 } }),
        (err: unknown) => err instanceof DocumentError && err.code === 'PARSE_FAILED'
      );

      const buf = Buffer.from(payload, 'utf8');
      await assert.rejects(
        () => parseDocument(buf, { format: 'md', limits: { maxFileBytes: 50 } }),
        (err: unknown) => err instanceof DocumentError && err.code === 'PARSE_FAILED'
      );

      const u8 = new Uint8Array(buf);
      await assert.rejects(
        () => parseDocument(u8, { format: 'md', limits: { maxFileBytes: 50 } }),
        (err: unknown) => err instanceof DocumentError && err.code === 'PARSE_FAILED'
      );

      const pdfPath = path.join(dir, 'two.pdf');
      const doc = new jsPDF();
      doc.text('Page 1', 20, 20);
      doc.addPage();
      doc.text('Page 2', 20, 20);
      await writeFile(pdfPath, Buffer.from(doc.output('arraybuffer')));

      await assert.rejects(
        () => parseDocument(pdfPath, { ocr: false, limits: { maxPdfPages: 1 } }),
        (err: unknown) => err instanceof DocumentError && err.code === 'PARSE_FAILED'
      );

      // XLSX 2x2 fails with maxSpreadsheetCells: 1, passes with higher limit
      const xlsxPath = path.join(dir, 'grid.xlsx');
      await writeDocument(xlsxPath, {
        type: 'xlsx',
        sheets: { S1: [['A', 'B'], [1, 2]] },
      });
      await assert.rejects(
        () => parseDocument(xlsxPath, { limits: { maxSpreadsheetCells: 1 } }),
        (err: unknown) => err instanceof DocumentError && err.code === 'PARSE_FAILED'
      );
      const xlsxOk = await parseDocument(xlsxPath, { limits: { maxSpreadsheetCells: 10 } });
      assert.equal(xlsxOk.format, 'xlsx');

      // DOCX fails with maxZipEntries: 1 (path and Buffer)
      const docxPath = path.join(dir, 'entries.docx');
      await writeDocument(docxPath, { type: 'docx', content: 'Hello zip limits' });
      const docxBuf = await readFile(docxPath);
      await assert.rejects(
        () => parseDocument(docxPath, { limits: { maxZipEntries: 1 } }),
        (err: unknown) => err instanceof DocumentError && err.code === 'PARSE_FAILED'
      );
      await assert.rejects(
        () => parseDocument(docxBuf, { limits: { maxZipEntries: 1 } }),
        (err: unknown) => err instanceof DocumentError && err.code === 'PARSE_FAILED'
      );

      // Raw string inputs enforce UTF-8 byte length against maxFileBytes
      await assert.rejects(
        () =>
          parseDocument('Привет мир — строка длиннее 16 байт', {
            inputType: 'text',
            format: 'md',
            limits: { maxFileBytes: 16 },
          }),
        (err: unknown) => err instanceof DocumentError && err.code === 'PARSE_FAILED'
      );
      await assert.rejects(
        () =>
          parseDocument('# Line 1\n\n' + 'a'.repeat(80), {
            limits: { maxFileBytes: 20 },
          }),
        (err: unknown) => err instanceof DocumentError && err.code === 'PARSE_FAILED'
      );
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('honors inputType auto, path, and text for string inputs', async () => {
    // auto: missing file throws FILE_NOT_FOUND
    await assert.rejects(
      () => parseDocument('definitely-missing-file.md'),
      (err: unknown) => err instanceof DocumentError && err.code === 'FILE_NOT_FOUND'
    );

    // path: even markdown-like string is forced as a filesystem path -> FILE_NOT_FOUND
    await assert.rejects(
      () => parseDocument('# Title', { inputType: 'path' }),
      (err: unknown) => err instanceof DocumentError && err.code === 'FILE_NOT_FOUND'
    );

    // text: single-line markdown & CSV never touch disk
    const mdRes = await parseDocument('# Single Line Title', { inputType: 'text' });
    assert.equal(mdRes.format, 'md');
    assert.match(mdRes.text, /Single Line Title/);

    const csvRes = await parseDocument('a,b', {
      inputType: 'text',
      format: 'csv',
      output: 'structured',
    });
    assert.equal(csvRes.format, 'csv');
    assert.deepEqual((csvRes.structured as CsvStructured).rows, [['a', 'b']]);

    assert.equal(await detectFormat('a,b,c', { inputType: 'text' }), 'csv');
  });

  it('handles corrupt, truncated, and 0-byte binary inputs with DocumentError', async () => {
    await assert.rejects(
      () => parseDocument(Buffer.alloc(0), { format: 'pdf', ocr: false }),
      (err: unknown) => err instanceof DocumentError && err.code === 'PARSE_FAILED'
    );
    await assert.rejects(
      () => parseDocument(Buffer.from('PK\x03\x04truncated-zip'), { format: 'docx' }),
      (err: unknown) => err instanceof DocumentError && err.code === 'PARSE_FAILED'
    );
  });

  it('parses static CSV and HTML edge-case fixtures accurately', async () => {
    const csvPath = path.resolve(process.cwd(), 'test/fixtures/csv-edge-cases.csv');
    const csvRes = await parseDocument(csvPath, { output: 'structured' });
    assert.equal(csvRes.format, 'csv');
    const csv = csvRes.structured as CsvStructured;
    assert.equal(csv.rows[0][0], 'Name'); // UTF-8 BOM stripped
    assert.equal(csv.rows[1][0], 'Alice "A." Smith');
    assert.equal(csv.rows[1][1], 'Line one\nLine two with; semicolon');
    assert.equal(csv.rows[1][2], 'alpha;beta');
    assert.equal(csv.rows[2][0], 'Иван Петров');
    assert.match(csv.rows[2][1], /проверка кириллицы/);

    const htmlPath = path.resolve(process.cwd(), 'test/fixtures/html-edge-cases.html');
    const htmlRes = await parseDocument(htmlPath, { output: 'structured' });
    assert.equal(htmlRes.format, 'html');
    const html = htmlRes.structured as HtmlStructured;
    assert.ok(html.blocks.some((b) => b.type === 'heading'));
    assert.ok(html.blocks.some((b) => b.type === 'table'));
    const joined = html.paragraphs.join('\n');
    assert.match(joined, /Report & Summary/);
    assert.match(joined, /<tags>/);
    assert.match(joined, /Кириллица/);
  });

  it('CLI smoke test parses multi-page PDF structured output and Markdown chunks', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-cli-'));
    try {
      const cliPath = path.resolve(process.cwd(), 'dist/cli.js');
      const pdfPath = path.join(dir, 'cli-multi.pdf');
      const doc = new jsPDF();
      doc.text('CLI page one text', 20, 30);
      doc.addPage();
      doc.text('CLI page two text', 20, 30);
      await writeFile(pdfPath, Buffer.from(doc.output('arraybuffer')));

      const stdout = execFileSync(
        process.execPath,
        [cliPath, 'read', pdfPath, '--output', 'structured', '--no-ocr'],
        { encoding: 'utf8' }
      );
      const parsed = JSON.parse(stdout) as { pageCount: number; pages: Array<{ page: number; text: string }> };
      assert.equal(parsed.pageCount, 2);
      assert.equal(parsed.pages.length, 2);
      assert.match(parsed.pages[0].text, /CLI page one/);
      assert.match(parsed.pages[1].text, /CLI page two/);

      const mdPath = path.join(dir, 'notes.md');
      await writeFile(mdPath, '# Section A\n\nBody text for CLI chunks.', 'utf8');
      const chunksOut = execFileSync(
        process.execPath,
        [cliPath, 'read', mdPath, '--output', 'chunks'],
        { encoding: 'utf8' }
      );
      const chunks = JSON.parse(chunksOut) as string[];
      assert.ok(chunks.length >= 1);
      assert.equal(typeof chunks[0], 'string');
      assert.match(chunks[0], /Section A/);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
