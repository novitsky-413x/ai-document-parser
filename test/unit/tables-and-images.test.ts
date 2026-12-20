import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import os from 'node:os';
import path from 'node:path';
import { mkdtemp, rm } from 'node:fs/promises';
import {
  convertDocument,
  extractTables,
  parseDocument,
  writeDocument,
  type EmlStructured,
} from '../../src/index.js';

// 1x1 transparent PNG
const PNG_1X1_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';

describe('Structured table extraction (extractTables)', () => {
  it('extracts tables with headers, rows, caption, toMarkdown(), and toCsv() from HTML and DOCX', async () => {
    const html = `<!doctype html><html><body>
      <table>
        <caption>Quarterly Revenue</caption>
        <thead><tr><th>Quarter</th><th>Revenue</th></tr></thead>
        <tbody><tr><td>Q1</td><td>1200</td></tr><tr><td>Q2</td><td>1500</td></tr></tbody>
      </table>
    </body></html>`;

    const htmlDoc = await parseDocument(html, { format: 'html', inputType: 'text', output: 'structured' });
    const htmlTables = extractTables(htmlDoc);
    assert.equal(htmlTables.length, 1);
    assert.equal(htmlTables[0].caption, 'Quarterly Revenue');
    assert.deepEqual(htmlTables[0].headers, ['Quarter', 'Revenue']);
    assert.deepEqual(htmlTables[0].rows, [['Q1', '1200'], ['Q2', '1500']]);
    assert.match(htmlTables[0].toMarkdown(), /\| Quarter \| Revenue \|/);
    assert.equal(htmlTables[0].toCsv(), 'Quarter,Revenue\nQ1,1200\nQ2,1500');

    const docxConv = await convertDocument(html, 'docx');
    const docxDoc = await parseDocument(docxConv.value as Buffer, { output: 'structured' });
    const docxTables = extractTables(docxDoc);
    assert.equal(docxTables.length, 1);
    assert.deepEqual(docxTables[0].headers, ['Quarter', 'Revenue']);
    assert.deepEqual(docxTables[0].rows, [['Q1', '1200'], ['Q2', '1500']]);
  });

  it('extracts tables from XLSX (with sourceSheet), CSV, TSV, and AST mode', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-tables-'));
    try {
      const xlsxPath = path.join(dir, 'sheets.xlsx');
      await writeDocument(xlsxPath, {
        type: 'xlsx',
        sheets: {
          Sales: [['Region', 'Units'], ['North', 42], ['South', 19]],
          Costs: [['Item', 'USD'], ['Hosting', 300]],
        },
      });
      const xlsxStructured = await parseDocument(xlsxPath, { output: 'structured' });
      const xlsxTables = extractTables(xlsxStructured);
      assert.equal(xlsxTables.length, 2);
      assert.equal(xlsxTables[0].sourceSheet, 'Sales');
      assert.deepEqual(xlsxTables[0].headers, ['Region', 'Units']);
      assert.deepEqual(xlsxTables[0].rows, [['North', '42'], ['South', '19']]);
      assert.equal(xlsxTables[1].sourceSheet, 'Costs');

      const xlsxAst = await parseDocument(xlsxPath, { output: 'ast' });
      const astTables = extractTables(xlsxAst);
      assert.equal(astTables.length, 2);
      assert.equal(astTables[0].sourceSheet, 'Sales');

      const tsvText = await parseDocument('K\tV\nalpha\t1\nbeta\t2\n', {
        format: 'tsv',
        inputType: 'text',
        output: 'text',
      });
      const tsvTables = extractTables(tsvText);
      assert.equal(tsvTables.length, 1);
      assert.deepEqual(tsvTables[0].headers, ['K', 'V']);
      assert.deepEqual(tsvTables[0].rows, [['alpha', '1'], ['beta', '2']]);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});

describe('Structured table extraction from flow AST output', () => {
  it('unwraps AST table cells into text and keeps caption, headerRows, and rich cells', async () => {
    const html = '<table><caption>Budget</caption><thead><tr><th>Month</th><th>Amount</th></tr></thead>' +
      '<tbody><tr><td colspan="1">Jan</td><td style="text-align:right">12</td></tr></tbody></table>';
    const astDoc = await parseDocument(html, { format: 'html', inputType: 'text', output: 'ast' });
    const structDoc = await parseDocument(html, { format: 'html', inputType: 'text', output: 'structured' });
    const [astTable] = extractTables(astDoc);
    const [structTable] = extractTables(structDoc);
    assert.ok(astTable);
    assert.deepEqual(astTable.headers, ['Month', 'Amount']);
    assert.deepEqual(astTable.rows, [['Jan', '12']]);
    assert.equal(astTable.caption, 'Budget');
    assert.doesNotMatch(JSON.stringify(astTable) + astTable.toCsv() + astTable.toMarkdown(), /\[object Object\]/);
    assert.ok(astTable.cells);
    assert.equal(astTable.cells![0][0].text, 'Month');
    assert.equal(astTable.cells![0][0].isHeader, true);
    assert.equal(astTable.cells![1][1].text, '12');
    assert.deepEqual(astTable.cells, structTable.cells);
    assert.equal(astTable.headerRows, structTable.headerRows);
    assert.equal(astTable.toCsv(), structTable.toCsv());
  });
});

describe('Optional embedded image extraction (extractImages)', () => {
  it('defaults to off and extracts inline images from HTML, DOCX, and EML when enabled', async () => {
    const html = `<!doctype html><html><body>
      <p>Diagram below</p>
      <img src="data:image/png;base64,${PNG_1X1_B64}" alt="Pixel" width="1" height="1" />
    </body></html>`;

    // Default: images omitted
    const defaultHtml = await parseDocument(html, { format: 'html', inputType: 'text' });
    assert.equal(defaultHtml.images, undefined);

    // Enabled on HTML
    const htmlWithImages = await parseDocument(html, {
      format: 'html',
      inputType: 'text',
      extractImages: true,
    });
    assert.equal(htmlWithImages.images?.length, 1);
    assert.equal(htmlWithImages.images![0].mediaType, 'image/png');
    assert.equal(htmlWithImages.images![0].alt, 'Pixel');
    assert.equal(htmlWithImages.images![0].width, 1);
    assert.equal(htmlWithImages.images![0].height, 1);
    assert.equal(htmlWithImages.images![0].base64, PNG_1X1_B64);
    assert.ok(htmlWithImages.images![0].byteLength > 0);

    // Enabled on DOCX (round-tripped from HTML with embedded image)
    const docxConv = await convertDocument(html, 'docx');
    const docxDefault = await parseDocument(docxConv.value as Buffer);
    assert.equal(docxDefault.images, undefined);
    const docxWithImages = await parseDocument(docxConv.value as Buffer, {
      extractImages: true,
    });
    assert.ok((docxWithImages.images?.length ?? 0) >= 1);
    assert.equal(docxWithImages.images![0].mediaType, 'image/png');
    assert.match(docxWithImages.images![0].source ?? '', /^word\/media\//);

    // Enabled on EML (extracts image without leaking contentBase64 into attachments when extractAttachments is false)
    const eml = [
      'From: a@example.test',
      'Subject: Inline image',
      'MIME-Version: 1.0',
      'Content-Type: multipart/mixed; boundary="b1"',
      '',
      '--b1',
      'Content-Type: text/plain; charset=utf-8',
      '',
      'Hello with image',
      '--b1',
      'Content-Type: image/png; name="dot.png"',
      'Content-Disposition: inline; filename="dot.png"',
      'Content-ID: <dot1>',
      'Content-Transfer-Encoding: base64',
      '',
      PNG_1X1_B64,
      '--b1--',
      '',
    ].join('\r\n');

    const emlWithImages = await parseDocument(Buffer.from(eml), {
      output: 'structured',
      extractImages: true,
    });
    assert.equal(emlWithImages.images?.length, 1);
    assert.equal(emlWithImages.images![0].id, 'dot1');
    assert.equal(emlWithImages.images![0].mediaType, 'image/png');
    assert.equal(emlWithImages.images![0].base64, PNG_1X1_B64);
    const emlStruct = emlWithImages.structured as EmlStructured;
    assert.equal(emlStruct.attachments[0].contentBase64, undefined);
  });

  it('enforces ResourceLimits.maxFileBytes during image extraction', async () => {
    const html = `<img src="data:image/png;base64,${PNG_1X1_B64}" />`;
    await assert.rejects(
      () =>
        parseDocument(html, {
          format: 'html',
          inputType: 'text',
          extractImages: true,
          limits: { maxFileBytes: 20 },
        }),
      { code: 'PARSE_FAILED' }
    );
  });
});
