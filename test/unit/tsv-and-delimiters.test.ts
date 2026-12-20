import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import os from 'node:os';
import path from 'node:path';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import {
  chunkDocument,
  convertDocument,
  detectDelimiter,
  detectFormat,
  getCapabilities,
  parseDocument,
  type CsvStructured,
  type TsvStructured,
} from '../../src/index.js';
import { parseEml } from '../../src/parse/eml.js';

describe('TSV format and CSV/TSV delimiter autodetect', () => {
  it('detects .tsv files and tab-separated text heuristics without breaking CSV or Markdown', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-tsv-'));
    try {
      const tsvFile = path.join(dir, 'metrics.tsv');
      await writeFile(tsvFile, 'Name\tRole\tScore\nAda\tLead\t98\nGrace\tArchitect\t99\n', 'utf8');
      assert.equal(await detectFormat(tsvFile), 'tsv');

      assert.equal(
        await detectFormat('ColA\tColB\tColC\n1\t2\t3\n', { inputType: 'text' }),
        'tsv'
      );
      assert.equal(
        await detectFormat('ColA,ColB,ColC\n1,2,3\n', { inputType: 'text' }),
        'csv'
      );
      // Tab-indented Markdown code block must not be misclassified as TSV
      assert.equal(
        await detectFormat('# Heading\n\n\tconst x = 1;\n\tconst y = 2;\n', { inputType: 'text' }),
        'md'
      );
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('autodetects comma, semicolon, and tab delimiters with safe fallbacks', async () => {
    assert.equal(detectDelimiter('a,b,c\n1,2,3\n', ','), ',');
    assert.equal(detectDelimiter('a;b;c\n1;2;3\n', ','), ';');
    assert.equal(detectDelimiter('a\tb\tc\n1\t2\t3\n', '\t'), '\t');
    assert.equal(detectDelimiter('singleColumn\nvalueOnly\n', ','), ',');
    assert.equal(detectDelimiter('singleColumn\nvalueOnly\n', '\t'), '\t');

    const semiCsv = await parseDocument('City;Country;Pop\nMoscow;RU;13000000\nParis;FR;2100000\n', {
      format: 'csv',
      inputType: 'text',
      output: 'structured',
    });
    const structured = semiCsv.structured as CsvStructured;
    assert.equal(structured.delimiter, ';');
    assert.deepEqual(structured.rows, [
      ['City', 'Country', 'Pop'],
      ['Moscow', 'RU', '13000000'],
      ['Paris', 'FR', '2100000'],
    ]);
  });

  it('supports TSV across text, structured, ast, chunks, chunkDocument, conversion, and ResourceLimits', async () => {
    const raw = 'Item\tQty\tPrice\nWidget\t4\t12.50\nGadget\t2\t30.00\n';

    const structuredRes = await parseDocument(raw, {
      format: 'tsv',
      inputType: 'text',
      output: 'structured',
    });
    assert.equal(structuredRes.format, 'tsv');
    const structured = structuredRes.structured as TsvStructured;
    assert.equal(structured.delimiter, '\t');
    assert.deepEqual(structured.rows, [
      ['Item', 'Qty', 'Price'],
      ['Widget', '4', '12.50'],
      ['Gadget', '2', '30.00'],
    ]);

    const astRes = await parseDocument(raw, {
      format: 'tsv',
      inputType: 'text',
      output: 'ast',
    });
    assert.equal(astRes.ast?.type, 'flow');

    const chunksRes = await parseDocument(raw, {
      format: 'tsv',
      inputType: 'text',
      output: 'chunks',
    });
    assert.deepEqual(chunksRes.richChunks, chunkDocument(structuredRes));
    assert.ok((chunksRes.richChunks?.length ?? 0) >= 1);

    const asCsv = await convertDocument(Buffer.from(raw, 'utf8'), 'csv');
    assert.equal(asCsv.format, 'csv');
    assert.match(String(asCsv.value), /Item,Qty,Price/);

    const asMd = await convertDocument(Buffer.from(raw, 'utf8'), 'md');
    assert.equal(asMd.format, 'md');
    assert.match(String(asMd.value), /\| Item \| Qty \| Price \|/);

    await assert.rejects(
      () =>
        parseDocument(raw, {
          format: 'tsv',
          inputType: 'text',
          limits: { maxSpreadsheetCells: 5 },
        }),
      { code: 'PARSE_FAILED' }
    );

    const caps = getCapabilities('tsv');
    assert.equal(caps.length, 1);
    assert.equal(caps[0].format, 'tsv');
    assert.ok(caps[0].convertTo.includes('csv'));
  });

  it('detects semicolons in CSV whose multiline quoted fields contain commas', async () => {
    const raw = 'Name;Note;Qty\r\n"a;b\nhello, world, again";"x, y, z";123\r\nplain;"one, two\nthree, four";7\r\n';
    assert.equal(detectDelimiter(raw, ','), ';');
    const res = await parseDocument(raw, { format: 'csv', inputType: 'text', output: 'structured' });
    const s = res.structured as CsvStructured;
    assert.equal(s.delimiter, ';');
    assert.deepEqual(s.rows, [
      ['Name', 'Note', 'Qty'],
      ['a;b\nhello, world, again', 'x, y, z', '123'],
      ['plain', 'one, two\nthree, four', '7'],
    ]);
  });

  it('decodes RFC 2231 language-tagged RFC 2047 encoded-words in EML headers', () => {
    const raw =
      'From: sender@example.test\r\n' +
      'Subject: =?ISO-8859-1*en?Q?Caf=E9_Report?=\r\n' +
      '\r\nBody text\r\n';
    const msg = parseEml(Buffer.from(raw, 'latin1'));
    assert.equal(msg.subject, 'Café Report');
  });
});
