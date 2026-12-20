import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import os from 'node:os';
import path from 'node:path';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import {
  chunkDocument,
  parseDocument,
  writeDocument,
  type DocumentChunk,
  type DocumentFormat,
  type DocumentInput,
  type ParseOptions,
} from '../../src/index.js';

interface FormatCase {
  format: DocumentFormat;
  fileName: string;
  isText: boolean;
  expectedAstType: 'flow' | 'workbook' | 'presentation';
  expectedSnippet: RegExp;
  create: (filePath: string) => Promise<void>;
}

const CASES: FormatCase[] = [
  {
    format: 'md',
    fileName: 'sample.md',
    isText: true,
    expectedAstType: 'flow',
    expectedSnippet: /Matrix Markdown/,
    create: async (p) => {
      await writeFile(p, '# Matrix Markdown\n\nContract body paragraph.\n', 'utf8');
    },
  },
  {
    format: 'html',
    fileName: 'sample.html',
    isText: true,
    expectedAstType: 'flow',
    expectedSnippet: /Matrix HTML/,
    create: async (p) => {
      await writeFile(p, '<html><body><h1>Matrix HTML</h1><p>Contract paragraph.</p></body></html>', 'utf8');
    },
  },
  {
    format: 'csv',
    fileName: 'sample.csv',
    isText: true,
    expectedAstType: 'flow',
    expectedSnippet: /Ada/,
    create: async (p) => {
      await writeFile(p, 'Name,City\nAda,London\nGrace,New York\n', 'utf8');
    },
  },
  {
    format: 'pdf',
    fileName: 'sample.pdf',
    isText: false,
    expectedAstType: 'flow',
    expectedSnippet: /Matrix PDF/,
    create: async (p) => {
      await writeDocument(p, { type: 'pdf', content: 'Matrix PDF body line for contract.' });
    },
  },
  {
    format: 'docx',
    fileName: 'sample.docx',
    isText: false,
    expectedAstType: 'flow',
    expectedSnippet: /Matrix DOCX/,
    create: async (p) => {
      await writeDocument(p, {
        type: 'docx',
        format: 'markdown',
        content: '# Matrix DOCX\n\nBody paragraph.',
      });
    },
  },
  {
    format: 'xlsx',
    fileName: 'sample.xlsx',
    isText: false,
    expectedAstType: 'workbook',
    expectedSnippet: /Revenue/,
    create: async (p) => {
      await writeDocument(p, {
        type: 'xlsx',
        sheets: {
          Summary: [
            ['Metric', 'Amount'],
            ['Revenue', 4200],
          ],
        },
      });
    },
  },
  {
    format: 'pptx',
    fileName: 'sample.pptx',
    isText: false,
    expectedAstType: 'presentation',
    expectedSnippet: /Matrix Slide/,
    create: async (p) => {
      await writeDocument(p, {
        type: 'pptx',
        format: 'markdown',
        content: '# Matrix Slide\n\nSlide bullet text.',
      });
    },
  },
  {
    format: 'epub',
    fileName: 'sample.epub',
    isText: false,
    expectedAstType: 'flow',
    expectedSnippet: /Matrix Chapter/,
    create: async (p) => {
      await writeDocument(p, {
        type: 'epub',
        title: 'Matrix Book',
        format: 'markdown',
        content: '# Matrix Chapter\n\nBook paragraph.',
      });
    },
  },
];

describe('Input x Output contract matrix across core formats', () => {
  for (const format of ['csv', 'md', 'html'] as const) {
    it(`returns no chunks for empty ${format} from both output: chunks and chunkDocument(structured)`, async () => {
      for (const input of ['', '   \n  ']) {
        const opts: ParseOptions = { inputType: 'text', format };
        const chunkRes = await parseDocument(input, { ...opts, output: 'chunks' });
        assert.deepEqual(chunkRes.richChunks, []);
        const structRes = await parseDocument(input, { ...opts, output: 'structured' });
        assert.deepEqual(chunkDocument(structRes), []);
      }
    });
  }

  it('returns consistent text, structured, ast, and chunks across path, Buffer, Uint8Array, ArrayBuffer, and inline text', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-matrix-'));
    try {
      for (const spec of CASES) {
        const filePath = path.join(dir, spec.fileName);
        await spec.create(filePath);
        const buf = await readFile(filePath);
        const u8 = new Uint8Array(buf);
        const ab = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);

        const inputs: Array<{ label: string; input: DocumentInput; extra?: ParseOptions }> = [
          { label: 'path', input: filePath },
          { label: 'Buffer', input: buf, extra: spec.isText ? { format: spec.format } : undefined },
          { label: 'Uint8Array', input: u8, extra: spec.isText ? { format: spec.format } : undefined },
          { label: 'ArrayBuffer', input: ab, extra: spec.isText ? { format: spec.format } : undefined },
        ];
        if (spec.isText) {
          inputs.push({
            label: 'inline text',
            input: buf.toString('utf8'),
            extra: { inputType: 'text', format: spec.format },
          });
        }

        for (const variant of inputs) {
          const baseOpts: ParseOptions = { ocr: false, ...variant.extra };
          const tag = `${spec.format} [${variant.label}]`;

          // 1. text
          const textRes = await parseDocument(variant.input, { ...baseOpts, output: 'text' });
          assert.equal(textRes.format, spec.format, `${tag} text format`);
          assert.match(textRes.text, spec.expectedSnippet, `${tag} text content`);
          assert.equal(textRes.charCount, textRes.text.length, `${tag} charCount`);

          // 2. structured
          const structRes = await parseDocument(variant.input, { ...baseOpts, output: 'structured' });
          assert.equal(structRes.format, spec.format, `${tag} structured format`);
          assert.ok(structRes.structured && typeof structRes.structured === 'object', `${tag} structured object`);
          assert.equal(
            (structRes.structured as { format?: string }).format,
            spec.format,
            `${tag} structured.format`
          );

          // 3. ast
          const astRes = await parseDocument(variant.input, { ...baseOpts, output: 'ast' });
          assert.equal(astRes.format, spec.format, `${tag} ast format`);
          assert.equal(astRes.ast?.type, spec.expectedAstType, `${tag} ast.type`);
          if (spec.expectedAstType === 'flow') {
            assert.ok((astRes.ast as { blocks: unknown[] }).blocks.length >= 1, `${tag} ast.blocks`);
          } else if (spec.expectedAstType === 'workbook') {
            assert.ok((astRes.ast as { sheets: unknown[] }).sheets.length >= 1, `${tag} ast.sheets`);
          } else {
            assert.ok((astRes.ast as { slides: unknown[] }).slides.length >= 1, `${tag} ast.slides`);
          }

          // 4. chunks (backwards-compatible string[] + richChunks: DocumentChunk[])
          const chunkRes = await parseDocument(variant.input, { ...baseOpts, output: 'chunks' });
          assert.equal(chunkRes.format, spec.format, `${tag} chunks format`);
          assert.ok(Array.isArray(chunkRes.chunks) && chunkRes.chunks.length >= 1, `${tag} chunks array`);
          assert.ok(
            chunkRes.chunks.every((c) => typeof c === 'string' && c.length > 0),
            `${tag} chunks are non-empty strings`
          );
          assert.deepEqual(JSON.parse(chunkRes.text), chunkRes.chunks, `${tag} JSON.parse(text) === chunks`);
          const rich = chunkRes.richChunks as DocumentChunk[];
          assert.ok(Array.isArray(rich) && rich.length >= 1, `${tag} richChunks non-empty`);
          rich.forEach((rc, idx) => {
            assert.equal(rc.index, idx, `${tag} richChunks[${idx}].index`);
            assert.ok(typeof rc.text === 'string' && rc.text.length > 0, `${tag} richChunks[${idx}].text`);
          });
          assert.match(rich.map((c) => c.text).join('\n'), spec.expectedSnippet, `${tag} richChunks content`);
        }
      }
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
