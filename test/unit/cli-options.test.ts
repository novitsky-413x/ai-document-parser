import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { execFile, spawnSync } from 'node:child_process';
import { promisify } from 'node:util';
import os from 'node:os';
import path from 'node:path';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { writeDocument } from '../../src/index.js';
import { jsPDF } from 'jspdf';

const execFileAsync = promisify(execFile);
const CLI_PATH = path.resolve('dist/cli.js');
const PNG_1X1_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';

async function runCli(args: string[]): Promise<{ stdout: string; stderr: string }> {
  return execFileAsync(process.execPath, [CLI_PATH, ...args], {
    encoding: 'utf8',
    maxBuffer: 8 * 1024 * 1024,
  });
}

describe('CLI flags for agents and backend servers', () => {
  it('supports --help with exit code 0', async () => {
    const { stderr } = await runCli(['--help']);
    assert.match(stderr, /--format/);
    assert.match(stderr, /--input-type/);
    assert.match(stderr, /--rich-chunks/);
    assert.match(stderr, /--metadata/);
    assert.match(stderr, /--json/);
    assert.match(stderr, /--tables/);
    assert.match(stderr, /--extract-images/);
    assert.match(stderr, /--progress/);
  });

  it('supports --format, --input-type text, --json, --rich-chunks, --tables, --extract-images', async () => {
    // Inline TSV with --format and --input-type text and --tables --json
    const tablesRes = await runCli([
      'read',
      'Name\tScore\nAda\t99\n',
      '--format',
      'tsv',
      '--input-type',
      'text',
      '--tables',
      '--json',
    ]);
    const parsedTables = JSON.parse(tablesRes.stdout);
    assert.equal(parsedTables.length, 1);
    assert.deepEqual(parsedTables[0].headers, ['Name', 'Score']);
    assert.deepEqual(parsedTables[0].rows, [['Ada', '99']]);

    // --rich-chunks
    const chunksRes = await runCli([
      'read',
      '# Title\n\nFirst paragraph.',
      '--format',
      'md',
      '--input-type',
      'text',
      '--rich-chunks',
    ]);
    const richChunks = JSON.parse(chunksRes.stdout);
    assert.ok(Array.isArray(richChunks) && richChunks.length >= 1);
    assert.equal(richChunks[0].heading, 'Title');

    // --extract-images --json
    const imgRes = await runCli([
      'read',
      `<img src="data:image/png;base64,${PNG_1X1_B64}" alt="dot" />`,
      '--format',
      'html',
      '--input-type',
      'text',
      '--extract-images',
      '--json',
    ]);
    const imgJson = JSON.parse(imgRes.stdout);
    assert.equal(imgJson.format, 'html');
    assert.equal(imgJson.images.length, 1);
    assert.equal(imgJson.images[0].mediaType, 'image/png');
    assert.equal(imgJson.images[0].base64, PNG_1X1_B64);
  });

  it('emits one v1 JSON record with stable error codes and preserves legacy --json', async () => {
    const success = await runCli(['read', 'A,B\nC,D', '--json-v1', '--format', 'csv', '--input-type', 'text']);
    assert.equal(success.stdout.trim().split('\n').length, 1);
    const value = JSON.parse(success.stdout);
    assert.deepEqual({ ...value, result: value.result.format },
      { schemaVersion: 1, ok: true, command: 'read', result: 'csv' });
    assert.equal(value.result.text, 'A,B\nC,D');

    const data = await runCli(['capabilities', '--json-v1', '--format', 'pdf']);
    assert.equal(JSON.parse(data.stdout).result[0].format, 'pdf');
    const help = await runCli(['read', '--json-v1', '--help']);
    assert.match(JSON.parse(help.stdout).result.help, /stream-pdf/);

    const legacy = await runCli(['read', '# Title', '--format', 'md', '--input-type', 'text', '--json']);
    assert.equal(JSON.parse(legacy.stdout).format, 'md');
    assert.equal(JSON.parse(legacy.stdout).schemaVersion, undefined);

    for (const [args, code, name] of [
      [['read', 'unused', '--json-v1', '--output', 'bad'], 2, 'INVALID_ARGUMENT'],
      [['read', 'unused', '--json-v1', '--unknown'], 2, 'INVALID_ARGUMENT'],
      [['read', 'unused', '--format', '--json-v1'], 2, 'INVALID_ARGUMENT'],
      [['read', 'does-not-exist-for-adp-cli.pdf', '--input-type', 'path', '--json-v1'], 3, 'FILE_NOT_FOUND'],
      [['read', 'not an email', '--format', 'eml', '--input-type', 'text', '--json-v1'], 4, 'PARSE_FAILED'],
    ] as const) {
      await assert.rejects(runCli([...args]), (err: unknown) => {
        const failure = err as { code: number; stdout: string; stderr: string };
        assert.equal(failure.code, code);
        assert.equal(failure.stdout.trim().split('\n').length, 1);
        assert.ok(!failure.stderr.includes('Commands:'));
        const record = JSON.parse(failure.stdout);
        assert.deepEqual({ ...record, error: record.error.code },
          { schemaVersion: 1, ok: false, command: 'read', error: name });
        return true;
      });
    }
  });

  it('streams PDF NDJSON with page provenance, bounded chunks and a terminal record', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-cli-stream-'));
    try {
      const file = path.join(dir, 'two-pages.pdf');
      const pdf = new jsPDF();
      pdf.text('First page body', 20, 20);
      pdf.addPage();
      pdf.text('Second page body', 20, 20);
      await writeFile(file, Buffer.from(pdf.output('arraybuffer')));
      const parseLines = (raw: string) => raw.trim().split('\n').map((line) => JSON.parse(line));
      const pages = await runCli(['stream-pdf', file, '--no-ocr', '--progress']);
      const records = parseLines(pages.stdout);
      assert.deepEqual(records.map((record) => record.type), ['page', 'page', 'done']);
      assert.deepEqual(records.map((record) => record.schemaVersion), [1, 1, 1]);
      assert.equal(records[0].page.page, 1);
      assert.match(records[0].page.text, /First page/);
      assert.equal(records[1].page.page, 2);
      assert.equal(records[1].pageCount, 2);
      assert.deepEqual(records[2], { schemaVersion: 1, type: 'done', ok: true, emitted: 2 });
      assert.match(pages.stderr, /\[progress\] extract page=2 2\/2/);

      const fromStdin = spawnSync(process.execPath, [CLI_PATH, 'stream-pdf', '-', '--no-ocr'], {
        input: Buffer.from(pdf.output('arraybuffer')), encoding: 'utf8', timeout: 5000,
      });
      assert.equal(fromStdin.status, 0, fromStdin.stderr);
      assert.deepEqual(parseLines(fromStdin.stdout), records);

      const chunks = parseLines((await runCli([
        'stream-pdf', file, '--output', 'chunks', '--max-chunks', '1', '--no-ocr',
      ])).stdout);
      assert.equal(chunks[0].type, 'chunk');
      assert.equal(chunks[0].chunk.page, 1);
      assert.deepEqual(chunks[1], { schemaVersion: 1, type: 'done', ok: true, emitted: 1, limitReached: true });

      await assert.rejects(runCli(['stream-pdf', path.join(dir, 'missing.pdf'), '--no-ocr']),
        (error: unknown) => {
          const result = error as { code: number; stdout: string };
          assert.equal(result.code, 3);
          const failure = parseLines(result.stdout);
          assert.equal(failure.length, 1);
          assert.equal(failure[0].type, 'error');
          assert.equal(failure[0].error.code, 'FILE_NOT_FOUND');
          return true;
        });
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });

  it('supports --metadata, --progress (to stderr), --extract-attachments, and convert --json', async () => {
    const dir = await mkdtemp(path.join(os.tmpdir(), 'adp-cli-'));
    try {
      const pdfPath = path.join(dir, 'sample.pdf');
      await writeDocument(pdfPath, {
        type: 'pdf',
        title: 'CLI Meta Title',
        content: 'Page one body text for progress check.',
      });

      const metaRes = await runCli(['read', pdfPath, '--metadata', '--no-ocr']);
      const meta = JSON.parse(metaRes.stdout);
      assert.equal(meta.pageCount, 1);

      const progRes = await runCli(['read', pdfPath, '--json', '--progress', '--no-ocr']);
      const jsonOut = JSON.parse(progRes.stdout);
      assert.equal(jsonOut.format, 'pdf');
      assert.match(progRes.stderr, /\[progress\] extract page=1 1\/1/);

      const emlPath = path.join(dir, 'msg.eml');
      await writeFile(
        emlPath,
        'From: a@example.test\r\nSubject: Hi\r\nMIME-Version: 1.0\r\n' +
          'Content-Type: multipart/mixed; boundary="x"\r\n\r\n' +
          '--x\r\nContent-Type: text/plain\r\n\r\nHello\r\n' +
          '--x\r\nContent-Type: text/plain\r\nContent-Disposition: attachment; filename="a.txt"\r\n' +
          'Content-Transfer-Encoding: base64\r\n\r\nVGVzdA==\r\n--x--\r\n',
        'utf8'
      );
      const emlRes = await runCli([
        'read',
        emlPath,
        '--output',
        'structured',
        '--extract-attachments',
        '--json',
      ]);
      const emlJson = JSON.parse(emlRes.stdout);
      assert.equal(emlJson.structured.attachments[0].contentBase64, 'VGVzdA==');

      const convRes = await runCli(['convert', pdfPath, '--to', 'md', '--json', '--no-ocr']);
      const convJson = JSON.parse(convRes.stdout);
      assert.equal(convJson.format, 'md');
      assert.match(convJson.value, /Page one body text/);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
