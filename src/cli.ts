#!/usr/bin/env node
/**
 * CLI for ai-document-parser. Run with --help for usage.
 */
import { readFile, writeFile } from 'node:fs/promises';
import {
  parseDocument,
  streamPdf,
  convertDocument,
  editDocument,
  writeDocument,
  extractTables,
  DocumentError,
} from './index.js';
import { getCapabilities } from './adapters/registry.js';
import { CORE_PARSE_FORMAT_SET } from './parse/formats.js';
import { checkParseAbort } from './parse/parse-control.js';
import { assertMaxBytes, DEFAULT_LIMITS } from './utils/limits.js';
import { parseCsv } from './parse/text-formats.js';
import { ocrOptionsFromCliFlags } from './parse/ocr-options.js';
import type {
  DocumentFormat,
  DocumentInputType,
  DocumentWarning,
  ExtractedImage,
  OcrOptions,
  ParseOutputMode,
  ParseProgress,
} from './types.js';

/** How many values each flag consumes (Infinity: rest of argv). */
const FLAG_ARITY: Record<string, number> = {
  '--output': 1,
  '--to': 1,
  '-o': 1,
  '--format': 1,
  '--input-type': 1,
  '--content': 1,
  '--title': 1,
  '--sheet': 1,
  '--csv': 1,
  '--replace': 2,
  '--patch': 3,
  '--all': 0,
  '--append': Infinity,
  '--ocr': 0,
  '--no-ocr': 0,
  '--ocr-lang': 1,
  '--rich-chunks': 0,
  '--metadata': 0,
  '--json': 0,
  '--json-v1': 0,
  '--max-chunks': 1,
  '--extract-images': 0,
  '--extract-attachments': 0,
  '--progress': 0,
  '--tables': 0,
  '--help': 0,
  '-h': 0,
};

const rawArgs = process.argv.slice(2);
const command = rawArgs[0] ?? null;
type Mode = 'legacy' | 'json' | 'stream';
let mode: Mode = command === 'stream-pdf' ? 'stream' : 'legacy';
let outputClosed = false;
const controller = new AbortController();
const cancel = () => controller.abort();

function optionTokens(args: string[]): string[] {
  const end = args.indexOf('--');
  return end < 0 ? args : args.slice(0, end);
}

/** Scan option names, not values or literal arguments after --. */
function hasFlag(args: string[], flag: string): boolean {
  const tokens = optionTokens(args);
  for (let i = 1; i < tokens.length; i++) {
    const current = tokens[i];
    if (current === flag) return true;
    const arity = Object.hasOwn(FLAG_ARITY, current) ? FLAG_ARITY[current] : 0;
    for (let n = 0; n < arity && i + 1 < tokens.length; n++) {
      if (Object.hasOwn(FLAG_ARITY, tokens[i + 1]) && Number.isFinite(arity)) break;
      i++;
    }
  }
  return false;
}

if (mode !== 'stream' && hasFlag(rawArgs, '--json-v1')) mode = 'json';

class CliUsageError extends Error {}

async function writeRecord(value: unknown): Promise<void> {
  const line = JSON.stringify(value) + '\n';
  await new Promise<void>((resolve, reject) => {
    process.stdout.write(line, (error) => error ? reject(error) : resolve());
  });
}

function reportResult(value: unknown): Promise<void> {
  return writeRecord({ schemaVersion: 1, ok: true, command, result: value });
}

type Failure = { code: string; message: string; exitCode: number };
function classifyFailure(error: unknown): Failure {
  if (error instanceof CliUsageError) {
    return { code: 'INVALID_ARGUMENT', message: error.message, exitCode: 2 };
  }
  if (error instanceof DocumentError) {
    const exitCode = error.code === 'ABORTED' ? 130 : error.code === 'INVALID_ARGUMENT' ? 2 :
      error.code === 'FILE_NOT_FOUND' || error.code === 'IO_ERROR' ? 3 : 4;
    return { code: error.code, message: error.message, exitCode };
  }
  const code = error instanceof Error ? (error as NodeJS.ErrnoException).code : undefined;
  if (code && ['ENOENT', 'EACCES', 'EPERM', 'EISDIR', 'ENOTDIR', 'ENOSPC', 'EROFS'].includes(code)) {
    return { code: code === 'ENOENT' ? 'FILE_NOT_FOUND' : 'IO_ERROR',
      message: (error as Error).message, exitCode: 3 };
  }
  return { code: 'INTERNAL_ERROR', message: 'Unexpected command failure', exitCode: 1 };
}

const COMMAND_FLAGS: Record<string, readonly string[]> = {
  read: ['--output', '--format', '--input-type', '--rich-chunks', '--metadata', '--tables',
    '--extract-images', '--extract-attachments', '--progress', '--ocr', '--no-ocr', '--ocr-lang'],
  'stream-pdf': ['--output', '--max-chunks', '--progress', '--ocr', '--no-ocr', '--ocr-lang'],
  convert: ['--to', '-o', '--sheet', '--ocr', '--no-ocr', '--ocr-lang'],
  capabilities: ['--format'],
  edit: ['--replace', '--append', '--patch', '--all'],
  'write-docx': ['--content'],
  'write-xlsx': ['--sheet', '--csv'],
  'write-pdf': ['--content', '--title'],
};

function validateMachineArgs(args: string[]): void {
  if (!command || !Object.hasOwn(COMMAND_FLAGS, command)) usage('Unknown command');
  const allow = new Set([...COMMAND_FLAGS[command!], ...(mode === 'json' ? ['--json-v1'] : [])]);
  const seen = new Set<string>();
  let positionals = 0;
  let literal = false;
  for (let i = 1; i < args.length; i++) {
    const arg = args[i];
    if (!literal && arg === '--') { literal = true; continue; }
    if (literal || arg === '-' || !arg.startsWith('-')) { positionals++; continue; }
    if (!allow.has(arg)) usage('Unknown or incompatible option: ' + arg);
    if (seen.has(arg)) usage('Duplicate option: ' + arg);
    seen.add(arg);
    const n = FLAG_ARITY[arg];
    if (n === Infinity) {
      if (i === args.length - 1) usage(arg + ' requires at least one value');
      break;
    }
    for (let j = 0; j < n; j++) {
      const value = args[++i];
      if (value === undefined || value === '--' || Object.hasOwn(FLAG_ARITY, value)) {
        usage('Missing value for ' + arg);
      }
    }
  }
  const expected = command === 'capabilities' ? 0 : 1;
  if (positionals !== expected) usage(expected ? 'Expected exactly one input argument' : 'Unexpected input argument');
  if (seen.has('--ocr') && seen.has('--no-ocr')) usage('--ocr and --no-ocr cannot be used together');
  if (command === 'edit' &&
      ['--replace', '--append', '--patch'].filter((flag) => seen.has(flag)).length !== 1) {
    usage('Choose exactly one edit operation');
  }
}

/** First token after the command that is not a flag or a flag value. */
function findPositional(args: string[]): string | undefined {
  for (let i = 1; i < args.length; i++) {
    const a = args[i];
    if (a === '--') return args[i + 1];
    if (Object.hasOwn(FLAG_ARITY, a)) {
      const n = FLAG_ARITY[a];
      if (!Number.isFinite(n)) return undefined;
      i += n;
      continue;
    }
    if (a.startsWith('--')) continue;
    return a;
  }
  return undefined;
}

function flagValue(args: string[], flag: string): string | undefined {
  const idx = optionTokens(args).indexOf(flag);
  if (idx < 0) return undefined;
  const value = args[idx + 1];
  if (value === undefined || (value.startsWith('--') && value in FLAG_ARITY)) {
    usage(`Missing value for ${flag}`);
  }
  return value;
}

async function readStdin(signal?: AbortSignal): Promise<Buffer> {
  checkParseAbort(signal);
  const chunks: Buffer[] = [];
  let size = 0;
  const cancelInput = () => { process.stdin.destroy(); };
  signal?.addEventListener('abort', cancelInput, { once: true });
  try {
    for await (const chunk of process.stdin) {
      checkParseAbort(signal);
      const data = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
      size += data.length;
      assertMaxBytes(size, DEFAULT_LIMITS.maxFileBytes);
      chunks.push(data);
    }
    checkParseAbort(signal);
    return Buffer.concat(chunks, size);
  } catch (error) {
    checkParseAbort(signal);
    throw error;
  } finally {
    signal?.removeEventListener('abort', cancelInput);
  }
}

async function resolveContent(raw: string): Promise<string> {
  if (raw === '-' || raw === '@-') return (await readStdin()).toString('utf8');
  if (raw.startsWith('@')) return readFile(raw.slice(1), 'utf8');
  return raw;
}

const HELP = `ai-document-parser <command> ...

Commands:
  read <file|text> [--output text|structured|ast|chunks] [--format <fmt>]
                   [--input-type auto|path|text] [--rich-chunks] [--metadata]
                   [--json] [--tables] [--extract-images] [--extract-attachments]
                   [--progress] [--ocr|--no-ocr] [--ocr-lang rus,eng]
  convert <file> --to <format> [-o <outfile>] [--format <fmt>] [--sheet <name>]
                 [--json] [--ocr|--no-ocr] [--ocr-lang rus,eng]
  edit <docx> --replace <old> <new> [--all]
  edit <docx> --append <paragraph> [<paragraph>...]
  edit <xlsx> --patch <sheet> <cell> <value>
  write-docx <file> --content <text|@file|->
  write-xlsx <file> --sheet <name> --csv <text|@file|->
  write-pdf <file> --content <text|@file|-> [--title <title>]
  capabilities [--format <id>]
  stream-pdf <file> [--output pages|chunks] [--max-chunks <n>] [--progress]
                    [--ocr|--no-ocr] [--ocr-lang rus,eng]

Machine output:
  --json-v1 emits one versioned success/error record; existing --json is unchanged.
  stream-pdf emits one JSON record per line: page/chunk records and a terminal done/error.
  Use - as input for read or stream-pdf to read standard input.
`;

function usage(reason?: string, exitCode = 1): never {
  if (mode !== 'legacy' && exitCode !== 0) throw new CliUsageError(reason ?? 'Invalid command');
  if (reason) console.error(`Error: ${reason}\n`);
  console.error(HELP);
  process.exit(exitCode);
}

function cliOcrOption(args: string[]): boolean | OcrOptions | undefined {
  return ocrOptionsFromCliFlags({
    ocr: hasFlag(args, '--ocr'),
    noOcr: hasFlag(args, '--no-ocr'),
    ocrLang: flagValue(args, '--ocr-lang'),
  });
}

function printWarnings(warnings?: DocumentWarning[]): void {
  if (!warnings?.length) return;
  for (const warning of warnings) {
    console.error(`${warning.code}: ${warning.message}`);
  }
}

function serializeImagesForJson(images?: ExtractedImage[]) {
  if (!images) return undefined;
  return images.map(({ data: _raw, ...rest }) => rest);
}

function printProgress(ev: ParseProgress): void {
  console.error(`[progress] ${ev.phase} page=${ev.page} ${ev.completed}/${ev.total}`);
}

async function main(): Promise<void> {
  const args = rawArgs;
  const cmd = command;
  if (!cmd) usage();
  if (cmd === '--help' || cmd === '-h' || cmd === 'help' ||
      hasFlag(args, '--help') || hasFlag(args, '-h')) {
    if (mode === 'json') return reportResult({ help: HELP });
    usage(undefined, 0);
  }
  if (mode !== 'legacy') validateMachineArgs(args);

  if (cmd === 'stream-pdf') {
    const target = findPositional(args);
    if (!target) usage('stream-pdf requires a PDF file or standard input');
    const output = flagValue(args, '--output') ?? 'pages';
    if (output !== 'pages' && output !== 'chunks') usage('Stream output must be pages or chunks');
    const rawMax = flagValue(args, '--max-chunks');
    if (rawMax !== undefined && output !== 'chunks') usage('--max-chunks requires chunks output');
    const maxChunks = rawMax === undefined ? 10_000 : Number(rawMax);
    if (rawMax !== undefined && (!/^\d+$/.test(rawMax) || !Number.isSafeInteger(maxChunks))) {
      usage('--max-chunks must be a non-negative safe integer');
    }
    const progress = hasFlag(args, '--progress');
    const input = target === '-' && (output !== 'chunks' || maxChunks > 0)
      ? await readStdin(controller.signal) : target;
    let emitted = 0;
    for await (const event of streamPdf(input, {
      output,
      ...(output === 'chunks' ? { maxChunks } : {}),
      signal: controller.signal,
      ocr: cliOcrOption(args),
      ...(progress ? { onProgress: printProgress } : {}),
    })) {
      await writeRecord({ schemaVersion: 1, ...event });
      emitted++;
    }
    checkParseAbort(controller.signal);
    await writeRecord({ schemaVersion: 1, type: 'done', ok: true, emitted,
      ...(output === 'chunks' ? { limitReached: emitted === maxChunks } : {}),
    });
    return;
  }

  if (cmd === 'read') {
    const target = findPositional(args);
    if (!target) usage('read requires a file or inline input');
    const explicitOutput = flagValue(args, '--output') as ParseOutputMode | undefined;
    const richChunksFlag = hasFlag(args, '--rich-chunks');
    const metadataFlag = hasFlag(args, '--metadata');
    const jsonFlag = mode === 'json' || hasFlag(args, '--json');
    const tablesFlag = hasFlag(args, '--tables');
    const extractImages = hasFlag(args, '--extract-images');
    const extractAttachments = hasFlag(args, '--extract-attachments');
    const progressFlag = hasFlag(args, '--progress');
    const format = flagValue(args, '--format') as DocumentFormat | undefined;
    const inputType = flagValue(args, '--input-type') as DocumentInputType | undefined;

    if (explicitOutput && !['text', 'structured', 'ast', 'chunks'].includes(explicitOutput)) {
      usage('Invalid --output: ' + explicitOutput);
    }
    if (format && !CORE_PARSE_FORMAT_SET.has(format)) usage('Invalid --format: ' + format);
    if (inputType && !['auto', 'path', 'text'].includes(inputType)) {
      usage(`Invalid --input-type "${inputType}". Expected: auto, path, or text.`);
    }

    const output: ParseOutputMode =
      explicitOutput ??
      (richChunksFlag ? 'chunks' : tablesFlag || extractAttachments ? 'structured' : 'text');
    if (mode === 'json' && richChunksFlag && output !== 'chunks') usage('--rich-chunks requires chunks output');
    if (mode === 'json' && extractAttachments && output !== 'structured') usage('--extract-attachments requires structured output');

    const onProgress = progressFlag ? printProgress : undefined;

    if (target === '-' && inputType === 'path') usage('Standard input is not a file path');
    const stdin = target === '-' ? await readStdin(controller.signal) : undefined;
    const input = stdin === undefined ? target : inputType === 'text' ? stdin.toString('utf8') : stdin;
    const result = await parseDocument(input, {
      output,
      ...(format ? { format } : {}),
      ...(inputType ? { inputType } : {}),
      ...(extractImages ? { extractImages: true } : {}),
      ...(extractAttachments ? { extractAttachments: true } : {}),
      ...(onProgress ? { onProgress } : {}),
      signal: controller.signal,
      ocr: cliOcrOption(args),
    });

    if (tablesFlag) {
      const tables = extractTables(result);
      if (jsonFlag) {
        const payload = tables.map((t) => ({
          headers: t.headers,
          rows: t.rows,
          ...(t.caption ? { caption: t.caption } : {}),
          ...(t.sourcePage !== undefined ? { sourcePage: t.sourcePage } : {}),
          ...(t.sourceSheet !== undefined ? { sourceSheet: t.sourceSheet } : {}),
        }));
        if (mode === 'json') return reportResult({
          tables: tables.map(({ toMarkdown: _markdown, toCsv: _csv, ...table }) => table),
          warnings: result.warnings ?? [],
        });
        console.log(JSON.stringify(payload, null, 2));
      } else {
        console.log(tables.map((t) => t.toMarkdown()).join('\n\n'));
      }
      printWarnings(result.warnings);
      return;
    }

    if (jsonFlag) {
      const payload: Record<string, unknown> = {
        format: result.format,
        text: result.text,
        charCount: result.charCount,
        ...(result.path ? { path: result.path } : {}),
        ...(result.structured !== undefined ? { structured: result.structured } : {}),
        ...(result.ast !== undefined ? { ast: result.ast } : {}),
        ...(result.chunks !== undefined ? { chunks: result.chunks } : {}),
        ...(result.richChunks !== undefined ? { richChunks: result.richChunks } : {}),
        ...(result.metadata !== undefined ? { metadata: result.metadata } : {}),
        ...(result.images !== undefined ? { images: serializeImagesForJson(result.images) } : {}),
        ...(result.warnings !== undefined ? { warnings: result.warnings } : {}),
      };
      if (mode === 'json') return reportResult(payload);
      console.log(JSON.stringify(payload, null, 2));
      return;
    }

    if (richChunksFlag) {
      console.log(JSON.stringify(result.richChunks ?? [], null, 2));
      printWarnings(result.warnings);
      return;
    }

    if (metadataFlag) {
      console.log(JSON.stringify(result.metadata ?? {}, null, 2));
      printWarnings(result.warnings);
      return;
    }

    if (output === 'ast') {
      console.log(JSON.stringify(result.ast, null, 2));
    } else {
      console.log(result.text);
    }
    printWarnings(result.warnings);
    return;
  }

  if (cmd === 'convert') {
    const file = findPositional(args);
    const to = flagValue(args, '--to');
    if (!file || !to) usage('convert requires a file and --to <format>');
    const sheet = flagValue(args, '--sheet');
    const jsonFlag = hasFlag(args, '--json');
    const result = await convertDocument(file, to, {
      ocr: cliOcrOption(args),
      ...(sheet ? { sheet } : {}),
    });
    const outPath = flagValue(args, '-o');
    if (mode === 'json') {
      const binary = result.value instanceof Uint8Array;
      if (outPath) await writeFile(outPath, serializeConvertValue(result.value));
      return reportResult({
        format: result.format,
        ...(outPath ? { path: outPath } : {
          value: binary ? Buffer.from(result.value as Uint8Array).toString('base64') : result.value,
          ...(binary ? { valueEncoding: 'base64' } : {}),
        }),
        ...(result.fidelity ? { fidelity: result.fidelity } : {}),
        ...(result.losses ? { losses: result.losses } : {}),
        warnings: result.messages ?? [],
      });
    }
    if (jsonFlag && !outPath) {
      const value =
        result.value instanceof Uint8Array
          ? Buffer.from(result.value).toString('base64')
          : result.value;
      console.log(
        JSON.stringify(
          {
            format: result.format,
            value,
            ...(result.fidelity ? { fidelity: result.fidelity } : {}),
            ...(result.losses ? { losses: result.losses } : {}),
            ...(result.messages?.length ? { messages: result.messages } : {}),
          },
          null,
          2
        )
      );
      return;
    }
    const serialized = serializeConvertValue(result.value);
    if (outPath) {
      await writeFile(outPath, serialized);
      console.log(`Wrote ${outPath}`);
    } else {
      if (typeof serialized === 'string') console.log(serialized);
      else process.stdout.write(serialized);
    }
    printWarnings(result.messages as DocumentWarning[] | undefined);
    return;
  }

  if (cmd === 'capabilities') {
    const filter = flagValue(args, '--format');
    const entries = getCapabilities(filter);
    if (mode === 'json') return reportResult(entries);
    console.log(JSON.stringify(entries, null, 2));
    return;
  }

  if (cmd === 'edit') {
    const file = findPositional(args);
    if (!file) usage('edit requires a file');
    const rIdx = optionTokens(args).indexOf('--replace');
    const aIdx = optionTokens(args).indexOf('--append');
    const pIdx = optionTokens(args).indexOf('--patch');

    if (rIdx >= 0) {
      const oldString = args[rIdx + 1];
      const newString = args[rIdx + 2];
      if (oldString === undefined || newString === undefined) {
        usage('--replace requires <old> and <new>');
      }
      const replaceAll = hasFlag(args, '--all');
      const result = await editDocument(file, {
        type: 'docx',
        op: 'replace',
        oldString,
        newString,
        replaceAll,
      });
      if (mode === 'json') return reportResult(result);
    console.log(result.message);
      return;
    }

    if (aIdx >= 0) {
      const paragraphs = args.slice(aIdx + 1);
      if (!paragraphs.length) usage('--append requires at least one paragraph');
      const result = await editDocument(file, {
        type: 'docx',
        op: 'append',
        paragraphs,
      });
      if (mode === 'json') return reportResult(result);
    console.log(result.message);
      return;
    }

    if (pIdx >= 0) {
      const sheet = args[pIdx + 1];
      const cell = args[pIdx + 2];
      const value = args[pIdx + 3];
      if (sheet === undefined || cell === undefined || value === undefined) {
        usage('--patch requires <sheet> <cell> <value>');
      }
      const result = await editDocument(file, {
        type: 'spreadsheet',
        op: 'patchCells',
        updates: [{ sheet, cell, value }],
      });
      if (mode === 'json') return reportResult(result);
    console.log(result.message);
      return;
    }

    usage('edit requires --replace, --append or --patch');
  }

  if (cmd === 'write-docx') {
    const file = findPositional(args);
    const rawContent = flagValue(args, '--content');
    if (!file || rawContent === undefined) usage('write-docx requires a file and --content');
    const content = await resolveContent(rawContent);
    const result = await writeDocument(file, { type: 'docx', content });
    if (mode === 'json') return reportResult(result);
    console.log(result.message);
    return;
  }

  if (cmd === 'write-xlsx') {
    const file = findPositional(args);
    const sheet = flagValue(args, '--sheet') ?? 'Sheet1';
    const rawCsv = flagValue(args, '--csv');
    if (!file || rawCsv === undefined) usage('write-xlsx requires a file and --csv');
    const csvText = await resolveContent(rawCsv);
    const { rows } = parseCsv(csvText);
    const result = await writeDocument(file, {
      type: 'xlsx',
      sheets: { [sheet]: rows },
    });
    if (mode === 'json') return reportResult(result);
    console.log(result.message);
    return;
  }

  if (cmd === 'write-pdf') {
    const file = findPositional(args);
    const rawContent = flagValue(args, '--content');
    if (!file || rawContent === undefined) usage('write-pdf requires a file and --content');
    const content = await resolveContent(rawContent);
    const title = flagValue(args, '--title');
    const result = await writeDocument(file, { type: 'pdf', content, title });
    if (mode === 'json') return reportResult(result);
    console.log(result.message);
    return;
  }

  usage(`Unknown command: ${cmd}`);
}

function serializeConvertValue(value: unknown): string | Buffer {
  if (typeof value === 'string') return value;
  if (Array.isArray(value)) return JSON.stringify(value, null, 2);
  if (value instanceof Uint8Array) return Buffer.from(value);
  return JSON.stringify(value, null, 2);
}

if (command === 'read' || command === 'stream-pdf') process.once('SIGINT', cancel);
process.stdout.on('error', (err: NodeJS.ErrnoException) => {
  outputClosed = true;
  if (err.code === 'EPIPE') cancel();
  else process.exitCode = 1;
});

main().catch(async (err: unknown) => {
  if (outputClosed || (err as NodeJS.ErrnoException | undefined)?.code === 'EPIPE') return;
  const failure = classifyFailure(err);
  process.exitCode = mode === 'legacy' && failure.exitCode !== 130 ? 1 : failure.exitCode;
  if (mode === 'legacy') {
    console.error(err instanceof DocumentError ? err.code + ': ' + err.message :
      err instanceof Error ? err.message : err);
  } else {
    await writeRecord({
      schemaVersion: 1, ...(mode === 'stream' ? { type: 'error' } : { command }),
      ok: false, error: { code: failure.code, message: failure.message },
    });
  }
}).catch(() => { if (!outputClosed) process.exitCode = 1; })
  .finally(() => process.removeListener('SIGINT', cancel));
