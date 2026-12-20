import { readFile } from 'node:fs/promises';
import { assertMaxSpreadsheetCells } from '../utils/limits.js';

export type TextFormat = 'md' | 'html' | 'csv' | 'tsv';
export type DelimiterChar = ',' | ';' | '\t';

export async function readTextFile(path: string): Promise<string> {
  const text = await readFile(path, 'utf8');
  return text.startsWith('\uFEFF') ? text.slice(1) : text;
}

export function parseMarkdown(text: string): {
  format: 'md';
  text: string;
  paragraphs: string[];
} {
  const paragraphs = text
    .split(/\n\s*\n/)
    .map((p) => p.trim())
    .filter(Boolean);
  return { format: 'md', text: text.replace(/\r\n/g, '\n'), paragraphs };
}

/** Strip tags for plain text; keep a simple paragraph list from block tags. */
export function parseHtml(text: string): {
  format: 'html';
  text: string;
  paragraphs: string[];
} {
  const fiction = /<FictionBook\b/i.test(text);
  const fictionBody = fiction
    ? (
        /<body\b[^>]*>([\s\S]*?)<\/body>/i.exec(text)?.[1] ??
        text
          .replace(/<description\b[\s\S]*?<\/description>/gi, '')
          .replace(/<binary\b[\s\S]*?<\/binary>/gi, '')
      ).replace(/<my(?:header|footer)\b[\s\S]*?<\/my(?:header|footer)>/gi, '')
    : text;
  const normalized = fictionBody.replace(/\r\n/g, '\n');
  const withoutScripts = normalized
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<style[\s\S]*?<\/style>/gi, '')
    .replace(/<binary\b[^>]*>[\s\S]*?<\/binary>/gi, '');
  let withBreaks = withoutScripts
    .replace(/<\/(p|div|h[1-6]|li|tr|br|v|subtitle|title|section|poem|stanza|cite)\s*>/gi, '\n')
    .replace(/<(br|empty-line)\b[^>]*\/?>/gi, '\n');
  if (fiction) {
    withBreaks = withBreaks.replace(/<\/[a-zA-Z][^>]*>/g, ' ');
  }
  const plain = withBreaks
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
  const paragraphs = plain
    .split(/\n\s*\n/)
    .map((p) => p.trim())
    .filter(Boolean);
  return { format: 'html', text: plain, paragraphs };
}

function countDelimiterOutsideQuotes(line: string, delim: string): number {
  let count = 0;
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (inQuotes) {
      if (ch === '"' && line[i + 1] === '"') {
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      }
      continue;
    }
    if (ch === '"') {
      inQuotes = true;
    } else if (ch === delim) {
      count++;
    }
  }
  return count;
}

/** Split text into quote-aware logical records (RFC 4180), up to `limit` non-empty records. */
function logicalRecords(text: string, limit: number): string[] {
  const records: string[] = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < text.length && records.length < limit; i++) {
    const ch = text[i];
    if (ch === '"') {
      if (inQuotes && text[i + 1] === '"') { cur += '""'; i++; continue; }
      inQuotes = !inQuotes;
      cur += ch;
      continue;
    }
    if (!inQuotes && (ch === '\n' || ch === '\r')) {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      if (cur.trim().length > 0) records.push(cur);
      cur = '';
      continue;
    }
    cur += ch;
  }
  if (records.length < limit && cur.trim().length > 0) records.push(cur);
  return records;
}

/**
 * Autodetect delimiter among ',', ';', '\t' over up to 20 quote-aware logical records.
 * Delimiters and newlines inside quoted fields are ignored. Falls back to `fallback`
 * (',' for CSV, '\t' for TSV) when ambiguous.
 */
export function detectDelimiter(
  text: string,
  fallback: DelimiterChar = ','
): DelimiterChar {
  const lines = logicalRecords(text, 20);
  if (lines.length === 0) return fallback;
  const candidates: DelimiterChar[] =
    fallback === '\t' ? ['\t', ',', ';'] : fallback === ';' ? [';', ',', '\t'] : [',', ';', '\t'];
  let best: DelimiterChar = fallback;
  let bestScore = -1;
  for (const delim of candidates) {
    const counts = lines.map((line) => countDelimiterOutsideQuotes(line, delim));
    const nonZero = counts.filter((c) => c > 0);
    if (nonZero.length === 0) continue;
    const min = Math.min(...counts);
    const max = Math.max(...counts);
    const avg = counts.reduce((a, b) => a + b, 0) / counts.length;
    let score = 0;
    if (lines.length >= 2) {
      if (min > 0 && min === max) score = 1000 + avg * 10;
      else if (min > 0 && max - min <= 1) score = 500 + avg * 5;
      else if (nonZero.length >= Math.ceil(lines.length * 0.7)) score = 100 + avg;
    } else {
      score = counts[0] >= 1 ? 100 + counts[0] * 10 : 0;
    }
    if (delim === fallback && score > 0) score += 20;
    if (score > bestScore) { bestScore = score; best = delim; }
  }
  return best;
}

export interface DelimitedParseOptions {
  delimiter?: DelimiterChar;
  maxCells?: number;
}

function parseDelimited(
  text: string,
  fallbackDelimiter: DelimiterChar,
  options?: DelimitedParseOptions
): { text: string; rows: string[][]; delimiter: DelimiterChar } {
  const normalized = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const delimiter = options?.delimiter ?? detectDelimiter(normalized, fallbackDelimiter);
  const maxCells = options?.maxCells;
  const rows: string[][] = [];
  let row: string[] = [];
  let cur = '';
  let inQuotes = false;
  let totalCells = 0;

  const pushCell = (val: string) => {
    totalCells++;
    if (maxCells !== undefined && totalCells > maxCells) {
      assertMaxSpreadsheetCells(totalCells, maxCells);
    }
    row.push(val);
  };

  for (let i = 0; i < normalized.length; i++) {
    const ch = normalized[i];
    if (inQuotes) {
      if (ch === '"' && normalized[i + 1] === '"') {
        cur += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        cur += ch;
      }
      continue;
    }
    if (ch === '"' && cur.length === 0) {
      inQuotes = true;
    } else if (ch === delimiter) {
      pushCell(cur);
      cur = '';
    } else if (ch === '\n') {
      pushCell(cur);
      if (row.some((c) => c !== '') || rows.length > 0) rows.push(row);
      row = [];
      cur = '';
    } else {
      cur += ch;
    }
  }
  pushCell(cur);
  if (row.some((c) => c !== '') || rows.length > 0) rows.push(row);

  while (rows.length && rows[rows.length - 1].every((c) => c === '')) {
    rows.pop();
  }
  return { text: normalized, rows, delimiter };
}

export function parseCsv(
  text: string,
  options?: DelimitedParseOptions
): {
  format: 'csv';
  text: string;
  rows: string[][];
  delimiter: DelimiterChar;
} {
  const parsed = parseDelimited(text, ',', options);
  return { format: 'csv', ...parsed };
}

export function parseTsv(
  text: string,
  options?: DelimitedParseOptions
): {
  format: 'tsv';
  text: string;
  rows: string[][];
  delimiter: DelimiterChar;
} {
  const parsed = parseDelimited(text, '\t', options);
  return { format: 'tsv', ...parsed };
}
