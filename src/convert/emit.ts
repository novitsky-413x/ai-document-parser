import { csvEscapeCell, escapeHtml } from '../utils/text.js';
import type {
  ChunkOptions,
  ContentBlock,
  DocumentChunk,
  DocumentResult,
  PdfPage,
  SpreadsheetStructured,
} from '../types.js';
import { spreadsheetToText } from '../edit/spreadsheet.js';
import {
  blocksFromSpreadsheet,
  emitHtmlFromBlocks,
  emitMarkdownFromBlocks,
  emitMarkdownTable,
} from './blocks.js';

export { csvEscapeCell, escapeHtml } from '../utils/text.js';
export {
  emitMarkdownFromBlocks,
  emitHtmlFromBlocks,
  emitMarkdownTable,
  blocksFromSpreadsheet,
  blocksFromCsvRows,
  flattenBlocksToParagraphs,
} from './blocks.js';

/** Emit markdown / html / text / csv from already-extracted content. */
export function emitText(text: string): string {
  return text.replace(/\r\n/g, '\n').trim();
}

export function emitMarkdownFromParagraphs(paragraphs: string[]): string {
  return paragraphs.map((p) => p.trim()).filter(Boolean).join('\n\n');
}

export function emitHtmlFromParagraphs(paragraphs: string[]): string {
  const body = paragraphs
    .map((p) => p.trim())
    .filter(Boolean)
    .map((p) => `<p>${escapeHtml(p)}</p>`)
    .join('\n');
  return `<!DOCTYPE html>\n<html><body>\n${body}\n</body></html>\n`;
}

export function emitMarkdownFromText(text: string): string {
  return emitText(text);
}

export function emitHtmlFromText(text: string): string {
  const paragraphs = text
    .split(/\n\s*\n/)
    .map((p) => p.trim())
    .filter(Boolean);
  if (!paragraphs.length) {
    return `<!DOCTYPE html>\n<html><body><pre>${escapeHtml(text)}</pre></body></html>\n`;
  }
  return emitHtmlFromParagraphs(paragraphs);
}

export function emitCsvFromSheet(
  structured: SpreadsheetStructured,
  sheetName?: string
): string {
  const name = sheetName ?? Object.keys(structured.sheets)[0];
  const rows = structured.sheets[name] ?? [];
  return rows
    .map((row) => row.map((c) => csvEscapeCell(c)).join(','))
    .join('\n');
}

export function emitMarkdownFromSpreadsheet(structured: SpreadsheetStructured): string {
  return emitMarkdownFromBlocks(blocksFromSpreadsheet(structured.sheets));
}

export function emitMarkdownFromPptx(slides: string[][]): string {
  const blocks: ContentBlock[] = [];
  slides.forEach((texts, i) => {
    blocks.push({
      type: 'heading',
      level: 2,
      runs: [{ text: `Slide ${i + 1}` }],
    });
    texts.forEach((t, j) => {
      if (j === 0) {
        blocks.push({ type: 'heading', level: 3, runs: [{ text: t }] });
      } else {
        blocks.push({ type: 'paragraph', runs: [{ text: t }] });
      }
    });
  });
  return emitMarkdownFromBlocks(blocks);
}

export function emitHtmlFromPptx(slides: string[][]): string {
  const blocks: ContentBlock[] = [];
  slides.forEach((texts, i) => {
    blocks.push({
      type: 'heading',
      level: 2,
      runs: [{ text: `Slide ${i + 1}` }],
    });
    for (const t of texts) {
      blocks.push({ type: 'paragraph', runs: [{ text: t }] });
    }
  });
  return emitHtmlFromBlocks(blocks);
}

export function emitTextFromSpreadsheet(structured: SpreadsheetStructured): string {
  return spreadsheetToText(structured);
}

// True only at a UTF-16 boundary inside a valid surrogate pair.
function splitsSurrogatePair(text: string, offset: number): boolean {
  const high = text.charCodeAt(offset - 1);
  const low = text.charCodeAt(offset);
  return high >= 0xd800 && high <= 0xdbff && low >= 0xdc00 && low <= 0xdfff;
}

export function chunkText(
  text: string,
  blocks?: ContentBlock[],
  maxChars = 1200,
  overlap = 120
): string[] {
  return Array.from(iterateTextChunks(text, blocks, maxChars, overlap));
}

/** Lazily generate text chunks without accumulating the output for a page. */
export function* iterateTextChunks(
  text: string,
  blocks?: ContentBlock[],
  maxChars = 1200,
  overlap = 120
): Generator<string> {
  maxChars = Math.max(1, Math.floor(maxChars));
  overlap = Math.min(Math.max(0, Math.floor(overlap)), maxChars - 1);
  const trimmed = text.trim();
  if (!trimmed) return;

  if (blocks?.length) {
    const segments: string[] = [];
    for (const b of blocks) {
      if (b.type === 'heading' || b.type === 'paragraph' || b.type === 'list_item') {
        const t = b.runs.map((r) => r.text).join('').trim();
        if (t) segments.push(t);
      } else if (b.type === 'table') {
        segments.push(
          b.rows.map((row) => row.map((c) => String(c ?? '').trim()).join(' | ')).join('\n')
        );
      } else if (b.type === 'code') {
        segments.push(b.text);
      }
    }
    const joined = segments.join('\n\n');
    yield* iterateTextChunks(joined, undefined, maxChars, overlap);
    return;
  }

  if (trimmed.length <= maxChars) {
    yield trimmed;
    return;
  }
  const paragraphs = trimmed.split(/\n\s*\n/);
  let buf = '';
  for (const p of paragraphs) {
    const piece = p.trim();
    if (!piece) continue;
    if ((buf + '\n\n' + piece).trim().length > maxChars) {
      if (buf) yield buf.trim();
      if (piece.length <= maxChars) {
        buf = piece;
      } else {
        let i = 0;
        while (i < piece.length) {
          let end = i + maxChars;
          if (splitsSurrogatePair(piece, end)) {
            // Normally leave the whole pair for the next chunk. At a limit of
            // one code unit the pair itself is the smallest indivisible chunk.
            end += end - i === 1 ? 1 : -1;
          }
          yield piece.slice(i, end);

          // Shorten the requested overlap rather than starting in a pair.
          i = Math.max(i + 1, end - overlap);
          if (splitsSurrogatePair(piece, i)) i += 1;
        }
        buf = '';
      }
    } else {
      buf = buf ? `${buf}\n\n${piece}` : piece;
    }
  }
  if (buf.trim()) yield buf.trim();
}

export interface ChunkSourceShape {
  text: string;
  blocks?: ContentBlock[];
  paragraphs?: string[];
  pages?: PdfPage[];
  slides?: string[][];
  sheets?: Record<string, (string | number | boolean | null)[][]>;
  chapters?: string[];
  rows?: string[][];
}

function blockPlainText(b: ContentBlock): string {
  if (b.type === 'heading' || b.type === 'paragraph' || b.type === 'list_item') {
    return b.runs.map((r) => r.text).join('').trim();
  }
  if (b.type === 'table') {
    return b.rows.map((row) => row.map((c) => String(c ?? '').trim()).join(' | ')).join('\n');
  }
  if (b.type === 'code') return b.text.trim();
  if (b.type === 'blockquote') {
    return b.blocks.map(blockPlainText).filter(Boolean).join('\n\n');
  }
  return '';
}

function chunkBlocksWithHeadings(
  blocks: ContentBlock[],
  maxChars: number,
  overlap: number,
  chapters?: string[]
): Array<Omit<DocumentChunk, 'index'>> {
  const chapterSet = chapters?.length ? new Set(chapters) : null;
  const sections: Array<{ heading?: string; chapter?: string; parts: string[] }> = [];
  let current: { heading?: string; chapter?: string; parts: string[] } = { parts: [] };
  let activeChapter: string | undefined = chapters?.length === 1 ? chapters[0] : undefined;

  for (const b of blocks) {
    const t = blockPlainText(b);
    if (!t) continue;
    if (b.type === 'heading') {
      if (current.parts.length > 0) {
        sections.push(current);
      }
      if (chapterSet && b.level === 1 && chapterSet.has(t)) {
        activeChapter = t;
      }
      current = { heading: t, chapter: activeChapter, parts: [t] };
    } else {
      current.parts.push(t);
    }
  }
  if (current.parts.length > 0) sections.push(current);

  const out: Array<Omit<DocumentChunk, 'index'>> = [];
  for (const sec of sections) {
    const joined = sec.parts.join('\n\n');
    const pieces = chunkText(joined, undefined, maxChars, overlap);
    for (const piece of pieces) {
      const chunk: Omit<DocumentChunk, 'index'> = { text: piece };
      if (sec.heading) chunk.heading = sec.heading;
      if (sec.chapter) chunk.chapter = sec.chapter;
      out.push(chunk);
    }
  }
  return out;
}

/**
 * Build provenance-rich chunks from parsed document content.
 */
export function buildDocumentChunks(
  source: ChunkSourceShape,
  options: ChunkOptions = {}
): DocumentChunk[] {
  const maxChars = options.maxChars ?? 1200;
  const overlap = options.overlap ?? 120;
  const raw: Array<Omit<DocumentChunk, 'index'>> = [];

  if (source.pages?.length) {
    for (const p of source.pages) {
      if (!p.text.trim()) continue;
      const firstHeading = p.blocks.find((b) => b.type === 'heading');
      const heading = firstHeading ? blockPlainText(firstHeading) : undefined;
      for (const piece of chunkText(p.text, undefined, maxChars, overlap)) {
        const chunk: Omit<DocumentChunk, 'index'> = { text: piece, page: p.page };
        if (heading) chunk.heading = heading;
        raw.push(chunk);
      }
    }
  } else if (source.slides?.length) {
    source.slides.forEach((texts, i) => {
      const joined = texts.map((t) => t.trim()).filter(Boolean).join('\n\n');
      if (!joined) return;
      const heading = texts[0]?.trim() || undefined;
      for (const piece of chunkText(joined, undefined, maxChars, overlap)) {
        const chunk: Omit<DocumentChunk, 'index'> = { text: piece, slide: i + 1 };
        if (heading) chunk.heading = heading;
        raw.push(chunk);
      }
    });
  } else if (source.sheets && Object.keys(source.sheets).length > 0) {
    for (const [sheetName, rows] of Object.entries(source.sheets)) {
      const lines = rows
        .map((r) => r.map((c) => (c == null ? '' : String(c))).join('\t'))
        .filter((line) => line.trim().length > 0);
      const joined = lines.join('\n');
      if (!joined.trim()) continue;
      for (const piece of chunkText(joined, undefined, maxChars, overlap)) {
        raw.push({ text: piece, sheet: sheetName });
      }
    }
  } else if (source.blocks?.length) {
    raw.push(...chunkBlocksWithHeadings(source.blocks, maxChars, overlap, source.chapters));
  } else if (source.rows?.length) {
    const joined = source.rows
      .map((r) => r.map((c) => csvEscapeCell(c)).join(','))
      .join('\n');
    for (const piece of chunkText(joined, undefined, maxChars, overlap)) {
      raw.push({ text: piece });
    }
  } else if (source.paragraphs?.length) {
    const joined = source.paragraphs.map((p) => p.trim()).filter(Boolean).join('\n\n');
    for (const piece of chunkText(joined, undefined, maxChars, overlap)) {
      raw.push({ text: piece });
    }
  } else if (
    !Array.isArray(source.pages) &&
    !Array.isArray(source.slides) &&
    !(source.sheets && typeof source.sheets === 'object') &&
    !Array.isArray(source.blocks) &&
    !Array.isArray(source.rows) &&
    !Array.isArray(source.paragraphs)
  ) {
    // Only plain text without any structured collection falls back to text.
    // An empty collection means an empty document: `text` may hold JSON then.
    for (const piece of chunkText(source.text, undefined, maxChars, overlap)) {
      raw.push({ text: piece });
    }
  }

  return raw.map((item, index) => ({ index, ...item }));
}

/**
 * Chunk an already-parsed {@link DocumentResult} into provenance-aware {@link DocumentChunk}s.
 * Works with both `output: 'text'` and `output: 'structured'` results.
 */
export function chunkDocument(
  result: DocumentResult,
  options: ChunkOptions = {}
): DocumentChunk[] {
  const s = result.structured as Record<string, unknown> | undefined;
  if (s && typeof s === 'object') {
    return buildDocumentChunks(
      {
        text: result.text,
        pages: Array.isArray(s.pages) ? (s.pages as PdfPage[]) : undefined,
        slides: Array.isArray(s.slides) ? (s.slides as string[][]) : undefined,
        sheets:
          s.sheets && typeof s.sheets === 'object' && !Array.isArray(s.sheets)
            ? (s.sheets as Record<string, (string | number | boolean | null)[][]>)
            : undefined,
        blocks: Array.isArray(s.blocks) ? (s.blocks as ContentBlock[]) : undefined,
        paragraphs: Array.isArray(s.paragraphs) ? (s.paragraphs as string[]) : undefined,
        chapters: Array.isArray(s.chapters) ? (s.chapters as string[]) : undefined,
        rows: Array.isArray(s.rows) ? (s.rows as string[][]) : undefined,
      },
      options
    );
  }
  return buildDocumentChunks({ text: result.text }, options);
}
