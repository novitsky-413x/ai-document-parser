import { csvEscapeCell } from '../convert/emit.js';
import type {
  ContentBlock,
  DocumentResult,
  ExtractedTable,
  PdfPage,
  TableCell,
} from '../types.js';
import { parseCsv, parseTsv } from './text-formats.js';
import { canonicalCellToTableCell } from '../ir/projections.js';
import type { CanonicalTableCell } from '../ir/types.js';

function escapeMarkdownCell(value: string): string {
  return value.replace(/\r?\n/g, ' ').replace(/\|/g, '\\|').trim();
}

function buildTable(init: {
  headers: string[];
  rows: string[][];
  caption?: string;
  cells?: TableCell[][];
  headerRows?: number;
  sourcePage?: number;
  sourceSheet?: string;
}): ExtractedTable {
  const { headers, rows, caption, cells, headerRows, sourcePage, sourceSheet } = init;
  const table: ExtractedTable = {
    headers,
    rows,
    ...(caption ? { caption } : {}),
    ...(cells ? { cells } : {}),
    ...(headerRows !== undefined ? { headerRows } : {}),
    ...(sourcePage !== undefined ? { sourcePage } : {}),
    ...(sourceSheet !== undefined ? { sourceSheet } : {}),
    toMarkdown(): string {
      const colCount = Math.max(
        headers.length,
        ...rows.map((r) => r.length),
        1
      );
      const padRow = (r: string[]) => {
        const out = r.slice(0, colCount).map(escapeMarkdownCell);
        while (out.length < colCount) out.push('');
        return out;
      };
      const hdr = padRow(headers);
      const lines: string[] = [];
      if (caption) {
        lines.push(`**${caption}**`, '');
      }
      lines.push(`| ${hdr.join(' | ')} |`);
      lines.push(`| ${hdr.map(() => '---').join(' | ')} |`);
      for (const r of rows) {
        lines.push(`| ${padRow(r).join(' | ')} |`);
      }
      return lines.join('\n');
    },
    toCsv(): string {
      const allRows: string[][] = [];
      if (headers.length > 0) allRows.push(headers);
      for (const r of rows) allRows.push(r);
      return allRows.map((r) => r.map(csvEscapeCell).join(',')).join('\n');
    },
  };
  return table;
}

function tableFromGrid(
  grid: string[][],
  extra: {
    caption?: string;
    cells?: TableCell[][];
    headerRows?: number;
    sourcePage?: number;
    sourceSheet?: string;
  } = {}
): ExtractedTable | null {
  if (grid.length === 0) return null;
  const headers = grid[0].map((c) => String(c ?? ''));
  const rows = grid.slice(1).map((r) => r.map((c) => String(c ?? '')));
  return buildTable({ headers, rows, ...extra });
}

function collectTablesFromBlocks(
  blocks: ContentBlock[] | undefined,
  out: ExtractedTable[],
  sourcePage?: number
): void {
  if (!Array.isArray(blocks)) return;
  for (const block of blocks) {
    if (block.type === 'table') {
      const tbl = tableFromGrid(block.rows, {
        caption: block.caption,
        cells: block.cells,
        headerRows: block.headerRows,
        sourcePage,
      });
      if (tbl) out.push(tbl);
    } else if (block.type === 'blockquote' && Array.isArray(block.blocks)) {
      collectTablesFromBlocks(block.blocks, out, sourcePage);
    }
  }
}

function collectTablesFromFlowAst(
  blocks: ReadonlyArray<Record<string, unknown>>,
  out: ExtractedTable[]
): void {
  for (const b of blocks) {
    if (b.type === 'table' && Array.isArray(b.rows)) {
      const rawRows = b.rows as unknown[][];
      const cells: TableCell[][] = rawRows.map((r) =>
        (Array.isArray(r) ? r : []).map((c) =>
          typeof c === 'string'
            ? { text: c }
            : c && typeof c === 'object'
              ? canonicalCellToTableCell({ ...(c as CanonicalTableCell), text: String((c as CanonicalTableCell).text ?? '') })
              : { text: c == null ? '' : String(c) }
        )
      );
      const tbl = tableFromGrid(
        cells.map((r) => r.map((c) => c.text)),
        {
          caption: typeof b.caption === 'string' ? b.caption : undefined,
          cells,
          headerRows: typeof b.headerRows === 'number' ? b.headerRows : undefined,
        }
      );
      if (tbl) out.push(tbl);
    } else if (b.type === 'blockquote' && Array.isArray(b.blocks)) {
      collectTablesFromFlowAst(b.blocks as Record<string, unknown>[], out);
    }
  }
}

/**
 * Extract normalized structured tables from a parsed `DocumentResult`.
 * Supports DOCX, HTML, Markdown, PDF (with `sourcePage`), XLSX/XLS/ODS (with `sourceSheet`),
 * CSV/TSV, ODT, RTF, EPUB, FB2, and EML.
 */
export function extractTables(doc: DocumentResult): ExtractedTable[] {
  const out: ExtractedTable[] = [];
  const structured = doc.structured as Record<string, unknown> | undefined;

  // 1. PDF per-page tables preserve sourcePage
  if (structured && Array.isArray(structured.pages)) {
    for (const page of structured.pages as PdfPage[]) {
      collectTablesFromBlocks(page.blocks, out, page.page);
    }
    if (out.length > 0) return out;
  }

  // 2. Workbooks (XLSX, XLS, ODS) via structured.sheets
  if (
    structured &&
    structured.sheets &&
    typeof structured.sheets === 'object' &&
    !Array.isArray(structured.sheets)
  ) {
    for (const [sheetName, rawRows] of Object.entries(
      structured.sheets as Record<string, (string | number | boolean | null)[][]>
    )) {
      if (!Array.isArray(rawRows) || rawRows.length === 0) continue;
      const grid = rawRows.map((r) => r.map((c) => (c == null ? '' : String(c))));
      const tbl = tableFromGrid(grid, { sourceSheet: sheetName });
      if (tbl) out.push(tbl);
    }
    return out;
  }

  // 3. CSV / TSV via structured.rows
  if (structured && Array.isArray(structured.rows)) {
    const grid = (structured.rows as unknown[][]).map((r) =>
      r.map((c) => (c == null ? '' : String(c)))
    );
    const tbl = tableFromGrid(grid);
    if (tbl) out.push(tbl);
    return out;
  }

  // 4. Flow formats via structured.blocks (DOCX, HTML, MD, ODT, RTF, EPUB, FB2, EML, PDF fallback)
  if (structured && Array.isArray(structured.blocks)) {
    collectTablesFromBlocks(structured.blocks as ContentBlock[], out);
    return out;
  }

  // 5. AST output mode
  if (doc.ast) {
    if (doc.ast.type === 'workbook') {
      for (const rawSheet of doc.ast.sheets) {
        const sheet = rawSheet as { name?: string; rows?: unknown[][] };
        if (!Array.isArray(sheet.rows) || !sheet.rows.length) continue;
        const grid = sheet.rows.map((r) =>
          Array.isArray(r) ? r.map((c) => (c == null ? '' : String(c))) : [String(r ?? '')]
        );
        const tbl = tableFromGrid(grid, {
          sourceSheet: typeof sheet.name === 'string' ? sheet.name : undefined,
        });
        if (tbl) out.push(tbl);
      }
      return out;
    }
    if (doc.ast.type === 'flow') {
      collectTablesFromFlowAst(
        doc.ast.blocks as unknown as Record<string, unknown>[],
        out
      );
      return out;
    }
  }

  // 6. Plain-text fallback for CSV / TSV when parsed with output: 'text'
  if (doc.format === 'csv' && doc.text.trim()) {
    const parsed = parseCsv(doc.text);
    const tbl = tableFromGrid(parsed.rows);
    if (tbl) out.push(tbl);
  } else if (doc.format === 'tsv' && doc.text.trim()) {
    const parsed = parseTsv(doc.text);
    const tbl = tableFromGrid(parsed.rows);
    if (tbl) out.push(tbl);
  }

  return out;
}
