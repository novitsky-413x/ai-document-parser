import type {
  ContentBlock,
  DocxStructured,
  InlineRun,
  PptxStructured,
  SpreadsheetStructured,
  TableCell,
} from '../types.js';
import type {
  CanonicalDocument,
  CanonicalFlowBlock,
  CanonicalInline,
  CanonicalPresentation,
  CanonicalTableCell,
  CanonicalWorkbook,
  ParsedCanonical,
} from './types.js';

function runsToPlain(runs: CanonicalInline[] | InlineRun[]): string {
  return runs.map((r) => r.text).join('');
}

function flattenFlowBlocks(blocks: CanonicalFlowBlock[]): string[] {
  const out: string[] = [];
  for (const b of blocks) {
    if (b.type === 'heading' || b.type === 'paragraph') {
      const t = runsToPlain(b.runs).trim();
      if (t && !/^\[\^[\w-]+\]:/.test(t)) out.push(t);
    } else if (b.type === 'list') {
      for (const item of b.items) out.push(...flattenFlowBlocks(item));
    } else if (b.type === 'table') {
      for (const row of b.rows) {
        const line = row.map((c) => c.text.trim()).join(' | ');
        if (line.replace(/\s*\|\s*/g, '').trim()) out.push(line);
      }
    } else if (b.type === 'code') {
      const t = b.text.trim();
      if (t) out.push(t);
    } else if (b.type === 'blockquote') {
      out.push(...flattenFlowBlocks(b.blocks));
    }
  }
  return out;
}

function listToContentBlocks(
  list: Extract<CanonicalFlowBlock, { type: 'list' }>,
  depth: number
): ContentBlock[] {
  const out: ContentBlock[] = [];
  for (const [itemIdx, item] of list.items.entries()) {
    const runs: InlineRun[] = [];
    for (const x of item) {
      if (x.type === 'paragraph' || x.type === 'heading') {
        if (runs.length) runs.push({ text: ' ' });
        runs.push(...x.runs);
      }
    }
    if (runs.length) {
      out.push({
        type: 'list_item',
        level: depth,
        ordered: list.ordered,
        runs,
        ...(itemIdx === 0 && list.start !== undefined ? { start: list.start } : {}),
      });
    }
    for (const x of item) {
      if (x.type === 'list') out.push(...listToContentBlocks(x, depth + 1));
      else if (x.type !== 'paragraph' && x.type !== 'heading') {
        out.push(...flowBlockToContentBlock(x));
      }
    }
  }
  return out;
}

export function canonicalCellToTableCell(c: CanonicalTableCell): TableCell {
  const cell: TableCell = { text: c.text };
  if (c.runs?.length) cell.runs = c.runs;
  if (c.colspan && c.colspan > 1) cell.colspan = c.colspan;
  if (c.rowspan && c.rowspan > 1) cell.rowspan = c.rowspan;
  if (c.isHeader) cell.isHeader = true;
  if (c.align) cell.align = c.align;
  return cell;
}

function tableCellToCanonical(c: TableCell): CanonicalTableCell {
  const cell: CanonicalTableCell = { text: c.text };
  if (c.runs?.length) cell.runs = c.runs;
  if (c.colspan && c.colspan > 1) cell.colspan = c.colspan;
  if (c.rowspan && c.rowspan > 1) cell.rowspan = c.rowspan;
  if (c.isHeader) cell.isHeader = true;
  if (c.align) cell.align = c.align;
  return cell;
}

function flowBlockToContentBlock(b: CanonicalFlowBlock): ContentBlock[] {
  switch (b.type) {
    case 'heading':
      return [{ type: 'heading', level: b.level, runs: b.runs, ...(b.layout ? { layout: b.layout } : {}) }];
    case 'paragraph':
      return [{ type: 'paragraph', runs: b.runs, ...(b.layout ? { layout: b.layout } : {}) }];
    case 'code':
      return [{ type: 'code', text: b.text, language: b.language }];
    case 'thematic_break':
      return [{ type: 'thematic_break' }];
    case 'page_break':
      return [{ type: 'page_break' }];
    case 'image':
      return [
        {
          type: 'image',
          src: b.src,
          ...(b.alt !== undefined ? { alt: b.alt } : {}),
          ...(b.mediaType ? { mediaType: b.mediaType } : {}),
          ...(b.width ? { width: b.width } : {}),
          ...(b.height ? { height: b.height } : {}),
        },
      ];
    case 'footnote_def':
      return [{ type: 'footnote_def', id: b.id, blocks: b.blocks.flatMap(flowBlockToContentBlock) }];
    case 'list':
      return listToContentBlocks(b, 0);
    case 'table':
      return [
        {
          type: 'table',
          rows: b.rows.map((row) => row.map((c) => c.text)),
          cells: b.rows.map((row) => row.map(canonicalCellToTableCell)),
          ...(b.headerRows !== undefined ? { headerRows: b.headerRows } : {}),
          ...(b.caption ? { caption: b.caption } : {}),
        },
      ];
    case 'blockquote':
      return [{ type: 'blockquote', blocks: b.blocks.flatMap(flowBlockToContentBlock) }];
    default:
      return [];
  }
}

export function flowToContentBlocks(blocks: CanonicalFlowBlock[]): ContentBlock[] {
  return blocks.flatMap(flowBlockToContentBlock);
}

export function workbookToSpreadsheetStructured(
  doc: CanonicalWorkbook
): SpreadsheetStructured {
  const sheets: SpreadsheetStructured['sheets'] = {};
  for (const s of doc.sheets) {
    sheets[s.name] = s.rows;
  }
  return { format: doc.format as 'xlsx' | 'xls' | 'ods', sheets };
}

export function presentationToPptxStructured(
  doc: CanonicalPresentation
): PptxStructured {
  const slides: string[][] = [];
  const blocks: ContentBlock[] = [];
  for (const slide of doc.slides) {
    const texts: string[] = [];
    if (slide.title?.length) texts.push(runsToPlain(slide.title));
    for (const b of slide.body) {
      if (b.type === 'paragraph' || b.type === 'heading') {
        texts.push(runsToPlain(b.runs));
      }
    }
    slides.push(texts);
    blocks.push({
      type: 'heading',
      level: 2,
      runs: [{ text: `Slide ${slide.index + 1}` }],
    });
    if (slide.title?.length) {
      blocks.push({ type: 'heading', level: 3, runs: slide.title });
    }
    blocks.push(...flowToContentBlocks(slide.body));
  }
  return { format: 'pptx', slides, blocks };
}

export function flowToDocxStructured(
  doc: Extract<CanonicalDocument, { kind: 'flow' }>
): DocxStructured {
  const blocks = flowToContentBlocks(doc.blocks);
  return {
    format: 'docx',
    paragraphs: flattenFlowBlocks(doc.blocks),
    blocks,
  };
}

export function canonicalToPlainText(doc: CanonicalDocument): string {
  if (doc.kind === 'flow') return flattenFlowBlocks(doc.blocks).join('\n\n');
  if (doc.kind === 'workbook') {
    return doc.sheets
      .map((s) => {
        const csv = s.rows.map((r) => r.map((c) => String(c ?? '')).join(',')).join('\n');
        return `## ${s.name}\n${csv}`;
      })
      .join('\n\n');
  }
  return doc.slides
    .map((s, i) => {
      const lines = [
        s.title ? runsToPlain(s.title) : '',
        ...s.body
          .filter((b) => b.type === 'paragraph' || b.type === 'heading')
          .map((b) => runsToPlain(b.runs)),
      ].filter(Boolean);
      return `## Slide ${i + 1}\n${lines.join('\n')}`;
    })
    .join('\n\n');
}

export function canonicalToStructured(doc: CanonicalDocument): Record<string, unknown> {
  if (doc.kind === 'flow') {
    const blocks = flowToContentBlocks(doc.blocks);
    return {
      format: doc.format,
      paragraphs: flattenFlowBlocks(doc.blocks),
      blocks,
      ...(doc.raw != null ? { raw: doc.raw } : {}),
      ...(doc.title ? { title: doc.title } : {}),
      ...(doc.chapters?.length ? { chapters: doc.chapters } : {}),
    };
  }
  if (doc.kind === 'workbook') {
    return workbookToSpreadsheetStructured(doc) as unknown as Record<string, unknown>;
  }
  return presentationToPptxStructured(doc) as unknown as Record<string, unknown>;
}

type FlatListItem = { level: number; ordered?: boolean; start?: number; runs: InlineRun[] };

/** Build one or more (possibly nested) canonical lists from flat list items with levels. */
function buildNestedLists(
  items: FlatListItem[],
  depth: number
): Array<Extract<CanonicalFlowBlock, { type: 'list' }>> {
  const lists: Array<Extract<CanonicalFlowBlock, { type: 'list' }>> = [];
  let i = 0;
  while (i < items.length) {
    const curOrdered = Boolean(items[i].ordered);
    const list: Extract<CanonicalFlowBlock, { type: 'list' }> = {
      type: 'list',
      ordered: curOrdered || undefined,
      items: [],
    };
    if (items[i].level <= depth && items[i].start !== undefined) list.start = items[i].start;
    while (i < items.length) {
      if (items[i].level <= depth) {
        if (list.items.length > 0 && (Boolean(items[i].ordered) !== curOrdered || items[i].start !== undefined)) {
          break;
        }
        list.items.push([{ type: 'paragraph', runs: items[i].runs }]);
        i++;
      } else {
        const sub: FlatListItem[] = [];
        while (i < items.length && items[i].level > depth) {
          sub.push(items[i]);
          i++;
        }
        const nestedLists = buildNestedLists(sub, depth + 1);
        if (list.items.length) list.items[list.items.length - 1].push(...nestedLists);
        else list.items.push(nestedLists);
      }
    }
    lists.push(list);
  }
  return lists;
}

export function contentBlocksToFlow(blocks: ContentBlock[]): CanonicalFlowBlock[] {
  const out: CanonicalFlowBlock[] = [];
  let listBuf: FlatListItem[] = [];

  const flushList = () => {
    if (listBuf.length) {
      out.push(...buildNestedLists(listBuf, 0));
      listBuf = [];
    }
  };

  for (const b of blocks) {
    if (b.type === 'list_item') {
      listBuf.push({
        level: Math.max(0, b.level),
        ordered: b.ordered,
        ...(b.start !== undefined ? { start: b.start } : {}),
        runs: b.runs,
      });
      continue;
    }
    flushList();
    if (b.type === 'heading')
      out.push({
        type: 'heading',
        level: b.level,
        runs: b.runs,
        ...(b.layout ? { layout: b.layout } : {}),
      });
    else if (b.type === 'paragraph')
      out.push({ type: 'paragraph', runs: b.runs, ...(b.layout ? { layout: b.layout } : {}) });
    else if (b.type === 'table') {
      const rows: CanonicalTableCell[][] = b.cells?.length
        ? b.cells.map((row) => row.map(tableCellToCanonical))
        : b.rows.map((row, rIdx) =>
            row.map((text) => ({ text, ...(rIdx === 0 ? { isHeader: true } : {}) }))
          );
      out.push({
        type: 'table',
        headerRows: b.headerRows ?? (b.cells ? undefined : 1),
        ...(b.caption ? { caption: b.caption } : {}),
        rows,
      });
    } else if (b.type === 'thematic_break') out.push({ type: 'thematic_break' });
    else if (b.type === 'page_break') out.push({ type: 'page_break' });
    else if (b.type === 'image')
      out.push({
        type: 'image',
        src: b.src,
        ...(b.alt !== undefined ? { alt: b.alt } : {}),
        ...(b.mediaType ? { mediaType: b.mediaType } : {}),
        ...(b.width ? { width: b.width } : {}),
        ...(b.height ? { height: b.height } : {}),
      });
    else if (b.type === 'footnote_def')
      out.push({
        type: 'footnote_def',
        id: b.id,
        blocks: contentBlocksToFlow(b.blocks),
      });
    else if (b.type === 'code') out.push({ type: 'code', text: b.text, language: b.language });
    else if (b.type === 'blockquote')
      out.push({ type: 'blockquote', blocks: contentBlocksToFlow(b.blocks) });
  }
  flushList();
  return out;
}

export function buildParsedCanonical(
  doc: CanonicalDocument,
  warnings: ParsedCanonical['warnings'] = []
): ParsedCanonical {
  return {
    canonical: doc,
    warnings,
    structured: canonicalToStructured(doc),
    plainText: canonicalToPlainText(doc),
  };
}
