import {
  AlignmentType,
  BorderStyle,
  Document,
  ExternalHyperlink,
  FootnoteReferenceRun,
  HeadingLevel,
  ImageRun,
  LevelFormat,
  LineRuleType,
  Packer,
  PageBreak,
  Paragraph,
  StringValueElement,
  Table,
  TableCell,
  TableProperties,
  TableRow,
  TextRun,
  VerticalMergeType,
  WidthType,
  type INumberingOptions,
  type ITableOptions,
} from 'docx';
import type { CanonicalFlowBlock, CanonicalInline, CanonicalTableCell } from '../ir/types.js';
import type { BlockLayout, DocumentLayout } from '../types.js';
import { codeStyleId } from '../utils/code-style.js';
import { QUOTE_STYLE_ID } from '../utils/quote-style.js';
import { sanitizeHref } from '../utils/url.js';

const CAPTION_STYLE = 'Caption';
const MAX_LIST_LEVEL = 8;
const CODE_FONT = 'Consolas';
const TABLE_WIDTH_DXA = 9026;
const MAX_IMAGE_WIDTH_PX = 540;

const TABLE_BORDER = { style: BorderStyle.SINGLE, size: 4, color: '000000' };
const TABLE_BORDERS = {
  top: TABLE_BORDER,
  bottom: TABLE_BORDER,
  left: TABLE_BORDER,
  right: TABLE_BORDER,
};

type ParagraphChildItem = TextRun | ExternalHyperlink | FootnoteReferenceRun | ImageRun | PageBreak;

function twips(pt: number): number {
  return Math.round(pt * 20);
}

const CSS_NORMAL_LINE = 1.15;

function lineSpacing(lineHeight: number): { line: number; lineRule: (typeof LineRuleType)['AUTO'] } {
  return { line: Math.max(1, Math.round((lineHeight / CSS_NORMAL_LINE) * 240)), lineRule: LineRuleType.AUTO };
}

const ALIGN = {
  left: AlignmentType.LEFT,
  center: AlignmentType.CENTER,
  right: AlignmentType.RIGHT,
  justify: AlignmentType.JUSTIFIED,
} as const;

function paragraphLayout(layout: BlockLayout | undefined): Record<string, unknown> {
  if (!layout) return {};
  const out: Record<string, unknown> = {};
  if (layout.align) out.alignment = ALIGN[layout.align];
  const spacing: Record<string, unknown> = {};
  if (layout.spaceBeforePt != null) spacing.before = twips(layout.spaceBeforePt);
  if (layout.spaceAfterPt != null) spacing.after = twips(layout.spaceAfterPt);
  if (layout.lineHeight != null) Object.assign(spacing, lineSpacing(layout.lineHeight));
  if (Object.keys(spacing).length) out.spacing = spacing;
  const indent: Record<string, number> = {};
  if (layout.indentLeftPt) indent.left = twips(layout.indentLeftPt);
  if (layout.indentRightPt) indent.right = twips(layout.indentRightPt);
  if (layout.firstLineIndentPt) {
    if (layout.firstLineIndentPt > 0) indent.firstLine = twips(layout.firstLineIndentPt);
    else indent.hanging = twips(-layout.firstLineIndentPt);
  }
  if (Object.keys(indent).length) out.indent = indent;
  if (layout.pageBreakBefore) out.pageBreakBefore = true;
  return out;
}

function textRunOptions(r: CanonicalInline): Record<string, unknown> {
  return {
    bold: r.bold,
    italics: r.italic,
    strike: r.strike,
    ...(r.underline ? { underline: {} } : {}),
    ...(r.superscript ? { superScript: true } : {}),
    ...(r.subscript ? { subScript: true } : {}),
    ...(r.sizePt ? { size: Math.round(r.sizePt * 2) } : {}),
    ...(r.code ? { font: CODE_FONT } : r.font ? { font: r.font } : {}),
    ...(r.color ? { color: r.color } : {}),
    ...(r.letterSpacingPt ? { characterSpacing: twips(r.letterSpacingPt) } : {}),
    ...(r.href ? { style: 'Hyperlink' } : {}),
  };
}

function textRuns(r: CanonicalInline): TextRun[] {
  const parts = r.text.replace(/\r\n/g, '\n').split('\n');
  return parts.map(
    (part, i) =>
      new TextRun({
        ...textRunOptions(r),
        text: part,
        ...(i > 0 ? { break: 1 } : {}),
      })
  );
}

function runsToChildren(
  runs: CanonicalInline[],
  footnoteIds: Map<string, number>
): ParagraphChildItem[] {
  return runs.flatMap((r): ParagraphChildItem[] => {
    if (r.footnoteRef) {
      const numId = footnoteIds.get(r.footnoteRef);
      if (numId !== undefined) {
        return [new FootnoteReferenceRun(numId)];
      }
    }
    const runsOut = textRuns(r);
    if (r.href) {
      const safe = sanitizeHref(r.href);
      if (safe) {
        return [new ExternalHyperlink({ children: runsOut, link: safe })];
      }
    }
    return runsOut;
  });
}

function createNumbering() {
  const config: Array<INumberingOptions['config'][number]> = [];
  const references = new Map<string, string>();
  let instance = 0;
  return {
    config,
    next(level: number, start = 1) {
      const key = level + ':' + start;
      let reference = references.get(key);
      if (reference === undefined) {
        reference = 'adp-ordered-' + config.length;
        references.set(key, reference);
        config.push({
          reference,
          levels: Array.from({ length: MAX_LIST_LEVEL + 1 }, (_, index) => ({
            level: index,
            format: LevelFormat.DECIMAL,
            text: '%' + (index + 1) + '.',
            start: index === level ? start : 1,
            style: { paragraph: { indent: { left: 720 * (index + 1), hanging: 360 } } },
          })),
        });
      }
      // A new concrete numbering instance restarts even a list with the same start number.
      return { reference, level, instance: instance++ };
    },
  };
}

function listToParagraphs(
  list: Extract<CanonicalFlowBlock, { type: 'list' }>,
  depth: number,
  out: Array<Paragraph | Table>,
  footnoteIds: Map<string, number>,
  numbering: ReturnType<typeof createNumbering>
): void {
  const level = Math.min(depth, MAX_LIST_LEVEL);
  const ordered = list.ordered ? numbering.next(level, list.start) : undefined;
  for (const item of list.items) {
    for (const sub of item) {
      if (sub.type === 'paragraph' || sub.type === 'heading') {
        out.push(
          new Paragraph({
            ...(ordered ? { numbering: ordered } : { bullet: { level } }),
            children: runsToChildren(sub.runs, footnoteIds),
          })
        );
      } else if (sub.type === 'list') {
        listToParagraphs(sub, depth + 1, out, footnoteIds, numbering);
      }
    }
  }
}

function sniffImageDimensions(buf: Buffer): { width: number; height: number } | undefined {
  if (
    buf.length >= 24 &&
    buf[0] === 0x89 &&
    buf[1] === 0x50 &&
    buf[2] === 0x4e &&
    buf[3] === 0x47
  ) {
    const w = buf.readUInt32BE(16);
    const h = buf.readUInt32BE(20);
    if (w > 0 && h > 0) return { width: w, height: h };
  }
  if (buf.length >= 10 && buf.toString('ascii', 0, 3) === 'GIF') {
    const w = buf.readUInt16LE(6);
    const h = buf.readUInt16LE(8);
    if (w > 0 && h > 0) return { width: w, height: h };
  }
  if (buf.length >= 26 && buf[0] === 0x42 && buf[1] === 0x4d) {
    const w = Math.abs(buf.readInt32LE(18));
    const h = Math.abs(buf.readInt32LE(22));
    if (w > 0 && h > 0) return { width: w, height: h };
  }
  if (buf.length >= 4 && buf[0] === 0xff && buf[1] === 0xd8) {
    let i = 2;
    while (i + 8 < buf.length) {
      if (buf[i] !== 0xff) break;
      const marker = buf[i + 1];
      if (marker === 0xd9 || marker === 0xda) break;
      const len = buf.readUInt16BE(i + 2);
      if (marker >= 0xc0 && marker <= 0xc3 && i + 8 < buf.length) {
        const h = buf.readUInt16BE(i + 5);
        const w = buf.readUInt16BE(i + 7);
        if (w > 0 && h > 0) return { width: w, height: h };
      }
      if (len < 2) break;
      i += 2 + len;
    }
  }
  return undefined;
}

function decodeDataUriImage(
  src: string
): { type: 'png' | 'jpg' | 'gif' | 'bmp'; data: Buffer } | null {
  const m = /^data:image\/(png|jpeg|jpg|gif|bmp);base64,([\s\S]+)$/i.exec(src.trim());
  if (!m) return null;
  const rawType = m[1].toLowerCase();
  const type: 'png' | 'jpg' | 'gif' | 'bmp' =
    rawType === 'jpeg' ? 'jpg' : (rawType as 'png' | 'jpg' | 'gif' | 'bmp');
  const data = Buffer.from(m[2].replace(/\s+/g, ''), 'base64');
  if (!data.length) return null;
  return { type, data };
}

function imageBlockToParagraph(
  block: Extract<CanonicalFlowBlock, { type: 'image' }>
): Paragraph | null {
  const decoded = decodeDataUriImage(block.src);
  if (!decoded) return null;
  const sniffed = sniffImageDimensions(decoded.data);
  let width = block.width && block.width > 0 ? Math.round(block.width) : sniffed?.width ?? 200;
  let height = block.height && block.height > 0 ? Math.round(block.height) : sniffed?.height ?? 150;
  if (width > MAX_IMAGE_WIDTH_PX) {
    const scale = MAX_IMAGE_WIDTH_PX / width;
    width = MAX_IMAGE_WIDTH_PX;
    height = Math.max(1, Math.round(height * scale));
  }
  width = Math.max(1, width);
  height = Math.max(1, height);

  const alt = block.alt?.trim();
  return new Paragraph({
    children: [
      new ImageRun({
        type: decoded.type,
        data: decoded.data,
        transformation: { width, height },
        ...(alt ? { altText: { name: alt, description: alt, title: alt } } : {}),
      }),
    ],
  });
}

function collectFootnotes(blocks: CanonicalFlowBlock[]): {
  footnoteIds: Map<string, number>;
  footnotes: Record<number, { children: Paragraph[] }>;
} {
  const footnoteIds = new Map<string, number>();
  const defs: Array<{ id: string; blocks: CanonicalFlowBlock[] }> = [];

  const walk = (list: CanonicalFlowBlock[]) => {
    for (const b of list) {
      if (b.type === 'footnote_def') {
        if (!footnoteIds.has(b.id)) {
          footnoteIds.set(b.id, footnoteIds.size + 1);
          defs.push({ id: b.id, blocks: b.blocks });
        }
      } else if (b.type === 'blockquote') {
        walk(b.blocks);
      }
    }
  };
  walk(blocks);

  const footnotes: Record<number, { children: Paragraph[] }> = {};
  for (const def of defs) {
    const numId = footnoteIds.get(def.id)!;
    const paras: Paragraph[] = [];
    for (const inner of def.blocks) {
      if (inner.type === 'paragraph' || inner.type === 'heading') {
        paras.push(new Paragraph({ children: runsToChildren(inner.runs, footnoteIds) }));
      }
    }
    if (!paras.length) paras.push(new Paragraph(' '));
    footnotes[numId] = { children: paras };
  }

  return { footnoteIds, footnotes };
}

export type DocxWriteOptions = {
  layout?: DocumentLayout;
};

export async function writeDocxFromBlocks(
  blocks: CanonicalFlowBlock[],
  options: DocxWriteOptions = {}
): Promise<Buffer> {
  const docLayout = options.layout ?? {};
  const { footnoteIds, footnotes } = collectFootnotes(blocks);
  const children: Array<Paragraph | Table> = [];
  const numbering = createNumbering();

  for (const b of blocks) {
    if (b.type === 'heading') {
      const level = Math.min(6, Math.max(1, b.level));
      const map = [
        HeadingLevel.HEADING_1,
        HeadingLevel.HEADING_2,
        HeadingLevel.HEADING_3,
        HeadingLevel.HEADING_4,
        HeadingLevel.HEADING_5,
        HeadingLevel.HEADING_6,
      ] as const;
      children.push(
        new Paragraph({
          heading: map[level - 1],
          ...paragraphLayout(b.layout),
          children: runsToChildren(b.runs, footnoteIds),
        })
      );
    } else if (b.type === 'paragraph') {
      children.push(
        new Paragraph({ ...paragraphLayout(b.layout), children: runsToChildren(b.runs, footnoteIds) })
      );
    } else if (b.type === 'code') {
      children.push(
        new Paragraph({
          style: codeStyleId(b.language),
          children: codeLineRuns(b.text),
        })
      );
    } else if (b.type === 'thematic_break') {
      children.push(
        new Paragraph({
          border: { bottom: { style: BorderStyle.SINGLE, size: 6, space: 1 } },
        })
      );
    } else if (b.type === 'page_break') {
      children.push(new Paragraph({ children: [new PageBreak()] }));
    } else if (b.type === 'image') {
      const p = imageBlockToParagraph(b);
      if (p) children.push(p);
    } else if (b.type === 'footnote_def') {
      // Collected into Document.footnotes above.
    } else if (b.type === 'blockquote') {
      for (const inner of b.blocks) {
        if (inner.type === 'paragraph' || inner.type === 'heading') {
          children.push(
            new Paragraph({
              style: QUOTE_STYLE_ID,
              ...paragraphLayout(inner.layout),
              indent: {
                left: 720 + (inner.layout?.indentLeftPt ? twips(inner.layout.indentLeftPt) : 0),
              },
              children: runsToChildren(inner.runs, footnoteIds),
            })
          );
        }
      }
    } else if (b.type === 'table') {
      if (b.caption) {
        children.push(new Paragraph({
          style: CAPTION_STYLE,
          keepNext: true,
          children: textRuns({ text: b.caption }),
        }));
      }
      children.push(tableFromCanonical(b, footnoteIds));
    } else if (b.type === 'list') {
      listToParagraphs(b, 0, children, footnoteIds, numbering);
    }
  }

  const codeStyles = collectCodeStyles(blocks);
  const defaultRun: Record<string, unknown> = {};
  if (docLayout.font) defaultRun.font = docLayout.font;
  if (docLayout.sizePt) defaultRun.size = Math.round(docLayout.sizePt * 2);
  if (docLayout.color) defaultRun.color = docLayout.color;
  const defaultParagraph: Record<string, unknown> = {};
  if (docLayout.lineHeight != null) defaultParagraph.spacing = lineSpacing(docLayout.lineHeight);
  const hasDefaults = Object.keys(defaultRun).length || Object.keys(defaultParagraph).length;

  const doc = new Document({
    ...(Object.keys(footnotes).length ? { footnotes } : {}),
    styles: {
      ...(hasDefaults
        ? {
            default: {
              document: {
                ...(Object.keys(defaultRun).length ? { run: defaultRun } : {}),
                ...(Object.keys(defaultParagraph).length ? { paragraph: defaultParagraph } : {}),
              },
            },
          }
        : {}),
      paragraphStyles: [
        ...codeStyles.map((id) => ({
          id,
          name: id === 'ADPCode' ? 'ADP Code' : id.replace(/^ADPCode_/, 'ADP Code '),
          basedOn: 'Normal',
          next: 'Normal',
          quickStyle: true,
          run: { font: CODE_FONT, size: 20 },
          paragraph: { shading: { type: 'clear' as const, fill: 'F5F5F5' } },
        })),
        {
          id: QUOTE_STYLE_ID,
          name: 'ADP Quote',
          basedOn: 'Normal',
          next: 'Normal',
          quickStyle: true,
          paragraph: { indent: { left: 720 } },
        },
        {
          id: CAPTION_STYLE,
          name: 'Caption',
          basedOn: 'Normal',
          next: 'Normal',
          run: { italics: true },
          paragraph: { keepNext: true },
        },
      ] as never,
    },
    numbering: { config: numbering.config },
    sections: [
      {
        ...sectionProperties(docLayout),
        children: children.length ? children : [new Paragraph(' ')],
      },
    ],
  });
  return Packer.toBuffer(doc);
}

function sectionProperties(layout: DocumentLayout): Record<string, unknown> {
  const p = layout.page;
  if (!p) return {};
  const page: Record<string, unknown> = {};
  if (p.widthPt && p.heightPt) {
    const landscape = p.widthPt > p.heightPt;
    page.size = {
      width: twips(Math.min(p.widthPt, p.heightPt)),
      height: twips(Math.max(p.widthPt, p.heightPt)),
      ...(landscape ? { orientation: 'landscape' } : {}),
    };
  }
  const margin: Record<string, number> = {};
  if (p.marginTopPt != null) margin.top = twips(p.marginTopPt);
  if (p.marginRightPt != null) margin.right = twips(p.marginRightPt);
  if (p.marginBottomPt != null) margin.bottom = twips(p.marginBottomPt);
  if (p.marginLeftPt != null) margin.left = twips(p.marginLeftPt);
  if (Object.keys(margin).length) page.margin = margin;
  return Object.keys(page).length ? { properties: { page } } : {};
}

function collectCodeStyles(blocks: CanonicalFlowBlock[]): string[] {
  const ids = new Set<string>(['ADPCode']);
  const walk = (list: CanonicalFlowBlock[]) => {
    for (const b of list) {
      if (b.type === 'code') ids.add(codeStyleId(b.language));
      else if (b.type === 'blockquote') walk(b.blocks);
      else if (b.type === 'list') {
        for (const item of b.items) walk(item);
      }
    }
  };
  walk(blocks);
  return [...ids];
}

function codeLineRuns(text: string): TextRun[] {
  const lines = text.replace(/\r\n/g, '\n').split('\n');
  const runs: TextRun[] = [];
  for (let i = 0; i < lines.length; i++) {
    if (i > 0) runs.push(new TextRun({ break: 1 }));
    runs.push(new TextRun({ text: lines[i], font: CODE_FONT }));
  }
  if (!runs.length) runs.push(new TextRun({ text: ' ', font: CODE_FONT }));
  return runs;
}

function measureTableCols(rows: CanonicalTableCell[][]): number {
  const active = new Map<number, { colspan: number; remaining: number }>();
  let maxCols = 1;
  for (const row of rows) {
    let col = 0;
    const consumeContinuations = () => {
      while (active.has(col)) {
        const m = active.get(col)!;
        const cs = m.colspan;
        if (m.remaining <= 1) active.delete(col);
        else m.remaining--;
        col += cs;
      }
    };
    for (const cell of row) {
      consumeContinuations();
      const cs = Math.max(1, cell.colspan ?? 1);
      const rs = Math.max(1, cell.rowspan ?? 1);
      if (rs > 1) {
        active.set(col, { colspan: cs, remaining: rs - 1 });
      }
      col += cs;
    }
    consumeContinuations();
    for (const [k, m] of [...active.entries()]) {
      if (k >= col) {
        col = Math.max(col, k + m.colspan);
        if (m.remaining <= 1) active.delete(k);
        else m.remaining--;
      }
    }
    if (col > maxCols) maxCols = col;
  }
  return maxCols;
}

class CaptionedTable extends Table {
  constructor(options: ITableOptions, caption: string | undefined) {
    super(options);
    if (!caption) return;
    // docx does not expose tblCaption in ITableOptions. Add the native
    // table property while keeping the table/grid/rows generated by docx.
    const properties = this.root.find((child) => child instanceof TableProperties);
    if (!(properties instanceof TableProperties)) throw new Error('DOCX table properties are missing');
    properties.addChildElement(new StringValueElement('w:tblCaption', caption));
  }
}

function tableFromCanonical(
  block: Extract<CanonicalFlowBlock, { type: 'table' }>,
  footnoteIds: Map<string, number>
): Table {
  const colCount = measureTableCols(block.rows);
  const colWidth = Math.max(1, Math.floor(TABLE_WIDTH_DXA / colCount));
  const columnWidths = Array.from({ length: colCount }, () => colWidth);
  const headerRows = block.headerRows ?? 0;

  const activeMerges = new Map<number, { colspan: number; remaining: number }>();

  const tableRows = block.rows.map((row, rowIdx) => {
    const outCells: TableCell[] = [];
    let col = 0;

    const emitPendingContinuations = () => {
      while (activeMerges.has(col)) {
        const m = activeMerges.get(col)!;
        outCells.push(
          new TableCell({
            borders: TABLE_BORDERS,
            width: { size: colWidth * m.colspan, type: WidthType.DXA },
            ...(m.colspan > 1 ? { columnSpan: m.colspan } : {}),
            verticalMerge: VerticalMergeType.CONTINUE,
            children: [new Paragraph('')],
          })
        );
        if (m.remaining <= 1) activeMerges.delete(col);
        else m.remaining--;
        col += m.colspan;
      }
    };

    for (const cell of row) {
      emitPendingContinuations();
      const cs = Math.max(1, cell.colspan ?? 1);
      const rs = Math.max(1, cell.rowspan ?? 1);
      outCells.push(
        new TableCell({
          borders: TABLE_BORDERS,
          width: { size: colWidth * cs, type: WidthType.DXA },
          ...(cs > 1 ? { columnSpan: cs } : {}),
          ...(rs > 1 ? { verticalMerge: VerticalMergeType.RESTART } : {}),
          children: cellParagraphs(cell, footnoteIds),
        })
      );
      if (rs > 1) {
        activeMerges.set(col, { colspan: cs, remaining: rs - 1 });
      }
      col += cs;
    }

    while (col < colCount) {
      if (activeMerges.has(col)) {
        emitPendingContinuations();
      } else {
        outCells.push(
          new TableCell({
            borders: TABLE_BORDERS,
            width: { size: colWidth, type: WidthType.DXA },
            children: [new Paragraph(' ')],
          })
        );
        col++;
      }
    }

    const isHeaderRow =
      rowIdx < headerRows || (row.length > 0 && row.every((c) => c.isHeader === true));

    return new TableRow({
      ...(isHeaderRow ? { tableHeader: true } : {}),
      children: outCells,
    });
  });

  return new CaptionedTable({
    width: { size: TABLE_WIDTH_DXA, type: WidthType.DXA },
    columnWidths,
    rows: tableRows,
  }, block.caption);
}

function splitRunsOnNewlines(runs: CanonicalInline[]): CanonicalInline[][] {
  const lines: CanonicalInline[][] = [[]];
  for (const run of runs) {
    const parts = (run.text ?? '').replace(/\r\n/g, '\n').split('\n');
    parts.forEach((part, i) => {
      if (i > 0) lines.push([]);
      if (part || lines[lines.length - 1].length === 0) {
        lines[lines.length - 1].push({ ...run, text: part });
      }
    });
  }
  return lines.length ? lines : [[]];
}

function cellParagraphs(
  cell: CanonicalTableCell,
  footnoteIds: Map<string, number>
): Paragraph[] {
  const alignOpt = cell.align ? { alignment: ALIGN[cell.align] } : {};
  if (cell.runs?.length) {
    return splitRunsOnNewlines(cell.runs).map(
      (runs) =>
        new Paragraph({
          ...alignOpt,
          children: runsToChildren(runs.length ? runs : [{ text: ' ' }], footnoteIds),
        })
    );
  }
  const lines = (cell.text || ' ').replace(/\r\n/g, '\n').split('\n');
  return lines.map(
    (line) =>
      new Paragraph({
        ...alignOpt,
        children: [new TextRun({ text: line.length ? line : ' ' })],
      })
  );
}
