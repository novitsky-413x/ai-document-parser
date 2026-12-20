import type {
  ContentBlock,
  ConversionFidelity,
  ConversionLoss,
  ConvertFormat,
  InlineRun,
} from '../types.js';

interface FeatureCounts {
  mergedTableCells: number;
  tables: number;
  tableRichCells: number;
  embeddedImages: number;
  externalImages: number;
  footnotes: number;
  nestedListItems: number;
  hyperlinks: number;
  inlineFormatting: number;
  richInlineOnly: number; // underline, superscript, subscript (not native in pure GFM)
  pageBreaks: number;
  listStarts: number;
  tableCaptions: number;
}

const DATA_IMAGE_RE = /^data:image\/(png|jpeg|jpg|gif|bmp|webp|svg\+xml);base64,/i;
const DOCX_EMBEDDABLE_IMAGE_RE = /^data:image\/(png|jpeg|jpg|gif|bmp);base64,/i;

function scanRuns(runs: InlineRun[], counts: FeatureCounts, footnoteRefsSeen: Set<string>): void {
  for (const r of runs) {
    if (r.href) counts.hyperlinks++;
    if (r.bold || r.italic || r.strike || r.code || r.underline || r.superscript || r.subscript) {
      counts.inlineFormatting++;
    }
    if (r.underline || r.superscript || r.subscript) {
      counts.richInlineOnly++;
    }
    if (r.footnoteRef) {
      footnoteRefsSeen.add(r.footnoteRef);
    }
  }
}

function scanBlocks(
  blocks: ContentBlock[],
  counts: FeatureCounts,
  footnoteDefsSeen: Set<string>,
  footnoteRefsSeen: Set<string>
): void {
  for (const b of blocks) {
    if (b.type === 'heading' || b.type === 'paragraph') {
      scanRuns(b.runs, counts, footnoteRefsSeen);
      if (b.layout?.pageBreakBefore) counts.pageBreaks++;
    } else if (b.type === 'list_item') {
      if (b.level > 0) counts.nestedListItems++;
      if (b.ordered && b.start !== undefined && b.start !== 1) counts.listStarts++;
      scanRuns(b.runs, counts, footnoteRefsSeen);
    } else if (b.type === 'table') {
      counts.tables++;
      if (b.caption) counts.tableCaptions++;
      if (b.cells) {
        for (const row of b.cells) {
          for (const cell of row) {
            if ((cell.colspan ?? 1) > 1 || (cell.rowspan ?? 1) > 1) {
              counts.mergedTableCells++;
            }
            if (cell.align || cell.runs?.some((r) => r.bold || r.italic || r.href || r.code || r.underline || r.strike)) {
              counts.tableRichCells++;
            }
            if (cell.runs) scanRuns(cell.runs, counts, footnoteRefsSeen);
          }
        }
      }
    } else if (b.type === 'image') {
      if (DATA_IMAGE_RE.test(b.src)) counts.embeddedImages++;
      else counts.externalImages++;
    } else if (b.type === 'page_break') {
      counts.pageBreaks++;
    } else if (b.type === 'footnote_def') {
      footnoteDefsSeen.add(b.id);
      scanBlocks(b.blocks, counts, footnoteDefsSeen, footnoteRefsSeen);
    } else if (b.type === 'blockquote') {
      scanBlocks(b.blocks, counts, footnoteDefsSeen, footnoteRefsSeen);
    }
  }
}

/**
 * Inspect source blocks and report features that cannot be represented faithfully
 * in `targetFormat`. Returns an empty array when conversion is structurally lossless.
 */
export function analyzeConversionLosses(
  blocks: ContentBlock[],
  targetFormat: ConvertFormat
): ConversionLoss[] {
  const counts: FeatureCounts = {
    mergedTableCells: 0,
    tables: 0,
    tableRichCells: 0,
    embeddedImages: 0,
    externalImages: 0,
    footnotes: 0,
    nestedListItems: 0,
    hyperlinks: 0,
    inlineFormatting: 0,
    richInlineOnly: 0,
    pageBreaks: 0,
    listStarts: 0,
    tableCaptions: 0,
  };
  const footnoteDefsSeen = new Set<string>();
  const footnoteRefsSeen = new Set<string>();
  scanBlocks(blocks, counts, footnoteDefsSeen, footnoteRefsSeen);
  counts.footnotes = Math.max(footnoteDefsSeen.size, footnoteRefsSeen.size);

  const losses: ConversionLoss[] = [];
  const add = (code: ConversionLoss['code'], feature: string, count: number, message: string) => {
    if (count > 0) {
      losses.push({ code, feature, count, message, targetFormat });
    }
  };

  if (targetFormat === 'html') {
    // HTML preserves merged tables, rich table cells, embedded/external images,
    // footnotes, nested lists, hyperlinks, inline formatting, and page breaks.
    return losses;
  }

  // HTML and DOCX preserve list starts and captions natively.
  if (targetFormat !== 'docx') {
    add(
      'LIST_START_NUMBER_DROPPED',
      'list_start_numbers',
      counts.listStarts,
      `${counts.listStarts} ordered list(s) lost their custom start number in ${targetFormat}.`
    );
    add(
      'TABLE_CAPTION_DROPPED',
      'table_captions',
      counts.tableCaptions,
      `${counts.tableCaptions} table caption(s) were dropped in ${targetFormat}.`
    );
  }

  if (targetFormat === 'docx') {
    // DOCX preserves merged tables, rich cells, footnotes, nested lists, hyperlinks,
    // inline formatting, page breaks, and PNG/JPG/GIF/BMP data-URI images.
    let unembeddableImages = 0;
    const walkImages = (list: ContentBlock[]) => {
      for (const b of list) {
        if (b.type === 'image' && !DOCX_EMBEDDABLE_IMAGE_RE.test(b.src)) {
          unembeddableImages++;
        } else if (b.type === 'blockquote' || b.type === 'footnote_def') {
          walkImages(b.blocks);
        }
      }
    };
    walkImages(blocks);
    add(
      'EMBEDDED_IMAGES_DROPPED',
      'images',
      unembeddableImages,
      `${unembeddableImages} image(s) could not be embedded in DOCX (only PNG/JPEG/GIF/BMP data URIs are embedded).`,
    );
    return losses;
  }

  if (targetFormat === 'md') {
    add(
      'MERGED_TABLE_CELLS_FLATTENED',
      'merged_table_cells',
      counts.mergedTableCells,
      `${counts.mergedTableCells} merged table cell(s) (colspan/rowspan) were flattened because Markdown tables do not support merged cells.`
    );
    add(
      'EMBEDDED_IMAGES_DROPPED',
      'embedded_images',
      counts.embeddedImages,
      `${counts.embeddedImages} embedded binary image(s) were replaced with alt-text placeholders in Markdown.`
    );
    add(
      'PAGE_BREAKS_DROPPED',
      'page_breaks',
      counts.pageBreaks,
      `${counts.pageBreaks} page break(s) cannot be represented in Markdown.`
    );
    add(
      'INLINE_FORMATTING_DROPPED',
      'underline_sup_sub',
      counts.richInlineOnly,
      `${counts.richInlineOnly} inline run(s) with underline/superscript/subscript were downgraded to plain text in Markdown.`
    );
    return losses;
  }

  if (targetFormat === 'text' || targetFormat === 'chunks' || targetFormat === 'csv') {
    const label = targetFormat === 'csv' ? 'CSV' : targetFormat === 'chunks' ? 'plain-text chunks' : 'plain text';
    add(
      'MERGED_TABLE_CELLS_FLATTENED',
      'merged_table_cells',
      counts.mergedTableCells,
      `${counts.mergedTableCells} merged table cell(s) were flattened in ${label}.`
    );
    if (targetFormat !== 'csv') {
      add(
        'TABLES_FLATTENED',
        'tables',
        counts.tables,
        `${counts.tables} table(s) were flattened to plain text in ${label}.`
      );
    }
    add(
      'EMBEDDED_IMAGES_DROPPED',
      'images',
      counts.embeddedImages + counts.externalImages,
      `${counts.embeddedImages + counts.externalImages} image(s) were dropped in ${label}.`
    );
    add(
      'FOOTNOTES_DEGRADED',
      'footnotes',
      counts.footnotes,
      `${counts.footnotes} footnote(s) were degraded or omitted in ${label}.`
    );
    add(
      'NESTED_LIST_FLATTENED',
      'nested_lists',
      counts.nestedListItems,
      `${counts.nestedListItems} nested list item(s) lost hierarchy in ${label}.`
    );
    add(
      'HYPERLINKS_DROPPED',
      'hyperlinks',
      counts.hyperlinks,
      `${counts.hyperlinks} hyperlink(s) lost target URLs in ${label}.`
    );
    add(
      'INLINE_FORMATTING_DROPPED',
      'inline_formatting',
      counts.inlineFormatting,
      `${counts.inlineFormatting} formatted inline run(s) lost styling in ${label}.`
    );
    add(
      'PAGE_BREAKS_DROPPED',
      'page_breaks',
      counts.pageBreaks,
      `${counts.pageBreaks} page break(s) were dropped in ${label}.`
    );
    return losses;
  }

  // Secondary flow targets (rtf, odt, epub, fb2)
  add(
    'MERGED_TABLE_CELLS_FLATTENED',
    'merged_table_cells',
    counts.mergedTableCells,
    `${counts.mergedTableCells} merged table cell(s) were flattened in ${targetFormat.toUpperCase()}.`
  );
  add(
    'EMBEDDED_IMAGES_DROPPED',
    'images',
    counts.embeddedImages + counts.externalImages,
    `${counts.embeddedImages + counts.externalImages} image(s) were not embedded in ${targetFormat.toUpperCase()}.`
  );
  add(
    'FOOTNOTES_DEGRADED',
    'footnotes',
    counts.footnotes,
    `${counts.footnotes} footnote(s) were degraded in ${targetFormat.toUpperCase()}.`
  );
  add(
    'PAGE_BREAKS_DROPPED',
    'page_breaks',
    counts.pageBreaks,
    `${counts.pageBreaks} page break(s) were dropped in ${targetFormat.toUpperCase()}.`
  );
  return losses;
}

export function fidelityFromLosses(losses: ConversionLoss[]): ConversionFidelity {
  return losses.length === 0 ? 'lossless' : 'lossy';
}
