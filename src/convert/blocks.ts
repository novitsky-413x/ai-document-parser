import type { ContentBlock, InlineRun, TableCell } from '../types.js';
import { escapeHtml } from '../utils/text.js';
import { sanitizeHref } from '../utils/url.js';

export type { ContentBlock, InlineRun };

const SAFE_DATA_IMAGE_RE = /^data:image\/(png|jpeg|jpg|gif|webp|bmp|svg\+xml);base64,[A-Za-z0-9+/=\s]+$/i;

function sanitizeImageSrc(src: string): string | undefined {
  const trimmed = src.trim();
  if (!trimmed) return undefined;
  if (SAFE_DATA_IMAGE_RE.test(trimmed)) return trimmed.replace(/\s+/g, '');
  return sanitizeHref(trimmed);
}

export function runsToPlain(runs: InlineRun[]): string {
  return runs.map((r) => r.text).join('');
}

export function flattenBlocksToParagraphs(blocks: ContentBlock[]): string[] {
  const out: string[] = [];
  for (const b of blocks) {
    if (b.type === 'heading' || b.type === 'paragraph' || b.type === 'list_item') {
      const t = runsToPlain(b.runs).trim();
      // Keep edit targets free of GFM footnote definition lines.
      if (t && !/^\[\^[\w-]+\]:/.test(t)) out.push(t);
    } else if (b.type === 'table') {
      for (const row of b.rows) {
        const line = row.map((c) => String(c ?? '').trim()).join(' | ');
        if (line.replace(/\s*\|\s*/g, '').trim()) out.push(line);
      }
    } else if (b.type === 'code') {
      const t = b.text.trim();
      if (t) out.push(t);
    } else if (b.type === 'blockquote') {
      out.push(...flattenBlocksToParagraphs(b.blocks));
    }
  }
  return out;
}

function escapeMdCell(s: string): string {
  return String(s ?? '')
    .replace(/\|/g, '\\|')
    .replace(/\n/g, ' ')
    .trim();
}

/** Escape characters that break inline markdown; keep snake_case underscores raw. */
function escapeMdInline(s: string): string {
  return s
    .replace(/\\/g, '\\\\')
    .replace(/`/g, '\\`')
    .replace(/\*/g, '\\*')
    .replace(/\[/g, '\\[')
    .replace(/\]/g, '\\]')
    .replace(/(^|[^A-Za-z0-9_])_(?=[A-Za-z0-9])/g, '$1\\_')
    .replace(/([A-Za-z0-9])_(?=[^A-Za-z0-9_]|$)/g, '$1\\_');
}

/** Keep paragraph text from re-parsing as a heading / list / blockquote. */
function escapeMdBlockStart(line: string): string {
  return line
    .replace(/^(\s*)(#{1,6} |> |[-*+] )/, (_m, ws: string, marker: string) => `${ws}\\${marker}`)
    .replace(/^(\s*)(\d+)\. /, (_m, ws: string, num: string) => `${ws}${num}\\. `);
}

function runKey(r: InlineRun): string {
  return `${r.bold ? 1 : 0}|${r.italic ? 1 : 0}|${r.strike ? 1 : 0}|${r.underline ? 1 : 0}|${r.code ? 1 : 0}|${r.superscript ? 1 : 0}|${r.subscript ? 1 : 0}|${r.href ?? ''}|${r.footnoteRef ?? ''}`;
}

function isFootnoteAtom(r: InlineRun): boolean {
  return Boolean(r.footnoteRef) || /^\[\^[\w-]+\](?::[\s\S]*)?$/.test(r.text);
}

/** Merge adjacent runs with identical formatting. */
export function mergeRuns(runs: InlineRun[]): InlineRun[] {
  if (!runs.length) return runs;
  const out: InlineRun[] = [{ ...runs[0], text: runs[0].text }];
  for (let i = 1; i < runs.length; i++) {
    const prev = out[out.length - 1];
    const cur = runs[i];
    if (isFootnoteAtom(prev) || isFootnoteAtom(cur)) {
      out.push({ ...cur, text: cur.text });
      continue;
    }
    if (runKey(prev) === runKey(cur)) {
      prev.text += cur.text;
    } else {
      out.push({ ...cur, text: cur.text });
    }
  }
  return out;
}

export function runsToMarkdown(runs: InlineRun[]): string {
  return mergeRuns(runs)
    .map((r) => {
      if (r.footnoteRef) {
        return `[^${r.footnoteRef}]`;
      }
      if (/^\[\^[\w-]+\](?::[\s\S]*)?$/.test(r.text) && !r.href && !r.bold && !r.italic) {
        return r.text;
      }
      const m = /^(?<lead>\s*)(?<core>[\s\S]*?)(?<trail>\s*)$/.exec(r.text);
      const lead = m?.groups?.lead ?? '';
      const core = m?.groups?.core ?? r.text;
      const trail = m?.groups?.trail ?? '';
      if (!core) return escapeMdInline(r.text);

      if (r.code) {
        return `${lead}\`${core.replace(/`/g, '\\`')}\`${trail}`;
      }
      let t = escapeMdInline(core);
      if (r.strike) t = `~~${t}~~`;
      if (r.bold && r.italic) t = `**_${t}_**`;
      else if (r.bold) t = `**${t}**`;
      else if (r.italic) t = `_${t}_`;
      if (r.href) {
        const safe = sanitizeHref(r.href);
        t = safe ? `[${t}](${safe})` : t;
      }
      return `${lead}${t}${trail}`;
    })
    .join('');
}

export function emitMarkdownTable(rows: string[][]): string {
  if (!rows.length) return '';
  let norm = rows.map((r) => {
    const cells = r.map((c) => String(c ?? '').trim());
    while (cells.length > 1 && !cells[cells.length - 1]) cells.pop();
    return cells;
  });
  const width = Math.max(...norm.map((r) => r.length), 1);
  norm = norm.map((r) => {
    const cells = r.slice();
    while (cells.length < width) cells.push('');
    return cells.slice(0, width);
  });

  const keepCols: number[] = [];
  for (let c = 0; c < width; c++) {
    if (norm.some((row) => row[c])) keepCols.push(c);
  }
  if (!keepCols.length) return '';
  norm = norm.map((row) => keepCols.map((c) => row[c]));
  norm = norm.filter((row, i) => i === 0 || row.some((c) => c));

  const escaped = norm.map((r) => r.map(escapeMdCell));
  const header = escaped[0];
  const sep = header.map(() => '---');
  const lines = [
    `| ${header.join(' | ')} |`,
    `| ${sep.join(' | ')} |`,
    ...escaped.slice(1).map((r) => `| ${r.join(' | ')} |`),
  ];
  return lines.join('\n');
}

export function emitMarkdownFromBlocks(blocks: ContentBlock[]): string {
  const parts: string[] = [];
  let listBuf: string[] = [];
  let olCounters: number[] = [];

  const flushList = () => {
    if (listBuf.length) {
      parts.push(listBuf.join('\n'));
      listBuf = [];
    }
    olCounters = [];
  };

  for (const b of blocks) {
    if (b.type === 'list_item') {
      const level = Math.max(0, b.level);
      const indent = '  '.repeat(level);
      let marker: string;
      if (b.ordered) {
        olCounters = olCounters.slice(0, level + 1);
        while (olCounters.length <= level) olCounters.push(0);
        olCounters[level]++;
        marker = `${olCounters[level]}.`;
      } else {
        olCounters = olCounters.slice(0, level);
        marker = '-';
      }
      listBuf.push(`${indent}${marker} ${runsToMarkdown(b.runs)}`.trimEnd());
      continue;
    }
    flushList();
    if (b.type === 'heading') {
      const hashes = '#'.repeat(b.level);
      parts.push(`${hashes} ${runsToMarkdown(b.runs)}`.trimEnd());
    } else if (b.type === 'paragraph') {
      const line = escapeMdBlockStart(runsToMarkdown(b.runs).trim());
      if (line) parts.push(line);
    } else if (b.type === 'table') {
      const md = emitMarkdownTable(b.rows);
      if (md) parts.push(md);
    } else if (b.type === 'thematic_break') {
      parts.push('---');
    } else if (b.type === 'page_break') {
      // Tracked in ConversionLoss.
    } else if (b.type === 'image') {
      const alt = (b.alt ?? '').replace(/[\[\]]/g, '');
      if (SAFE_DATA_IMAGE_RE.test(b.src.trim())) {
        if (alt) parts.push(`[Image: ${alt}]`);
      } else {
        const safe = sanitizeHref(b.src);
        if (safe) parts.push(`![${alt}](${safe})`);
        else if (alt) parts.push(`[Image: ${alt}]`);
      }
    } else if (b.type === 'footnote_def') {
      const inner = emitMarkdownFromBlocks(b.blocks).replace(/\n+/g, ' ').trim();
      if (inner) parts.push(`[^${b.id}]: ${inner}`);
    } else if (b.type === 'code') {
      const lang = (b.language ?? '').replace(/[`\s]/g, '');
      const body = b.text.replace(/\n$/, '');
      const ticks = /`{3,}/.exec(body)?.[0].length ?? 0;
      const fence = '`'.repeat(Math.max(3, ticks + 1));
      parts.push(`${fence}${lang}\n${body}\n${fence}`);
    } else if (b.type === 'blockquote') {
      const inner = emitMarkdownFromBlocks(b.blocks);
      if (inner) {
        parts.push(
          inner
            .split('\n')
            .map((line) => (line.length ? `> ${line}` : '>'))
            .join('\n')
        );
      }
    }
  }
  flushList();
  return parts.join('\n\n').trim();
}

function footnoteDisplayLabel(id: string): string {
  const m = /^(?:fn|en)(\d+)$/i.exec(id);
  return m ? m[1] : id;
}

function runsToHtml(runs: InlineRun[]): string {
  return mergeRuns(runs)
    .map((r) => {
      if (r.footnoteRef) {
        const id = escapeHtml(r.footnoteRef);
        const label = escapeHtml(footnoteDisplayLabel(r.footnoteRef));
        return `<sup class="footnote-ref"><a href="#fn-${id}" id="fnref-${id}">${label}</a></sup>`;
      }
      let t = escapeHtml(r.text).replace(/\n/g, '<br />');
      if (r.code) t = `<code>${t}</code>`;
      if (r.strike) t = `<s>${t}</s>`;
      if (r.underline) t = `<u>${t}</u>`;
      if (r.bold) t = `<strong>${t}</strong>`;
      if (r.italic) t = `<em>${t}</em>`;
      if (r.superscript) t = `<sup>${t}</sup>`;
      if (r.subscript) t = `<sub>${t}</sub>`;
      if (r.href) {
        const safe = sanitizeHref(r.href);
        t = safe ? `<a href="${escapeHtml(safe)}">${t}</a>` : t;
      }
      return t;
    })
    .join('');
}

function emitHtmlCell(cell: TableCell, forceHeader: boolean): string {
  const tag = cell.isHeader || forceHeader ? 'th' : 'td';
  const attrs: string[] = [];
  if (cell.colspan && cell.colspan > 1) attrs.push(`colspan="${cell.colspan}"`);
  if (cell.rowspan && cell.rowspan > 1) attrs.push(`rowspan="${cell.rowspan}"`);
  if (cell.align) attrs.push(`style="text-align:${cell.align}"`);
  const attrStr = attrs.length ? ` ${attrs.join(' ')}` : '';
  const content = cell.runs?.length
    ? runsToHtml(cell.runs)
    : escapeHtml(String(cell.text ?? '')).replace(/\n/g, '<br />');
  return `<${tag}${attrStr}>${content}</${tag}>`;
}

function emitHtmlInner(blocks: ContentBlock[]): string {
  const parts: string[] = [];
  type ListCtx = { tag: 'ul' | 'ol'; liOpen: boolean };
  const stack: ListCtx[] = [];
  let fnBuf: Array<Extract<ContentBlock, { type: 'footnote_def' }>> = [];

  const closeOne = () => {
    const ctx = stack.pop()!;
    if (ctx.liOpen) parts.push('</li>');
    parts.push(`</${ctx.tag}>`);
  };
  const closeAll = () => {
    while (stack.length) closeOne();
  };
  const flushFootnotes = () => {
    if (!fnBuf.length) return;
    const items = fnBuf.map((fn) => {
      const inner = emitHtmlInner(fn.blocks).trim();
      return `<li id="fn-${escapeHtml(fn.id)}">${inner}</li>`;
    });
    parts.push(`<section class="footnotes"><ol>${items.join('')}</ol></section>`);
    fnBuf = [];
  };

  for (const b of blocks) {
    if (b.type === 'footnote_def') {
      closeAll();
      fnBuf.push(b);
      continue;
    }
    flushFootnotes();

    if (b.type === 'list_item') {
      const tag = b.ordered ? 'ol' : 'ul';
      const depth = Math.max(0, b.level) + 1;
      while (stack.length > depth) closeOne();
      if (stack.length === depth && stack[stack.length - 1].tag !== tag) closeOne();
      if (stack.length === depth && b.ordered && b.start !== undefined) closeOne();
      while (stack.length < depth) {
        const startAttr =
          stack.length === depth - 1 && b.ordered && b.start !== undefined && b.start !== 1 ? ` start="${b.start}"` : '';
        parts.push(`<${tag}${startAttr}>`);
        stack.push({ tag, liOpen: false });
      }
      const top = stack[stack.length - 1];
      if (top.liOpen) parts.push('</li>');
      parts.push(`<li>${runsToHtml(b.runs)}`);
      top.liOpen = true;
      continue;
    }
    closeAll();
    if (b.type === 'heading') {
      const style = b.layout?.align ? ` style="text-align:${b.layout.align}"` : '';
      parts.push(`<h${b.level}${style}>${runsToHtml(b.runs)}</h${b.level}>`);
    } else if (b.type === 'paragraph') {
      const style = b.layout?.align ? ` style="text-align:${b.layout.align}"` : '';
      parts.push(`<p${style}>${runsToHtml(b.runs)}</p>`);
    } else if (b.type === 'table') {
      if (b.cells?.length) {
        const headerCount =
          b.headerRows !== undefined
            ? b.headerRows
            : b.cells[0]?.length && b.cells[0].every((c) => c.isHeader)
              ? 1
              : 0;
        const headRows = b.cells.slice(0, headerCount);
        const bodyRows = b.cells.slice(headerCount);
        const sections: string[] = [];
        if (headRows.length) {
          sections.push(
            `<thead>${headRows
              .map((row) => `<tr>${row.map((c) => emitHtmlCell(c, true)).join('')}</tr>`)
              .join('')}</thead>`
          );
        }
        if (bodyRows.length) {
          sections.push(
            `<tbody>${bodyRows
              .map((row) => `<tr>${row.map((c) => emitHtmlCell(c, false)).join('')}</tr>`)
              .join('')}</tbody>`
          );
        }
        const cap = b.caption ? `<caption>${escapeHtml(b.caption)}</caption>` : '';
        parts.push(`<table>${cap}${sections.join('')}</table>`);
      } else {
        const body = b.rows
          .map((row, i) => {
            const cell = i === 0 ? 'th' : 'td';
            return `<tr>${row
              .map((c) => `<${cell}>${escapeHtml(String(c ?? ''))}</${cell}>`)
              .join('')}</tr>`;
          })
          .join('');
        const cap = b.caption ? `<caption>${escapeHtml(b.caption)}</caption>` : '';
        parts.push(`<table>${cap}${body}</table>`);
      }
    } else if (b.type === 'thematic_break') {
      parts.push('<hr />');
    } else if (b.type === 'page_break') {
      parts.push('<div class="page-break" style="page-break-before: always"></div>');
    } else if (b.type === 'image') {
      const safeSrc = sanitizeImageSrc(b.src);
      if (safeSrc) {
        const altAttr = ` alt="${escapeHtml(b.alt ?? '')}"`;
        const wAttr = b.width ? ` width="${Math.round(b.width)}"` : '';
        const hAttr = b.height ? ` height="${Math.round(b.height)}"` : '';
        parts.push(`<figure><img src="${escapeHtml(safeSrc)}"${altAttr}${wAttr}${hAttr} /></figure>`);
      }
    } else if (b.type === 'code') {
      const lang = (b.language ?? '').replace(/[^A-Za-z0-9_+-]/g, '');
      const langAttr = lang ? ` class="language-${lang}"` : '';
      parts.push(`<pre><code${langAttr}>${escapeHtml(b.text)}</code></pre>`);
    } else if (b.type === 'blockquote') {
      const inner = emitHtmlInner(b.blocks).trim();
      parts.push(`<blockquote>\n${inner}\n</blockquote>`);
    }
  }
  closeAll();
  flushFootnotes();
  return parts.join('\n');
}

export function emitHtmlFromBlocks(blocks: ContentBlock[]): string {
  return `<!DOCTYPE html>\n<html><body>\n${emitHtmlInner(blocks)}\n</body></html>\n`;
}

export function blocksFromSpreadsheet(
  sheets: Record<string, (string | number | boolean | null)[][]>
): ContentBlock[] {
  const blocks: ContentBlock[] = [];
  for (const [name, grid] of Object.entries(sheets)) {
    blocks.push({
      type: 'heading',
      level: 2,
      runs: [{ text: name }],
    });
    if (grid.length) {
      blocks.push({
        type: 'table',
        rows: grid.map((row) => row.map((c) => (c == null ? '' : String(c)))),
      });
    }
  }
  return blocks;
}

export function blocksFromCsvRows(rows: string[][]): ContentBlock[] {
  if (!rows.length) return [];
  return [{ type: 'table', rows }];
}
