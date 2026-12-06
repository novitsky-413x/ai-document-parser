import { DocumentError, wrapError } from '../utils/errors.js';
import { decodeXmlEntities, escapeXml } from '../utils/xml.js';
import { scanXml } from '../edit/xml-scan.js';
import type { CanonicalFlowBlock, CanonicalInline } from '../ir/types.js';
import { buildParsedCanonical } from '../ir/projections.js';
import type { ParsedCanonical } from '../ir/types.js';
import type { DocumentWarning } from '../types.js';

type XmlNode = {
  name: string;
  attrs: Record<string, string>;
  children: Array<XmlNode | string>;
};

type Mark = {
  bold?: boolean;
  italic?: boolean;
  strike?: boolean;
  code?: boolean;
  href?: string;
};

function localName(name: string): string {
  const bare = name.toLowerCase();
  const colon = bare.lastIndexOf(':');
  return colon >= 0 ? bare.slice(colon + 1) : bare;
}

function parseAttrs(raw: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const re = /([A-Za-z_:][\w:.-]*)\s*=\s*("([^"]*)"|'([^']*)')/g;
  let match: RegExpExecArray | null;
  while ((match = re.exec(raw)) !== null) {
    attrs[localName(match[1])] = decodeXmlEntities(match[3] ?? match[4] ?? '');
  }
  return attrs;
}

function buildTree(xml: string): XmlNode {
  const root: XmlNode = { name: '#root', attrs: {}, children: [] };
  const stack: XmlNode[] = [root];
  for (const piece of scanXml(xml)) {
    if (piece.kind === 'text') {
      if (piece.raw) stack[stack.length - 1].children.push(piece.raw);
      continue;
    }
    if (!piece.name || piece.raw.startsWith('<!')) continue;
    const name = localName(piece.name);
    if (piece.closing) {
      for (let index = stack.length - 1; index >= 1; index--) {
        if (stack[index].name === name) {
          stack.length = index;
          break;
        }
      }
      continue;
    }
    const node: XmlNode = { name, attrs: parseAttrs(piece.raw), children: [] };
    stack[stack.length - 1].children.push(node);
    if (!piece.selfClosing) stack.push(node);
  }
  return root;
}

function elements(node: XmlNode): XmlNode[] {
  return node.children.filter((child): child is XmlNode => typeof child !== 'string');
}

function findFirst(node: XmlNode, name: string): XmlNode | undefined {
  if (node.name === name) return node;
  for (const child of elements(node)) {
    const found = findFirst(child, name);
    if (found) return found;
  }
  return undefined;
}

function hasElement(node: XmlNode, name: string): boolean {
  return findFirst(node, name) !== undefined;
}

function plain(runs: CanonicalInline[]): string {
  return runs.map((run) => run.text).join('');
}

function tidy(runs: CanonicalInline[]): CanonicalInline[] {
  const mapped = runs
    .map((run) => ({ ...run, text: run.text.replace(/\s+/g, ' ') }))
    .filter((run) => run.text.length > 0);
  while (mapped.length && !mapped[0].text.trim()) mapped.shift();
  while (mapped.length && !mapped[mapped.length - 1].text.trim()) mapped.pop();
  if (!mapped.length) return [];
  if (mapped.length === 1) {
    const text = mapped[0].text.trim();
    return text ? [{ ...mapped[0], text }] : [];
  }
  mapped[0] = { ...mapped[0], text: mapped[0].text.trimStart() };
  const last = mapped.length - 1;
  mapped[last] = { ...mapped[last], text: mapped[last].text.trimEnd() };
  return mapped.filter((run) => run.text.length > 0);
}

function inlineRuns(node: XmlNode, mark: Mark): CanonicalInline[] {
  const out: CanonicalInline[] = [];
  for (const child of node.children) {
    if (typeof child === 'string') {
      const text = decodeXmlEntities(child);
      if (text) out.push({ text, ...mark });
      continue;
    }
    if (child.name === 'image') continue;
    const next: Mark = { ...mark };
    if (child.name === 'strong') next.bold = true;
    else if (child.name === 'emphasis') next.italic = true;
    else if (child.name === 'strikethrough') next.strike = true;
    else if (child.name === 'code') next.code = true;
    else if (child.name === 'a') {
      const href = child.attrs.href;
      if (href && !href.startsWith('#')) next.href = href;
    }
    out.push(...inlineRuns(child, next));
  }
  return out;
}

function paragraphFrom(node: XmlNode, mark: Mark = {}): CanonicalFlowBlock | null {
  const runs = tidy(inlineRuns(node, mark));
  if (!runs.length) return null;
  return { type: 'paragraph', runs };
}

function titleText(title: XmlNode): string {
  const paragraphs = elements(title).filter((child) => child.name === 'p');
  if (paragraphs.length) {
    return paragraphs
      .map((paragraph) => plain(tidy(inlineRuns(paragraph, {}))))
      .filter(Boolean)
      .join(' ')
      .trim();
  }
  return tidy(inlineRuns(title, {}))
    .map((run) => run.text)
    .join('')
    .trim();
}

function headingLevel(level: number): 1 | 2 | 3 | 4 | 5 | 6 {
  return Math.min(6, Math.max(1, level)) as 1 | 2 | 3 | 4 | 5 | 6;
}

/** Blocks that belong to a section, a citation, or a poem. */
function walkContainer(node: XmlNode, level: number): CanonicalFlowBlock[] {
  const blocks: CanonicalFlowBlock[] = [];
  for (const child of elements(node)) {
    if (child.name === 'title') {
      const text = titleText(child);
      if (text) blocks.push({ type: 'heading', level: headingLevel(level), runs: [{ text }] });
      continue;
    }
    if (child.name === 'subtitle' || child.name === 'text-author') {
      const paragraph = paragraphFrom(child, { italic: true });
      if (paragraph) blocks.push(paragraph);
      continue;
    }
    if (child.name === 'p' || child.name === 'v') {
      const paragraph = paragraphFrom(child);
      if (paragraph) blocks.push(paragraph);
      continue;
    }
    if (child.name === 'poem' || child.name === 'stanza') {
      blocks.push(...walkContainer(child, level));
      continue;
    }
    if (child.name === 'cite' || child.name === 'epigraph') {
      const inner = walkContainer(child, level);
      if (inner.length) blocks.push({ type: 'blockquote', blocks: inner });
      continue;
    }
    if (child.name === 'section') {
      blocks.push(...walkContainer(child, level + 1));
    }
  }
  return blocks;
}

function bookTitle(root: XmlNode): string | undefined {
  const info = findFirst(root, 'title-info');
  const title = info ? findFirst(info, 'book-title') : undefined;
  if (!title) return undefined;
  const text = tidy(inlineRuns(title, {})).map((run) => run.text).join('').trim();
  return text || undefined;
}

function walkBody(body: XmlNode): CanonicalFlowBlock[] {
  const blocks: CanonicalFlowBlock[] = [];
  for (const child of elements(body)) {
    if (child.name === 'title' || child.name === 'image') continue;
    if (child.name === 'section') {
      blocks.push(...walkContainer(child, 1));
      continue;
    }
    if (child.name === 'epigraph' || child.name === 'cite') {
      const inner = walkContainer(child, 2).filter((block) => block.type !== 'heading');
      if (inner.length) blocks.push({ type: 'blockquote', blocks: inner });
      continue;
    }
    if (child.name === 'p') {
      const paragraph = paragraphFrom(child);
      if (paragraph) blocks.push(paragraph);
    }
  }
  return blocks;
}

function chaptersFrom(blocks: CanonicalFlowBlock[]): Array<{ index: number; title: string }> {
  const chapters: Array<{ index: number; title: string }> = [];
  for (const block of blocks) {
    if (block.type !== 'heading' || block.level !== 1) continue;
    const title = plain(block.runs).trim();
    if (!title) continue;
    chapters.push({ index: chapters.length + 1, title });
  }
  return chapters;
}

/**
 * Read a FictionBook 2 document into flow blocks.
 * Top-level sections become level-1 headings; nested sections go deeper.
 * Cover binaries and images are omitted (they are not flow text).
 */
export function parseFb2(xml: string): ParsedCanonical {
  try {
    const root = buildTree(xml);
    const fiction = findFirst(root, 'fictionbook');
    if (!fiction) {
      throw new DocumentError('PARSE_FAILED', 'Invalid FB2: missing FictionBook root');
    }
    const bodies = elements(fiction).filter((child) => child.name === 'body');
    const main = bodies.filter((body) => (body.attrs.name ?? '') !== 'notes');
    const notes = bodies.filter((body) => body.attrs.name === 'notes');
    const blocks = [...main, ...notes].flatMap((body) => walkBody(body));
    const title = bookTitle(fiction);
    const warnings: DocumentWarning[] = [];
    if (hasElement(fiction, 'binary')) {
      warnings.push({
        code: 'FB2_BINARY_OMITTED',
        message: 'FB2 binary cover and images were omitted; only the book text is returned.',
      });
    }
    return buildParsedCanonical(
      {
        kind: 'flow',
        format: 'fb2',
        blocks,
        ...(title ? { title } : {}),
        chapters: chaptersFrom(blocks),
      },
      warnings
    );
  } catch (err) {
    if (err instanceof DocumentError) throw err;
    throw wrapError('PARSE_FAILED', 'Failed to parse FB2', err);
  }
}

type SectionNode = {
  title: string | null;
  level: number;
  blocks: CanonicalFlowBlock[];
  children: SectionNode[];
};

function sectionsFromFlow(blocks: CanonicalFlowBlock[]): SectionNode {
  const root: SectionNode = { title: null, level: 0, blocks: [], children: [] };
  const stack: SectionNode[] = [root];
  for (const block of blocks) {
    if (block.type === 'heading') {
      const level = block.level;
      while (stack.length > 1 && stack[stack.length - 1].level >= level) stack.pop();
      const section: SectionNode = {
        title: plain(block.runs).trim() || null,
        level,
        blocks: [],
        children: [],
      };
      stack[stack.length - 1].children.push(section);
      stack.push(section);
      continue;
    }
    stack[stack.length - 1].blocks.push(block);
  }
  return root;
}

function emitInlines(runs: CanonicalInline[]): string {
  return runs
    .map((run) => {
      let inner = escapeXml(run.text);
      if (run.code) inner = `<code>${inner}</code>`;
      if (run.bold) inner = `<strong>${inner}</strong>`;
      if (run.italic) inner = `<emphasis>${inner}</emphasis>`;
      if (run.strike) inner = `<strikethrough>${inner}</strikethrough>`;
      if (run.href) inner = `<a l:href="${escapeXml(run.href)}">${inner}</a>`;
      return inner;
    })
    .join('');
}

function splitLines(runs: CanonicalInline[]): CanonicalInline[][] {
  const lines: CanonicalInline[][] = [[]];
  for (const run of runs) {
    const parts = run.text.split('\n');
    parts.forEach((part, index) => {
      if (index > 0) lines.push([]);
      if (part) lines[lines.length - 1].push({ ...run, text: part });
    });
  }
  return lines.filter((line) => line.some((run) => run.text.trim()));
}

function emitParagraph(runs: CanonicalInline[]): string {
  const lines = splitLines(runs);
  return lines
    .map((line, index) => {
      const gap = index < lines.length - 1 ? '<empty-line/>' : '';
      return `<p>${emitInlines(line)}</p>${gap}`;
    })
    .join('');
}

function emitList(
  list: Extract<CanonicalFlowBlock, { type: 'list' }>,
  depth: number
): string {
  let xml = '';
  let number = 1;
  for (const item of list.items) {
    const texts: string[] = [];
    const nested: Extract<CanonicalFlowBlock, { type: 'list' }>[] = [];
    for (const block of item) {
      if (block.type === 'paragraph' || block.type === 'heading') texts.push(emitInlines(block.runs));
      else if (block.type === 'list') nested.push(block);
    }
    const marker = list.ordered ? `${number}. ` : '• ';
    number += 1;
    if (texts.length) xml += `<p>${marker}${texts.join(' ')}</p>`;
    for (const child of nested) xml += emitList(child, depth + 1);
  }
  return xml;
}

function emitBlocks(blocks: CanonicalFlowBlock[]): string {
  let xml = '';
  for (const block of blocks) {
    if (block.type === 'paragraph') xml += emitParagraph(block.runs);
    else if (block.type === 'list') xml += emitList(block, 0);
    else if (block.type === 'table') {
      for (const row of block.rows) {
        xml += `<p>${row.map((cell) => escapeXml(cell.text)).join(' | ')}</p>`;
      }
    } else if (block.type === 'code') {
      for (const line of block.text.split('\n')) xml += `<p><code>${escapeXml(line)}</code></p>`;
    } else if (block.type === 'blockquote') xml += `<cite>${emitBlocks(block.blocks)}</cite>`;
    else if (block.type === 'thematic_break' || block.type === 'page_break') xml += '<empty-line/>';
  }
  return xml;
}

function emitSection(section: SectionNode): string {
  const title = section.title ? `<title><p>${escapeXml(section.title)}</p></title>` : '';
  const children = section.children.map(emitSection).join('');
  return `<section>${title}${emitBlocks(section.blocks)}${children}</section>`;
}

function emitBody(root: SectionNode): string {
  const parts: string[] = [];
  if (root.blocks.length) {
    parts.push(emitSection({ title: null, level: 1, blocks: root.blocks, children: [] }));
  }
  for (const child of root.children) parts.push(emitSection(child));
  if (!parts.length) parts.push('<section><p></p></section>');
  return `<body>${parts.join('')}</body>`;
}

export function flowBookTitle(blocks: CanonicalFlowBlock[], explicit?: string): string {
  const given = explicit?.trim();
  if (given && given !== 'Document') return given;
  for (const block of blocks) {
    if (block.type !== 'heading') continue;
    const text = plain(block.runs).trim();
    if (text) return text;
  }
  return given || 'Document';
}

/** FictionBook 2. Headings become nested sections; level-1 headings are chapters. */
export function emitFb2FromFlow(blocks: CanonicalFlowBlock[], title = 'Document'): string {
  const bookTitle = flowBookTitle(blocks, title);
  const sample = [bookTitle, ...blocks.filter((b) => b.type === 'paragraph' || b.type === 'heading').map((b) => plain(b.runs))].join('\n');
  const lang = /[А-Яа-яЁё]/.test(sample) ? 'ru' : 'en';
  const date = new Date().toISOString().slice(0, 10);
  const body = emitBody(sectionsFromFlow(blocks));
  return `<?xml version="1.0" encoding="UTF-8"?>
<FictionBook xmlns="http://www.gribuser.ru/xml/fictionbook/2.0" xmlns:l="http://www.w3.org/1999/xlink">
<description>
<title-info>
<genre>prose_contemporary</genre>
<book-title>${escapeXml(bookTitle)}</book-title>
<lang>${lang}</lang>
</title-info>
<document-info>
<author><nickname>ai-document-parser</nickname></author>
<program-used>ai-document-parser</program-used>
<date value="${date}">${date}</date>
<id>urn:uuid:ai-document-parser</id>
</document-info>
</description>
${body}
</FictionBook>
`;
}
