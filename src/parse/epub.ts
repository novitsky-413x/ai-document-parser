import JSZip from 'jszip';
import { DocumentError, wrapError } from '../utils/errors.js';
import { DEFAULT_LIMITS, type ResourceLimits } from '../utils/limits.js';
import { loadZipBuffer } from '../utils/zip.js';
import { htmlToBlocks } from './html-blocks.js';
import type { CanonicalFlowBlock, FlowChapter, ParsedCanonical } from '../ir/types.js';
import { buildParsedCanonical, contentBlocksToFlow } from '../ir/projections.js';
import { flowBookTitle } from './fb2.js';

function resolveEpubHref(opfDir: string, href: string): string {
  let decoded = href;
  try {
    decoded = decodeURIComponent(href);
  } catch {
    // keep raw href if percent-decoding fails
  }
  const parts: string[] = [];
  for (const seg of (opfDir + decoded).split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') parts.pop();
    else parts.push(seg);
  }
  return parts.join('/');
}

export async function parseEpub(
  buf: Buffer,
  limits: ResourceLimits = DEFAULT_LIMITS
): Promise<ParsedCanonical> {
  try {
    const zip = await loadZipBuffer(buf, limits);
    const container = zip.file('META-INF/container.xml');
    if (!container) throw new DocumentError('PARSE_FAILED', 'Invalid EPUB: missing container.xml');
    const containerXml = await container.async('string');
    const rootfile = /full-path="([^"]+)"/i.exec(containerXml)?.[1];
    if (!rootfile) throw new DocumentError('PARSE_FAILED', 'Invalid EPUB: missing rootfile');

    const opfFile = zip.file(rootfile);
    if (!opfFile) throw new DocumentError('PARSE_FAILED', 'Invalid EPUB: missing OPF');
    const opf = await opfFile.async('string');
    const opfDir = rootfile.includes('/') ? rootfile.slice(0, rootfile.lastIndexOf('/') + 1) : '';

    const manifest = new Map<string, string>();
    const itemRe = /<item\b[^>]*\/?>/gi;
    let im: RegExpExecArray | null;
    while ((im = itemRe.exec(opf)) !== null) {
      const tag = im[0];
      const id = /\bid="([^"]+)"/i.exec(tag)?.[1];
      const href = /\bhref="([^"]+)"/i.exec(tag)?.[1];
      if (id && href) manifest.set(id, resolveEpubHref(opfDir, href));
    }

    const spine: string[] = [];
    const itemrefRe = /<itemref\b[^>]*idref="([^"]+)"[^>]*\/?>/gi;
    let sr: RegExpExecArray | null;
    while ((sr = itemrefRe.exec(opf)) !== null) {
      const href = manifest.get(sr[1]);
      if (href) spine.push(href);
    }

    const titleMatch = /<(?:\w+:)?title\b[^>]*>([^<]*)<\/(?:\w+:)?title>/i.exec(opf);
    const bookTitle = titleMatch ? decodeXml(titleMatch[1]).trim() : undefined;

    const blocks: CanonicalFlowBlock[] = [];
    const chapters: FlowChapter[] = [];
    for (const href of spine) {
      const part = zip.file(href);
      if (!part) continue;
      const html = await part.async('string');
      const partBlocks = contentBlocksToFlow(htmlToBlocks(html));
      const heading = partBlocks.find((block) => block.type === 'heading');
      const headingText =
        heading && heading.type === 'heading'
          ? heading.runs.map((run) => run.text).join('').trim()
          : '';
      const htmlTitle = /<title\b[^>]*>([^<]*)<\/title>/i.exec(html)?.[1];
      chapters.push({
        index: chapters.length + 1,
        title: headingText || (htmlTitle ? decodeXml(htmlTitle).trim() : '') || `Chapter ${chapters.length + 1}`,
        href,
      });
      blocks.push(...partBlocks);
    }

    return buildParsedCanonical(
      {
        kind: 'flow',
        format: 'epub',
        blocks,
        ...(bookTitle ? { title: bookTitle } : {}),
        chapters,
      },
      [{ code: 'EPUB_SPINE_PARSE', message: 'EPUB parsed from spine XHTML content.' }]
    );
  } catch (err) {
    if (err instanceof DocumentError) throw err;
    throw wrapError('PARSE_FAILED', 'Failed to parse EPUB', err);
  }
}

function chapterInnerHtml(blocks: CanonicalFlowBlock[]): Promise<string> {
  return import('../convert/blocks.js').then(({ emitHtmlFromBlocks }) =>
    import('../ir/projections.js').then(({ flowToContentBlocks }) =>
      emitHtmlFromBlocks(flowToContentBlocks(blocks))
        .replace(/^[\s\S]*?<body>\s*/i, '')
        .replace(/\s*<\/body>[\s\S]*$/i, '')
    )
  );
}

type EpubChapter = { title: string; href: string; blocks: CanonicalFlowBlock[] };

/**
 * Level-1 headings start a new spine item. Text before the first heading is
 * its own chapter. A document with no level-1 heading stays one chapter.
 */
function splitEpubChapters(blocks: CanonicalFlowBlock[], bookTitle: string): EpubChapter[] {
  const chapters: EpubChapter[] = [];
  let current: CanonicalFlowBlock[] = [];
  const push = () => {
    if (!current.length) return;
    const index = chapters.length + 1;
    const first = current[0];
    const heading =
      first?.type === 'heading' && first.level === 1
        ? first.runs.map((run) => run.text).join('').trim()
        : '';
    const href = 'chapter.xhtml';
    chapters.push({
      title: heading || (index === 1 ? bookTitle : `Chapter ${index}`),
      href,
      blocks: current,
    });
    current = [];
  };
  for (const block of blocks) {
    if (block.type === 'heading' && block.level === 1 && current.length) push();
    current.push(block);
  }
  push();
  if (!chapters.length) {
    return [{ title: bookTitle, href: 'chapter.xhtml', blocks: [] }];
  }
  if (chapters.length === 1) return chapters;
  return chapters.map((chapter, index) => ({
    ...chapter,
    href: `chapter-${index + 1}.xhtml`,
    title: chapter.title || `Chapter ${index + 1}`,
  }));
}

export async function emitEpubFromFlow(
  blocks: CanonicalFlowBlock[],
  title = 'Document'
): Promise<Buffer> {
  const bookTitle = flowBookTitle(blocks, title);
  const chapters = splitEpubChapters(blocks, bookTitle);
  const rendered = await Promise.all(
    chapters.map(async (chapter) => ({
      ...chapter,
      html: await chapterInnerHtml(chapter.blocks),
    }))
  );

  const zip = new JSZip();
  zip.file('mimetype', 'application/epub+zip', { compression: 'STORE' });
  zip.file(
    'META-INF/container.xml',
    `<?xml version="1.0"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles>
    <rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/>
  </rootfiles>
</container>`
  );
  const manifest = rendered
    .map(
      (chapter, index) =>
        `    <item id="c${index + 1}" href="${chapter.href}" media-type="application/xhtml+xml"/>`
    )
    .concat('    <item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>')
    .join('\n');
  const spine = rendered
    .map((_, index) => `    <itemref idref="c${index + 1}"/>`)
    .join('\n');
  const navItems = rendered
    .map((chapter) => `<li><a href="${chapter.href}">${escapeXml(chapter.title)}</a></li>`)
    .join('');
  zip.file(
    'OEBPS/content.opf',
    `<?xml version="1.0" encoding="UTF-8"?>
<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="uid">
  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
    <dc:title>${escapeXml(bookTitle)}</dc:title>
    <dc:identifier id="uid">urn:uuid:ai-document-parser</dc:identifier>
  </metadata>
  <manifest>
${manifest}
  </manifest>
  <spine>
${spine}
  </spine>
</package>`
  );
  for (const chapter of rendered) {
    zip.file(
      `OEBPS/${chapter.href}`,
      `<?xml version="1.0" encoding="UTF-8"?>
<html xmlns="http://www.w3.org/1999/xhtml"><head><title>${escapeXml(chapter.title)}</title></head><body>${chapter.html}</body></html>`
    );
  }
  zip.file(
    'OEBPS/nav.xhtml',
    `<?xml version="1.0" encoding="UTF-8"?>
<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops"><head><title>Nav</title></head><body><nav epub:type="toc"><ol>${navItems}</ol></nav></body></html>`
  );
  return zip.generateAsync({ type: 'nodebuffer' });
}

function decodeXml(value: string): string {
  return value
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function escapeXml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
