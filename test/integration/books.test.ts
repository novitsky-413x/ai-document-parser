import { describe, it, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import {
  convertDocument,
  editDocument,
  parseDocument,
  writeDocument,
} from '../../dist/index.js';
import type { ContentBlock } from '../../dist/types.js';

describe('fb2 and epub chapters', () => {
  let dir = '';
  const markdown = `# Chapter One

The **first** chapter mentions a unique token AlphaStone.

# Chapter Two

The second chapter mentions BetaStone.
`;

  before(() => {
    dir = mkdtempSync(path.join(tmpdir(), 'adp-books-'));
    writeFileSync(path.join(dir, 'book.md'), markdown, 'utf8');
  });

  after(() => {
    rmSync(dir, { recursive: true, force: true });
  });

  it('writes an epub spine chapter per level-1 heading and reads them back', async () => {
    const epub = path.join(dir, 'chapters.epub');
    await writeDocument(epub, {
      type: 'epub',
      format: 'markdown',
      content: markdown,
      title: 'Sample Book',
    });
    const parsed = await parseDocument(epub, { output: 'structured' });
    const structured = parsed.structured as {
      title?: string;
      chapters?: Array<{ index: number; title: string; href?: string }>;
      paragraphs?: string[];
    };
    assert.equal(structured.title, 'Sample Book');
    assert.equal(structured.chapters?.length, 2);
    assert.deepEqual(
      structured.chapters?.map((chapter) => chapter.title),
      ['Chapter One', 'Chapter Two']
    );
    assert.deepEqual(
      structured.chapters?.map((chapter) => chapter.href),
      ['OEBPS/chapter-1.xhtml', 'OEBPS/chapter-2.xhtml']
    );
    assert.ok(structured.paragraphs?.includes('Chapter One'));
    assert.ok(structured.paragraphs?.includes('Chapter Two'));
    assert.match(parsed.text, /AlphaStone/);
    assert.match(parsed.text, /BetaStone/);
  });

  it('edits one epub chapter and leaves the other chapter untouched', async () => {
    const epub = path.join(dir, 'edit-chapters.epub');
    await writeDocument(epub, {
      type: 'epub',
      format: 'markdown',
      content: markdown,
      title: 'Sample Book',
    });
    const edited = await editDocument(epub, {
      type: 'epub',
      op: 'replace',
      oldString: 'BetaStone',
      newString: 'BetaEdited',
      chapter: 2,
    });
    assert.equal(edited.changes, 1);
    assert.equal(edited.mode, 'surgical');
    const parsed = await parseDocument(epub, { output: 'text' });
    assert.match(parsed.text, /AlphaStone/);
    assert.match(parsed.text, /BetaEdited/);
    assert.doesNotMatch(parsed.text, /BetaStone/);
  });

  it('reads, writes and surgically edits fb2 sections', async () => {
    const fb2 = path.join(dir, 'book.fb2');
    await writeDocument(fb2, {
      type: 'fb2',
      format: 'markdown',
      content: markdown,
      title: 'Sample Book',
    });
    const parsed = await parseDocument(fb2, { output: 'structured' });
    assert.equal(parsed.format, 'fb2');
    const structured = parsed.structured as {
      title?: string;
      chapters?: Array<{ title: string }>;
      blocks?: ContentBlock[];
    };
    assert.equal(structured.title, 'Sample Book');
    assert.deepEqual(
      structured.chapters?.map((chapter) => chapter.title),
      ['Chapter One', 'Chapter Two']
    );
    const bold = structured.blocks?.some(
      (block) => block.type === 'paragraph' && block.runs.some((run) => run.bold && run.text === 'first')
    );
    assert.equal(bold, true);

    const edited = await editDocument(fb2, {
      type: 'fb2',
      op: 'replace',
      oldString: 'BetaStone',
      newString: 'BetaEdited',
      section: 2,
    });
    assert.equal(edited.mode, 'surgical');
    const again = await parseDocument(fb2, { output: 'text' });
    assert.match(again.text, /AlphaStone/);
    assert.match(again.text, /BetaEdited/);
    assert.doesNotMatch(again.text, /<binary/);
  });

  it('converts markdown through fb2 and epub without dropping chapters', async () => {
    const md = path.join(dir, 'book.md');
    const fb2Path = path.join(dir, 'from-md.fb2');
    writeFileSync(fb2Path, String((await convertDocument(md, 'fb2')).value), 'utf8');
    const fb2 = await parseDocument(fb2Path, { output: 'structured' });
    const fb2Chapters = (fb2.structured as { chapters?: Array<{ title: string }> }).chapters;
    assert.deepEqual(
      fb2Chapters?.map((chapter) => chapter.title),
      ['Chapter One', 'Chapter Two']
    );

    const docxPath = path.join(dir, 'from-fb2.docx');
    writeFileSync(docxPath, (await convertDocument(fb2Path, 'docx')).value as Uint8Array);
    const docxMd = String((await convertDocument(docxPath, 'md')).value);
    assert.match(docxMd, /Chapter One/);
    assert.match(docxMd, /Chapter Two/);
    assert.match(docxMd, /AlphaStone/);
    assert.match(docxMd, /BetaStone/);

    const epubPath = path.join(dir, 'from-fb2.epub');
    writeFileSync(epubPath, (await convertDocument(fb2Path, 'epub')).value as Uint8Array);
    const epub = await parseDocument(epubPath, { output: 'structured' });
    assert.equal((epub.structured as { chapters?: unknown[] }).chapters?.length, 2);

    const back = String((await convertDocument(epubPath, 'fb2')).value);
    assert.match(back, /<FictionBook\b/);
    assert.match(back, /Chapter One/);
    assert.match(back, /Chapter Two/);
    assert.match(back, /AlphaStone/);
  });

  it('keeps a heading-free epub as a single chapter', async () => {
    const epub = path.join(dir, 'plain.epub');
    await writeDocument(epub, { type: 'epub', content: 'Alpha\nBeta', title: 'T' });
    const parsed = await parseDocument(epub, { output: 'structured' });
    const chapters = (parsed.structured as { chapters?: Array<{ href?: string }> }).chapters;
    assert.equal(chapters?.length, 1);
    assert.equal(chapters?.[0].href, 'OEBPS/chapter.xhtml');
    assert.match(parsed.text, /Alpha/);
    assert.match(parsed.text, /Beta/);
  });
});
