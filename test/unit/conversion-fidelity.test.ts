import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import {
  convertDocument,
  parseDocument,
  type ContentBlock,
  type DocxStructured,
  type HtmlStructured,
} from '../../src/index.js';

import { parseDocxBlocksFromPackage } from '../../src/parse/docx-blocks.js';

const FIXTURE_PATH = resolve('test/fixtures/conversion-fidelity-two-page.html');
const FIXTURE_HTML = readFileSync(FIXTURE_PATH, 'utf8');

function findTable(blocks: ContentBlock[]) {
  const t = blocks.find((b) => b.type === 'table');
  assert.ok(t && t.type === 'table', 'expected a table block');
  return t;
}

function findImages(blocks: ContentBlock[]) {
  return blocks.filter((b): b is Extract<ContentBlock, { type: 'image' }> => b.type === 'image');
}

function findFootnotes(blocks: ContentBlock[]) {
  return blocks.filter(
    (b): b is Extract<ContentBlock, { type: 'footnote_def' }> => b.type === 'footnote_def'
  );
}

function findLists(blocks: ContentBlock[]) {
  return blocks.filter(
    (b): b is Extract<ContentBlock, { type: 'list_item' }> => b.type === 'list_item'
  );
}

describe('DOCX <-> HTML conversion fidelity & lossiness report', () => {
  it('roundtrips flagship 2-page HTML -> DOCX -> HTML without structural losses', async () => {
    // 1. HTML -> DOCX
    const toDocx = await convertDocument(FIXTURE_PATH, 'docx');
    assert.equal(toDocx.format, 'docx');
    assert.equal(toDocx.fidelity, 'lossless');
    assert.deepEqual(toDocx.losses, []);
    assert.ok(toDocx.value instanceof Uint8Array || Buffer.isBuffer(toDocx.value));
    const docxBuf = Buffer.from(toDocx.value as Uint8Array);

    // 2. Inspect generated DOCX ZIP XML validity
    const zip = await JSZip.loadAsync(docxBuf);
    const docXml = await zip.file('word/document.xml')?.async('string');
    const relsXml = await zip.file('word/_rels/document.xml.rels')?.async('string');
    const contentTypesXml = await zip.file('[Content_Types].xml')?.async('string');
    const footnotesXml = await zip.file('word/footnotes.xml')?.async('string');

    assert.ok(docXml, 'word/document.xml must exist');
    assert.ok(relsXml, 'word/_rels/document.xml.rels must exist');
    assert.ok(contentTypesXml, '[Content_Types].xml must exist');
    assert.ok(footnotesXml, 'word/footnotes.xml must exist');

    // Verify table OOXML validity: tblGrid has 4 gridCols, gridSpan, vMerge restart + continue, tblHeader
    const gridCols = docXml.match(/<w:gridCol\b/g) ?? [];
    assert.equal(gridCols.length, 4, 'table must have exactly 4 w:gridCol elements');
    assert.match(docXml, /<w:gridSpan\b[^>]*w:val="2"/);
    assert.match(docXml, /<w:vMerge\b[^>]*w:val="restart"/);
    assert.match(docXml, /<w:vMerge\b[^>]*\/>|<w:vMerge\b[^>]*w:val="continue"/);
    assert.match(docXml, /<w:tblHeader\b/);

    // Verify hyperlinks have matching rIds in document.xml.rels
    const linkRids = [...docXml.matchAll(/<w:hyperlink\b[^>]*r:id="([^"]+)"/g)].map((m) => m[1]);
    assert.ok(linkRids.length >= 3, 'expected at least 3 external hyperlinks in document.xml');
    for (const rid of linkRids) {
      assert.ok(relsXml.includes(`Id="${rid}"`), `missing relationship for hyperlink ${rid}`);
    }

    // Verify embedded image has media file, rel, and non-zero extent
    const mediaFiles = Object.keys(zip.files).filter((p) => /^word\/media\/[^/]+$/i.test(p) && !zip.files[p].dir);
    assert.equal(mediaFiles.length, 1, 'expected 1 embedded image in word/media/');
    const blipRid = /<a:blip\b[^>]*r:embed="([^"]+)"/.exec(docXml)?.[1];
    assert.ok(blipRid && relsXml.includes(`Id="${blipRid}"`), 'image blip rId must exist in rels');
    const extent = /<wp:extent\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/.exec(docXml);
    assert.ok(extent && Number(extent[1]) > 0 && Number(extent[2]) > 0, 'image must have non-zero dimensions');

    // Verify footnote references & definitions
    assert.match(docXml, /<w:footnoteReference\b[^>]*w:id="1"/);
    assert.match(docXml, /<w:footnoteReference\b[^>]*w:id="2"/);
    assert.match(footnotesXml, /unaudited preliminary totals/);
    assert.match(footnotesXml, /checklist/);

    // 3. Parse DOCX and verify rich AST
    const parsedDocx = await parseDocument(docxBuf, { output: 'structured', format: 'docx' });
    const docxStruct = parsedDocx.structured as DocxStructured;

    const table = findTable(docxStruct.blocks);
    assert.equal(table.headerRows, 2);
    assert.ok(table.cells && table.cells.length === 5, 'table should have 5 rows');
    // Row 0: Region (rowspan=2), Revenue (USD) (colspan=2, align=center), Notes (rowspan=2, align=right)
    assert.equal(table.cells[0][0].rowspan, 2);
    assert.equal(table.cells[0][1].colspan, 2);
    assert.equal(table.cells[0][1].align, 'center');
    assert.equal(table.cells[0][2].rowspan, 2);
    assert.equal(table.cells[0][2].align, 'right');
    // Row 2: EMEA (rowspan=2), 120k (bold, right), 145k, link to EMEA deck
    assert.equal(table.cells[2][0].rowspan, 2);
    assert.ok(table.cells[2][1].runs?.some((r) => r.bold && r.text.includes('120k')));
    assert.ok(table.cells[2][3].runs?.some((r) => r.href === 'https://example.org/emea'));
    // Row 4: APAC, Pending audit (colspan=2, center), mailto link
    assert.equal(table.cells[4][1].colspan, 2);
    assert.equal(table.cells[4][1].align, 'center');
    assert.ok(table.cells[4][2].runs?.some((r) => r.href === 'mailto:ops@example.org'));

    // Verify rich inline formatting on first paragraph
    const p0 = docxStruct.blocks.find((b) => b.type === 'paragraph');
    assert.ok(p0 && p0.type === 'paragraph');
    assert.ok(p0.runs.some((r) => r.bold && r.text.includes('bold')));
    assert.ok(p0.runs.some((r) => r.italic && r.text.includes('italic')));
    assert.ok(p0.runs.some((r) => r.underline && r.text.includes('underlined')));
    assert.ok(p0.runs.some((r) => r.strike && r.text.includes('deprecated')));
    assert.ok(p0.runs.some((r) => r.code && r.text.includes('inline_code()')));
    assert.ok(p0.runs.some((r) => r.subscript && r.text === '2'));
    assert.ok(p0.runs.some((r) => r.superscript && r.text === '2'));
    assert.ok(p0.runs.some((r) => r.href === 'https://example.org/report'));
    assert.ok(p0.runs.some((r) => r.footnoteRef === 'fn1'));

    // Verify nested lists (3 levels, mixed ordered -> unordered -> ordered)
    const lists = findLists(docxStruct.blocks);
    assert.equal(lists.length, 6);
    assert.deepEqual(
      lists.map((l) => ({ level: l.level, ordered: Boolean(l.ordered) })),
      [
        { level: 0, ordered: true },
        { level: 1, ordered: false },
        { level: 2, ordered: true },
        { level: 2, ordered: true },
        { level: 1, ordered: false },
        { level: 0, ordered: true },
      ]
    );

    // Verify page break, image, and footnotes
    assert.ok(docxStruct.blocks.some((b) => b.type === 'page_break'));
    const imgs = findImages(docxStruct.blocks);
    assert.equal(imgs.length, 1);
    assert.equal(imgs[0].mediaType, 'image/png');
    assert.equal(imgs[0].alt, 'Architecture diagram thumbnail');
    assert.ok(imgs[0].src.startsWith('data:image/png;base64,'));

    const fns = findFootnotes(docxStruct.blocks);
    assert.equal(fns.length, 2);

    // 4. DOCX -> HTML
    const toHtml = await convertDocument(docxBuf, 'html');
    assert.equal(toHtml.format, 'html');
    assert.equal(toHtml.fidelity, 'lossless');
    assert.deepEqual(toHtml.losses, []);
    const htmlStr = String(toHtml.value);
    assert.match(htmlStr, /<thead>/);
    assert.match(htmlStr, /<tbody>/);
    assert.match(htmlStr, /colspan="2"/);
    assert.match(htmlStr, /rowspan="2"/);
    assert.ok(htmlStr.includes('<a href="https://example.org/report">official report</a>'));
    assert.ok(htmlStr.includes('<img src="data:image/png;base64,'));
    assert.match(htmlStr, /<section class="footnotes">/);
    assert.match(htmlStr, /class="page-break"/);
    assert.ok(htmlStr.includes('<u>underlined</u>'));
    assert.ok(htmlStr.includes('<sub>2</sub>'));
    assert.ok(htmlStr.includes('<sup>2</sup>'));

    // 5. DOCX -> HTML -> DOCX second roundtrip stays lossless & structurally intact
    const htmlParsed = await parseDocument(htmlStr, { output: 'structured', format: 'html', inputType: 'text' });
    const htmlStruct = htmlParsed.structured as HtmlStructured;
    const rtTable = findTable(htmlStruct.blocks);
    assert.equal(rtTable.headerRows, 2);
    assert.equal(rtTable.cells?.[0][0].rowspan, 2);
    assert.equal(rtTable.cells?.[0][1].colspan, 2);
    assert.equal(findImages(htmlStruct.blocks).length, 1);
    assert.equal(findFootnotes(htmlStruct.blocks).length, 2);
    assert.equal(findLists(htmlStruct.blocks).length, 6);

    const toDocx2 = await convertDocument(htmlStr, 'docx');
    assert.equal(toDocx2.fidelity, 'lossless');
    assert.deepEqual(toDocx2.losses, []);
  });

  it('reports explicit structured losses when converting rich documents to Markdown and plain text', async () => {
    const toMd = await convertDocument(FIXTURE_PATH, 'md');
    assert.equal(toMd.format, 'md');
    assert.equal(toMd.fidelity, 'lossy');
    assert.ok(Array.isArray(toMd.losses) && toMd.losses.length > 0);

    const mdByCode = new Map(toMd.losses!.map((l) => [l.code, l]));
    assert.equal(mdByCode.get('MERGED_TABLE_CELLS_FLATTENED')?.count, 5);
    assert.equal(mdByCode.get('EMBEDDED_IMAGES_DROPPED')?.count, 1);
    assert.equal(mdByCode.get('PAGE_BREAKS_DROPPED')?.count, 1);
    assert.equal(mdByCode.get('INLINE_FORMATTING_DROPPED')?.count, 3); // underline + sub + sup

    const toText = await convertDocument(FIXTURE_PATH, 'text');
    assert.equal(toText.format, 'text');
    assert.equal(toText.fidelity, 'lossy');
    const txtByCode = new Map(toText.losses!.map((l) => [l.code, l]));
    assert.equal(txtByCode.get('MERGED_TABLE_CELLS_FLATTENED')?.count, 5);
    assert.equal(txtByCode.get('TABLES_FLATTENED')?.count, 1);
    assert.equal(txtByCode.get('EMBEDDED_IMAGES_DROPPED')?.count, 1);
    assert.equal(txtByCode.get('FOOTNOTES_DEGRADED')?.count, 2);
    assert.equal(txtByCode.get('NESTED_LIST_FLATTENED')?.count, 4);
    assert.ok((txtByCode.get('HYPERLINKS_DROPPED')?.count ?? 0) >= 3);
    assert.equal(txtByCode.get('PAGE_BREAKS_DROPPED')?.count, 1);
  });

  it('sanitizes unsafe hyperlink schemes while preserving safe URLs across HTML and DOCX', async () => {
    const html = `<!DOCTYPE html><html><body>
      <p><a href="https://example.org/safe">Safe</a> | <a href="mailto:hi@example.org">Mail</a> | <a href="#sec1">Anchor</a> | <a href="javascript:alert(1)">BadJS</a> | <a href="vbscript:msgbox(1)">BadVBS</a></p>
    </body></html>`;

    const toHtml = await convertDocument(html, 'html');
    const htmlOut = String(toHtml.value);
    assert.ok(htmlOut.includes('href="https://example.org/safe"'));
    assert.ok(htmlOut.includes('href="mailto:hi@example.org"'));
    assert.ok(htmlOut.includes('href="#sec1"'));
    assert.doesNotMatch(htmlOut, /javascript:/i);
    assert.doesNotMatch(htmlOut, /vbscript:/i);

    const toDocx = await convertDocument(html, 'docx');
    const zip = await JSZip.loadAsync(Buffer.from(toDocx.value as Uint8Array));
    const rels = (await zip.file('word/_rels/document.xml.rels')?.async('string')) ?? '';
    assert.ok(rels.includes('https://example.org/safe'));
    assert.ok(rels.includes('mailto:hi@example.org'));
    assert.doesNotMatch(rels, /javascript:/i);
    assert.doesNotMatch(rels, /vbscript:/i);
  });
  it('reads native table caption and a concrete Word numbering override without converter markers', () => {
    const numberingXml = '<w:numbering>' +
      '<w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:start w:val="3"/>' +
      '<w:numFmt w:val="decimal"/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="9"><w:abstractNumId w:val="2"/><w:lvlOverride w:ilvl="0">' +
      '<w:startOverride w:val="18"/></w:lvlOverride></w:num></w:numbering>';
    const documentXml = '<w:document><w:body>' +
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr>' +
      '<w:r><w:t>Eighteen</w:t></w:r></w:p>' +
      '<w:tbl><w:tblPr><w:tblCaption w:val="Existing &quot;Word&quot; caption"/></w:tblPr>' +
      '<w:tr><w:tc><w:p><w:r><w:t>Value</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
      '</w:body></w:document>';
    const blocks = parseDocxBlocksFromPackage({ numberingXml, documentXml });
    assert.equal(findLists(blocks)[0].start, 18);
    assert.equal(findTable(blocks).caption, 'Existing "Word" caption');
  });

  it('keeps adjacent and nested ordered-list starts and associates each native caption with its own table', async () => {
    const source = '<!doctype html><html><body>' +
      '<ol start="4"><li>Outer four<ol start="9"><li>Nested nine</li><li>Nested ten</li></ol>' +
      '<ol start="12"><li>Nested twelve</li></ol></li><li>Outer five</li></ol>' +
      '<ol start="4"><li>Restarts at four</li></ol>' +
      '<ol><li>Default one</li></ol><ol start="0"><li>Zero</li></ol>' +
      '<ol start="-2"><li>Minus two</li></ol>' +
      '<table><caption>One &amp; two</caption><tr><td>First row</td></tr></table>' +
      '<table><caption>Other table</caption><tr><td>Other row</td></tr></table>' +
      '</body></html>';

    const docx = await convertDocument(source, 'docx');
    assert.deepEqual(docx.losses, []);
    const buffer = Buffer.from(docx.value as Uint8Array);
    const zip = await JSZip.loadAsync(buffer);
    const xml = (await zip.file('word/document.xml')?.async('string')) ?? '';
    const lists = [...xml.matchAll(/<w:numId w:val="(\d+)"\/>/g)].map((m) => m[1]);
    assert.equal(lists.length, 9);
    assert.equal(lists[0], lists[4], 'outer list must continue after the nested lists');
    assert.equal(lists[1], lists[2], 'nested list must continue inside its own numbering');
    assert.equal(new Set(lists).size, 7, 'each separate ordered list must get a new native numId');
    assert.match(xml, /<w:tblCaption w:val="One &amp; two"\/>/);
    assert.match(xml, /<w:tblCaption w:val="Other table"\/>/);

    const doc = await parseDocument(buffer, { output: 'structured' });
    const blocks = (doc.structured as DocxStructured).blocks;
    assert.deepEqual(findLists(blocks).map((b) => [b.runs.map((r) => r.text).join(''), b.level, b.start]), [
      ['Outer four', 0, 4], ['Nested nine', 1, 9], ['Nested ten', 1, undefined],
      ['Nested twelve', 1, 12], ['Outer five', 0, undefined],
      ['Restarts at four', 0, 4], ['Default one', 0, 1], ['Zero', 0, 0], ['Minus two', 0, -2],
    ]);
    const tables = blocks.filter((b) => b.type === 'table');
    assert.deepEqual(tables.map((b) => [b.caption, b.rows[0][0]]), [
      ['One & two', 'First row'], ['Other table', 'Other row'],
    ]);

    const back = await convertDocument(buffer, 'html');
    const html = String(back.value);
    assert.equal((html.match(/<ol start="4">/g) ?? []).length, 2);
    assert.match(html, /<ol start="9">[\s\S]*<\/ol>\s*<ol start="12">/);
    assert.match(html, /<\/ol>\s*<ol>\s*<li>Default one/);
    assert.match(html, /<\/ol>\s*<ol start="0">\s*<li>Zero/);
    assert.match(html, /<\/ol>\s*<ol start="-2">\s*<li>Minus two/);
    assert.match(html, /<caption>One &amp; two<\/caption>[\s\S]*First row[\s\S]*<caption>Other table<\/caption>[\s\S]*Other row/);
    assert.equal(html.match(/One &amp; two/g)?.length, 1);
  });

  it('preserves ordered-list start numbers and table captions in HTML and DOCX and reports other losses', async () => {
    const html = '<!DOCTYPE html><html><body><ol start="4"><li>Four</li><li>Five</li></ol><table><caption>Summary</caption><tr><th>A</th><th>B</th></tr><tr><td>1</td><td>2</td></tr></table></body></html>';

    const toHtml = await convertDocument(html, 'html');
    assert.equal(toHtml.fidelity, 'lossless');
    assert.deepEqual(toHtml.losses, []);
    const htmlOut = String(toHtml.value);
    assert.ok(htmlOut.includes('<ol start="4">'));
    assert.ok(htmlOut.includes('<caption>Summary</caption>'));

    const again = await convertDocument(htmlOut, 'html');
    assert.equal(again.fidelity, 'lossless');
    assert.ok(String(again.value).includes('<ol start="4">'));
    assert.ok(String(again.value).includes('<caption>Summary</caption>'));

    const toDocx = await convertDocument(html, 'docx');
    assert.equal(toDocx.fidelity, 'lossless');
    assert.deepEqual(toDocx.losses, []);
    const buffer = Buffer.from(toDocx.value as Uint8Array);
    const zip = await JSZip.loadAsync(buffer);
    const documentXml = (await zip.file('word/document.xml')?.async('string')) ?? '';
    const numberingXml = (await zip.file('word/numbering.xml')?.async('string')) ?? '';
    assert.match(documentXml, /<w:tblCaption w:val="Summary"\/>/);
    assert.match(documentXml, /<w:pStyle w:val="Caption"\/>/);
    assert.match(numberingXml, /<w:start w:val="4"\/>/);

    const back = await convertDocument(buffer, 'html');
    const backHtml = String(back.value);
    assert.ok(backHtml.includes('<li>Four'));
    assert.ok(backHtml.includes('start="4"'));
    assert.ok(backHtml.includes('<caption>Summary</caption>'));
    assert.equal(backHtml.match(/Summary/g)?.length, 1);

    for (const target of ['md', 'text'] as const) {
      const r = await convertDocument(html, target);
      assert.equal(r.fidelity, 'lossy');
      const codes = r.losses!.map((l) => l.code);
      assert.ok(codes.includes('LIST_START_NUMBER_DROPPED'), target);
      assert.ok(codes.includes('TABLE_CAPTION_DROPPED'), target);
    }
  });
});
