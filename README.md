# ai-document-parser

TypeScript library for **parse / convert / edit / write** of office documents — built for AI agents and Node apps.

- **MIT** license
- Surgical **DOCX** / spreadsheet / EPUB / FB2 edit without full regeneration
- EPUB and FB2: a level-1 heading is a chapter; flow formats convert to and from both
- Permissive dependencies only (see [LICENSES.md](LICENSES.md))

## Install

```bash
npm install ai-document-parser
```

## Requirements

The package is **ESM-only** (`"type": "module"`). Import it with `import { … } from 'ai-document-parser'` — CommonJS `require()` is not supported. Node.js **>= 22.13.0** is required.


## Quick start

```ts
import {
  parseDocument,
  convertDocument,
  editDocument,
  writeDocument,
  detectFormat,
  chunkDocument,
} from 'ai-document-parser';

// Parse (accepts file path, Buffer, Uint8Array, ArrayBuffer, or raw text)
const result = await parseDocument('report.docx', { output: 'text' });
// output: 'text' | 'structured' | 'ast' | 'chunks'
// options: { format?, inputType?: 'auto' | 'path' | 'text', limits?, chunk?: { maxChars?, overlap? }, ocr? }

// Multi-page PDF structured output includes 1:1 page breakdown, status diagnostics & metadata
const pdf = await parseDocument('manual.pdf', { output: 'structured' });
// pdf.structured => { format: 'pdf', pageCount, pages: [{ page, text, blocks, paragraphs, status?, ocrUsed?, error? }], blocks, paragraphs }
// pdf.metadata   => { pageCount, title?, author? }

// Format detection & provenance-aware RAG chunks:
// output: 'chunks' keeps result.chunks: string[] (JSON in text) and adds result.richChunks: DocumentChunk[]
const fmt = await detectFormat(buffer);
const chunks = chunkDocument(pdf, { maxChars: 800, overlap: 100 });

// Convert preserves structure where possible (headings, tables, emphasis)
const { value } = await convertDocument('report.docx', 'md');
const slides = await convertDocument('deck.pptx', 'md'); // ## Slide N …

// Surgical edit
await editDocument('contract.docx', {
    type: 'docx',
    op: 'replace',
    oldString: 'Acme Corp',
    newString: 'Beta LLC',
});

await editDocument('budget.xlsx', {
    type: 'spreadsheet',
    op: 'patchCells',
    updates: [{ sheet: 'Q1', cell: 'B2', value: 1500 }],
});

// Create — plain paragraphs (markdown markers are literal text)
await writeDocument('memo.docx', {
    type: 'docx',
    content: 'Paragraph one\nParagraph two',
});

// Create — rich DOCX from markdown (lists, tables, headings, emphasis)
await writeDocument('report.docx', {
    type: 'docx',
    format: 'markdown',
    content: '# Title\n\n- item\n\n| A | B |\n|---|---|\n| 1 | 2 |\n',
});

await writeDocument('out.pdf', {
    type: 'pdf',
    content: 'Текст с кириллицей',
    title: 'Отчёт',
});
```

## Agent workflow

1. `parseDocument(path, { output: 'structured' })` — paragraphs / sheet grids / pptx slides
2. Inspect `getCapabilities(format).editModes` and choose `surgical`, `patchCells`, or explicit `rewrite`
3. `editDocument(...)` — targeted or structured changes
4. Re-read structured output to verify

PDF remains read/convert-only for writing (plain-text `writeDocument`). Scanned PDFs and raster images can be read via OCR when a Tesseract runtime is present — see [OCR](#ocr-scanned-pdfs-and-images).

See [docs/AGENT_GUIDE.md](docs/AGENT_GUIDE.md).

## Format matrix (v0.3)

| Format          | Parse     | Convert                                   | Edit operation (fidelity)      | Write                |
| --------------- | --------- | ----------------------------------------- | ------------------------------ | -------------------- |
| docx            | yes       | md/html/text/chunks/docx/odt/rtf/epub     | surgical replace/append; rewrite | plain / blocks / md  |
| xlsx / xls      | yes       | csv/md/html/text/chunks                   | patchCells (surgical)          | yes                  |
| pptx            | yes       | md/html/text/chunks                       | surgical replace              | plain / blocks / md  |
| eml             | headers, body, attachment metadata | text/chunks | - | - |
| pdf             | text + OCR of empty pages | md/html/text/chunks              | —                              | plain text           |
| images (png/jpg/tiff/gif/webp/bmp) | OCR text | md/html/text/chunks                | —                              | —                    |
| md / html       | yes       | md/html/text/csv/chunks/docx/odt/rtf/epub | rewrite                        | via flow rewrite     |
| csv / tsv       | yes (delimiter autodetect) | md/html/text/csv/chunks/docx/odt/rtf/epub | —                              | —                    |
| legacy .doc     | heuristic | md/html/text/chunks/docx/odt/rtf/epub     | —                              | via convertDocToDocx |
| odt             | yes       | md/html/text/chunks/docx/odt/rtf/epub     | surgical replace; rewrite     | plain / blocks / md  |
| ods             | yes       | csv/md/html/text/chunks                   | patchCells (rewrite)           | —                    |
| odp             | yes       | md/html/text/chunks                       | —                              | —                    |
| rtf / epub      | yes       | md/html/text/chunks/docx/odt/rtf/epub     | surgical replace; rewrite     | plain / blocks / md  |
| legacy .ppt     | —         | —                                         | —                              | —                    |

Notes:

- **DOCX ↔ HTML** preserves merged cells, nested lists with independent starting numbers, table headers and captions, hyperlinks, footnotes, page breaks, inline formatting, and supported embedded images. DOCX stores list starts in native numbering definitions and keeps captions linked to their tables. Markdown and plain text cannot represent every feature; check the structured `losses` and `fidelity` fields in `ConvertResult`. An empty loss report covers tracked features, not exact visual layout. Markdown-to-Markdown remains passthrough.
- Write with `format: 'html'` keeps layout in DOCX/ODT: alignment, spacing, indents, line height, font size/family/color, letter-spacing, page breaks, body defaults and `@page` size/margins (inline `style` + simple `<style>` rules); unsupported CSS is reported as `HTML_STYLE_IGNORED`.
- Convert target `pdf` is **not** supported (create PDF with `writeDocument`).
- Convert target `pptx` / `pdf` is **not** supported by design (create with `writeDocument`). Convert **from** pptx/odp is only `md|html|text|chunks` — **pptx→docx** is unsupported (not a host bug).
- **DOCX** and **PPTX** cannot convert **to csv** (use a spreadsheet source). Multi-sheet workbooks export the first sheet to CSV unless `options.sheet` is passed (`CSV_FIRST_SHEET` message when defaulting).
- **Write** for docx/odt/rtf/epub/pptx: `{ content }` is plain paragraphs only; use `{ format: 'markdown', content }` or `{ blocks }` for headings/lists/tables/blockquotes. PPTX: `#`/`##` start a new slide; lists/tables round-trip structurally (`list_item` / `table` on parse). Inline/blockquote/code on PPTX are lossy and emit `PPTX_*` warnings on `WriteResult.warnings`.
- Markdown `>` blockquotes round-trip for docx/odt/rtf/epub.
- **Edit fidelity:** `EditResult.mode` is `surgical` when package markup is patched in place and `rewrite` when content is regenerated. ODS `patchCells` currently reports `rewrite`.
- `getCapabilities()` (CLI: `capabilities`) reports the exact per-format matrix.


### Structured tables & embedded images

```ts
import { parseDocument, extractTables } from 'ai-document-parser';

const doc = await parseDocument('report.docx', { output: 'structured', extractImages: true });
const tables = extractTables(doc); // headers, rows, caption?, cells?, sourcePage?, sourceSheet?, toMarkdown(), toCsv()
const images = doc.images ?? [];   // id, mediaType, alt?, width?, height?, data, base64, dataUri, byteLength
```

### Email messages (EML)

Read a .eml path, a MIME message buffer, or an inline string with
`{ format: 'eml', inputType: 'text' }`. Structured output includes message headers,
body blocks and attachment metadata. `extractAttachments: true` adds
`contentBase64` to each attachment in structured output. It does not create files,
open attachments, or fetch linked resources. `includeRawContent: true` includes the
original HTML when present. Treat it as untrusted display data. The reader covers
plain mail and common multipart messages, not Outlook .msg or encrypted mail.

### Machine-readable CLI

`--json` keeps its existing output. Use `--json-v1` for exactly one versioned JSON
object on stdout, on success or failure:

```sh
ai-document-parser read sheet.tsv --tables --json-v1
ai-document-parser convert report.docx --to html --json-v1
ai-document-parser capabilities --format pdf --json-v1
```

A successful message is `{ "schemaVersion": 1, "ok": true, "command": "read",
"result": ... }`. Command failures are `{ "schemaVersion": 1, "ok": false,
"command": "read", "error": { "code": "...", "message": "..." } }`.
Use the error code for automation, not the message. Exit codes: `0` success,
`2` invalid arguments, `3` missing file or I/O error, `4` document or format
failure, `130` cancellation, `1` unexpected error. Optional progress goes to
stderr. Conversion without `-o` marks binary output as `valueEncoding: "base64"`;
with `-o` the result reports the destination instead. Put options before
`--append`, which consumes remaining arguments, or before `--` followed by a
literal input. A lone `-` reads stdin for `read`.

### Stream PDF pages or chunks

```sh
ai-document-parser stream-pdf report.pdf --output pages --no-ocr
ai-document-parser stream-pdf report.pdf --output chunks --max-chunks 100 --progress
```

The same pull-based API is available as `streamPdf(input, options)` from the
package root and `ai-document-parser/parse`. The library yields page or chunk
records as the consumer requests them. Each record includes `pageCount` and
the real, one-based source page in `page.page` or `chunk.page`. Options include
`signal`, `ocr`, `onProgress`, `limits.maxFileBytes`, `limits.maxPdfPages`,
and, for chunks, `maxChunks` (default 10,000) and `chunk` sizing. The PDF
bytes are still retained by the reader; output is incremental, not input.
Streaming does not filter recurring headers using other pages. In auto OCR,
the OCR progress total is an upper bound.

The CLI writes one versioned JSON object per line. A successful stream ends with
`{ "schemaVersion": 1, "type": "done", "ok": true, "emitted": ... }`.
Chunk mode adds `limitReached` if it reached the requested cap, which does not
imply there were more chunks. Failure replaces the final record with
`{ "schemaVersion": 1, "type": "error", "ok": false, "error": { "code": "...",
"message": "..." } }` and a nonzero exit code. Records emitted before failure
are partial output. Use `-` for stdin, and `--progress` for stderr progress.
Warnings for a page with no emitted chunks are available in page mode.

## OCR (scanned PDFs and images)

`parseDocument` already runs OCR when a Tesseract runtime is available:

- Raster images (`png`, `jpg`, `tiff`, `gif`, `webp`, `bmp`) are always OCR'd unless you pass `ocr: false`.
- PDF pages are read with pdf.js first. Pages with almost no text (scans) are OCR'd automatically (`enabled: 'auto'`). Pass `{ enabled: true }` to OCR every page, or `ocr: false` to skip OCR.

To cancel PDF extraction or OCR, pass `signal: controller.signal` and call
`controller.abort()`. Parsing rejects with `DocumentError` code `ABORTED`, not a
partial result. A custom OCR provider also receives the signal and should stop
its own work when it is aborted. `onProgress` receives
`{ phase, page, completed, total }`; `extract` and `ocr` are separate phases because
OCR may cover only a subset of pages. Progress is reported after each completed
page attempt.

Scanned PDF pages are rendered to images with **PDFium compiled to WebAssembly** ([`@hyzyla/pdfium`](https://www.npmjs.com/package/@hyzyla/pdfium), MIT; PDFium itself is BSD-3-Clause/Apache-2.0). It ships inside the npm dependency tree (`pdfium.wasm`, ~5 MB), needs no native binary, and works the same on Windows, macOS, and Linux, so scanned-PDF OCR needs only Tesseract. `pdftoppm` (Poppler) is an optional fallback: it is used when PDFium cannot load or render a page (warning `PDF_OCR_RASTER_FALLBACK`). Set `ocr.pdfRasterizer` to `'pdfium'` or `'pdftoppm'` to force one renderer (default `'auto'`). `ADP_PDFIUM_WASM` overrides the path to `pdfium.wasm`.

The npm package does **not** ship the Tesseract binary or language data. Provide a runtime in one of these ways (first match wins):

1. Explicit options: `{ bin, tessdataDir, popplerBin }`
2. Environment: `ADP_TESSERACT`, `ADP_TESSDATA` or `TESSDATA_PREFIX`, `ADP_PDFTOPPM`
3. A bundled folder at `resources/ocr` (Electron hosts can pack this as `extraResources` so `process.resourcesPath/ocr` resolves)
4. `tesseract` (and, only as the optional scanned-PDF fallback, `pdftoppm`) on `PATH`

Bundled layout:

```
resources/ocr/bin/tesseract(.exe)
resources/ocr/tessdata/eng.traineddata
resources/ocr/tessdata/<lang>.traineddata
resources/ocr/bin/pdftoppm(.exe)   (optional fallback renderer)
resources/ocr/lib/                 (optional)
```

A bundled runtime is used only when the binary exists **and** every requested language has a `*.traineddata` file. Fetch official tessdata (and optionally copy a system binary) with:

```bash
node scripts/fetch-ocr-runtime.mjs --dry-run
node scripts/fetch-ocr-runtime.mjs --langs rus,eng
node scripts/fetch-ocr-runtime.mjs --langs deu,eng --set best
```

`--set` may be `fast` (default), `best`, or `standard`. Any Tesseract language id works — URLs are built from the official GitHub tessdata templates. `--bin download --bin-url` accepts a raw binary or an archive (zip, tar.*, 7z, NSIS, 7-Zip SFX); pass `--bin-sha256` to verify the download. Scanned-PDF OCR does not need Poppler: pages are rendered with the bundled PDFium (WebAssembly). Poppler (`pdftoppm`) is GPL, so the script does not download it unless you pass `--poppler-url`; it is only a fallback renderer.

```ts
import { parseDocument, convertDocument, resolveOcrRuntime } from 'ai-document-parser';
import type { OcrOptions, OcrProvider } from 'ai-document-parser';

// Historical default (rus+eng, auto on empty PDF pages and images)
await parseDocument('scan.pdf');

await parseDocument('scan.pdf', { ocr: false });
await parseDocument('scan.de.pdf', {
  ocr: {
    languages: ['deu', 'eng'],
    tessdataDir: '/usr/share/tesseract-ocr/5/tessdata',
  },
});

// Custom engine (tesseract.js, a cloud API, …)
const provider: OcrProvider = {
  async recognize({ imagePath, page }) {
    const text = await myEngine(imagePath);
    return { words: text ? [{ text, x: 0, y: 0, width: 1, height: 10, page }] : [] };
  },
};
await parseDocument('scan.png', { ocr: { languages: ['eng'], provider } });

const runtime = resolveOcrRuntime({ languages: ['deu', 'eng'] });
```

Warnings such as `OCR_LANG_MISSING`, `PDF_OCR_UNAVAILABLE`, or `IMAGE_OCR_USED` are returned on `DocumentResult.warnings` (and on `ConvertResult.messages` when converting).

## Subpath exports

```ts
import { parseDocument } from 'ai-document-parser/parse';
import { convertDocument } from 'ai-document-parser/convert';
import { editDocument } from 'ai-document-parser/edit';
import { writeDocument } from 'ai-document-parser/write';
```

## CLI

```bash
npx ai-document-parser read file.docx --output text
npx ai-document-parser read file.docx --output structured
npx ai-document-parser read scan.pdf --ocr-lang rus,eng
npx ai-document-parser read scan.pdf --no-ocr
npx ai-document-parser convert file.docx --to md -o out.md
npx ai-document-parser convert deck.pptx --to md -o slides.md
npx ai-document-parser edit file.docx --replace "old" "new"
npx ai-document-parser edit file.docx --replace "dup" "new" --all
npx ai-document-parser write-docx out.docx --content "Hello"
npx ai-document-parser write-xlsx out.xlsx --sheet Data --csv "a,b\n1,2"
npx ai-document-parser write-pdf out.pdf --content "Текст" --title "Отчёт"
npx ai-document-parser read data.tsv --tables --json
npx ai-document-parser read report.docx --extract-images --json
npx ai-document-parser read scan.pdf --json --progress
npx ai-document-parser read "# Hello" --format md --input-type text --rich-chunks
npx ai-document-parser read report.pdf --metadata
npx ai-document-parser capabilities --format docx
```

Verify tarball contents and public ESM entrypoints before publishing with `npm run check:pack`.

## License

MIT — see [LICENSE](LICENSE) and [LICENSES.md](LICENSES.md).
