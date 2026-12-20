import { DocumentError } from '../utils/errors.js';
import type { ContentBlock, DocxStructured, InlineRun, TableCell, TextAlign } from '../types.js';
import { flattenBlocksToParagraphs } from '../convert/blocks.js';
import { isMonospaceFont, parseCodeStyleId } from '../utils/code-style.js';
import { coalesceAdjacentBlockquotes, isQuoteStyleId } from '../utils/quote-style.js';
import type JSZip from 'jszip';

export type DocxMediaEntry = {
  dataUri: string;
  mediaType: string;
};

export type DocxPackageParts = {
  documentXml: string;
  stylesXml?: string;
  numberingXml?: string;
  relsXml?: string;
  footnotesXml?: string;
  endnotesXml?: string;
  media?: Map<string, DocxMediaEntry>;
};

type CharStyleFlags = {
  bold?: boolean;
  italic?: boolean;
  strike?: boolean;
  underline?: boolean;
  superscript?: boolean;
  subscript?: boolean;
};

type NumberingLevel = { format?: string; start?: number };
type NumberingIndex = {
  numToAbstract: Map<string, string>;
  abstractLevels: Map<string, Map<number, NumberingLevel>>;
  overrides: Map<string, Map<number, NumberingLevel>>;
};

const MEDIA_MIME_BY_EXT: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
};

function decodeXmlEntities(s: string): string {
  return s
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function attr(el: string, name: string): string | undefined {
  const re = new RegExp(`${name}="([^"]*)"`, 'i');
  const m = re.exec(el);
  if (m) return decodeXmlEntities(m[1]);
  const re2 = new RegExp(`${name}='([^']*)'`, 'i');
  const m2 = re2.exec(el);
  return m2 ? decodeXmlEntities(m2[1]) : undefined;
}

function extractBodyInner(xml: string): string {
  const m = /<w:body[^>]*>([\s\S]*)<\/w:body>/i.exec(xml);
  return m ? m[1] : xml;
}

function findBalancedEnd(xml: string, start: number, localName: string): number {
  const openRe = new RegExp(`<w:${localName}\\b`, 'g');
  const closeRe = new RegExp(`</w:${localName}>`, 'g');
  openRe.lastIndex = start;
  const first = openRe.exec(xml);
  if (!first || first.index !== start) return -1;

  const gt = xml.indexOf('>', first.index);
  if (gt < 0) return -1;
  if (xml.charAt(gt - 1) === '/') return gt + 1;

  let depth = 1;
  let i = gt + 1;
  while (depth > 0 && i < xml.length) {
    openRe.lastIndex = i;
    closeRe.lastIndex = i;
    const nextOpen = openRe.exec(xml);
    const nextClose = closeRe.exec(xml);
    if (!nextClose) return -1;
    if (nextOpen && nextOpen.index < nextClose.index) {
      const openGt = xml.indexOf('>', nextOpen.index);
      if (openGt < 0) return -1;
      if (xml.charAt(openGt - 1) === '/') {
        i = openGt + 1;
        continue;
      }
      depth++;
      i = openGt + 1;
    } else {
      depth--;
      i = nextClose.index + nextClose[0].length;
      if (depth === 0) return i;
    }
  }
  return -1;
}

function iterBodyParts(body: string): Array<{ kind: 'p' | 'tbl'; xml: string }> {
  const parts: Array<{ kind: 'p' | 'tbl'; xml: string }> = [];
  let i = 0;
  while (i < body.length) {
    const tblAt = body.indexOf('<w:tbl', i);
    const pAt = body.indexOf('<w:p', i);
    if (tblAt < 0 && pAt < 0) break;
    let kind: 'p' | 'tbl';
    let start: number;
    if (tblAt >= 0 && (pAt < 0 || tblAt < pAt)) {
      const after = body.charAt(tblAt + 6);
      if (after && !/[\s/>]/.test(after)) {
        i = tblAt + 6;
        continue;
      }
      kind = 'tbl';
      start = tblAt;
    } else {
      const after = body.charAt(pAt + 4);
      if (after && !/[\s/>]/.test(after)) {
        i = pAt + 4;
        continue;
      }
      kind = 'p';
      start = pAt;
    }
    const end = findBalancedEnd(body, start, kind);
    if (end < 0) {
      i = start + 1;
      continue;
    }
    parts.push({ kind, xml: body.slice(start, end) });
    i = end;
  }
  return parts;
}

function parseRels(relsXml: string | undefined): Map<string, string> {
  const map = new Map<string, string>();
  if (!relsXml) return map;
  const re = /<Relationship\b[^>]*>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(relsXml)) !== null) {
    const el = m[0];
    const id = attr(el, 'Id');
    const target = attr(el, 'Target');
    if (id && target) map.set(id, target);
  }
  return map;
}

function isUnderlineEnabled(rPr: string): boolean {
  const m = /<w:u\b([^>]*)>/i.exec(rPr);
  if (!m) return false;
  const val = /w:val="([^"]*)"/i.exec(m[1])?.[1] ?? /w:val='([^']*)'/i.exec(m[1])?.[1];
  if (val != null) {
    const v = val.toLowerCase();
    return v !== 'none' && v !== '0' && v !== 'false';
  }
  return true;
}

function parseCharStyles(stylesXml: string | undefined): Map<string, CharStyleFlags> {
  const map = new Map<string, CharStyleFlags>();
  if (!stylesXml) return map;

  const styleRe = /<w:style\b[^>]*>[\s\S]*?<\/w:style>/g;
  let sm: RegExpExecArray | null;
  while ((sm = styleRe.exec(stylesXml)) !== null) {
    const block = sm[0];
    const open = block.match(/<w:style\b[^>]*>/)?.[0] ?? '';
    const styleId =
      attr(open, 'w:styleId') ??
      /<w:name\b[^>]*w:val="([^"]+)"/.exec(block)?.[1];
    if (!styleId) continue;

    const rPr = /<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/.exec(block)?.[0] ?? '';
    const flags: CharStyleFlags = {};
    if (isOnOffEnabled(rPr, 'b') || isOnOffEnabled(rPr, 'bCs')) flags.bold = true;
    if (isOnOffEnabled(rPr, 'i') || isOnOffEnabled(rPr, 'iCs')) flags.italic = true;
    if (isOnOffEnabled(rPr, 'strike') || isOnOffEnabled(rPr, 'dstrike')) {
      flags.strike = true;
    }
    if (isUnderlineEnabled(rPr) && !/^Hyperlink$/i.test(styleId)) flags.underline = true;

    if (/^Strong$/i.test(styleId)) flags.bold = true;
    if (/^(Emphasis|SubtleEmphasis|IntenseEmphasis)$/i.test(styleId)) flags.italic = true;
    if (/IntenseEmphasis/i.test(styleId)) flags.bold = true;

    if (flags.bold || flags.italic || flags.strike || flags.underline) map.set(styleId, flags);
  }

  const basedOn = new Map<string, string>();
  const styleRe2 = /<w:style\b[^>]*>[\s\S]*?<\/w:style>/g;
  let sm2: RegExpExecArray | null;
  while ((sm2 = styleRe2.exec(stylesXml)) !== null) {
    const block = sm2[0];
    const open = block.match(/<w:style\b[^>]*>/)?.[0] ?? '';
    const styleId = attr(open, 'w:styleId');
    const base = /<w:basedOn\b[^>]*w:val="([^"]+)"/.exec(block)?.[1];
    if (styleId && base) basedOn.set(styleId, base);
  }

  const resolve = (id: string, seen = new Set<string>()): CharStyleFlags => {
    if (seen.has(id)) return map.get(id) ?? {};
    seen.add(id);
    const own = map.get(id) ?? {};
    const parentId = basedOn.get(id);
    if (!parentId) return own;
    const parent = resolve(parentId, seen);
    return {
      bold: own.bold || parent.bold,
      italic: own.italic || parent.italic,
      strike: own.strike || parent.strike,
      underline: own.underline || parent.underline,
    };
  };

  for (const id of new Set([...map.keys(), ...basedOn.keys()])) {
    const resolved = resolve(id);
    if (resolved.bold || resolved.italic || resolved.strike || resolved.underline) {
      map.set(id, resolved);
    }
  }

  return map;
}

function parseNumbering(numberingXml: string | undefined): NumberingIndex {
  const numToAbstract = new Map<string, string>();
  const abstractLevels = new Map<string, Map<number, NumberingLevel>>();
  const overrides = new Map<string, Map<number, NumberingLevel>>();
  if (!numberingXml) return { numToAbstract, abstractLevels, overrides };

  const absRe = /<w:abstractNum\b[^>]*>[\s\S]*?<\/w:abstractNum>/g;
  let am: RegExpExecArray | null;
  while ((am = absRe.exec(numberingXml)) !== null) {
    const block = am[0];
    const open = block.match(/<w:abstractNum\b[^>]*>/)?.[0] ?? '';
    const absId = attr(open, 'w:abstractNumId');
    if (absId == null) continue;
    const levels = new Map<number, NumberingLevel>();
    const lvlRe = /<w:lvl\b[^>]*>[\s\S]*?<\/w:lvl>/g;
    let lm: RegExpExecArray | null;
    while ((lm = lvlRe.exec(block)) !== null) {
      const lvlBlock = lm[0];
      const lvlOpen = lvlBlock.match(/<w:lvl\b[^>]*>/)?.[0] ?? '';
      const ilvl = Number(attr(lvlOpen, 'w:ilvl') ?? '0');
      levels.set(ilvl, {
        format: attr(lvlBlock.match(/<w:numFmt\b[^>]*>/)?.[0] ?? '', 'w:val'),
        start: numberingValue(lvlBlock.match(/<w:start\b[^>]*>/)?.[0]),
      });
    }
    abstractLevels.set(absId, levels);
  }

  const numRe = /<w:num\b[^>]*>[\s\S]*?<\/w:num>/g;
  let nm: RegExpExecArray | null;
  while ((nm = numRe.exec(numberingXml)) !== null) {
    const block = nm[0];
    const open = block.match(/<w:num\b[^>]*>/)?.[0] ?? '';
    const numId = attr(open, 'w:numId');
    const absId =
      /<w:abstractNumId\b[^>]*w:val="([^"]+)"/.exec(block)?.[1] ??
      /<w:abstractNumId\b[^>]*w:val='([^']+)'/.exec(block)?.[1];
    if (numId != null && absId != null) {
      numToAbstract.set(numId, absId);
      const levels = new Map<number, NumberingLevel>();
      for (const [xml] of block.matchAll(/<w:lvlOverride\b[^>]*>[\s\S]*?<\/w:lvlOverride>/g)) {
        const level = Number(attr(xml.match(/<w:lvlOverride\b[^>]*>/)?.[0] ?? '', 'w:ilvl') ?? '0');
        levels.set(level, {
          format: attr(xml.match(/<w:numFmt\b[^>]*>/)?.[0] ?? '', 'w:val'),
          start: numberingValue(xml.match(/<w:startOverride\b[^>]*>/)?.[0]) ??
            numberingValue(xml.match(/<w:start\b[^>]*>/)?.[0]),
        });
      }
      if (levels.size) overrides.set(numId, levels);
    }
  }

  return { numToAbstract, abstractLevels, overrides };
}

function numberingValue(tag: string | undefined): number | undefined {
  const value = tag === undefined ? undefined : attr(tag, 'w:val');
  if (value === undefined || !/^[+-]?\d+$/.test(value)) return undefined;
  const n = Number(value);
  return Number.isSafeInteger(n) ? n : undefined;
}

function paragraphNumbering(paraXml: string, numbering: NumberingIndex) {
  const id = attr(paraXml.match(/<w:numId\b[^>]*>/)?.[0] ?? '', 'w:val');
  if (id === undefined) return undefined;
  const abstractId = numbering.numToAbstract.get(id);
  if (abstractId === undefined) return undefined;
  const level = listLevel(paraXml);
  const definition = numbering.abstractLevels.get(abstractId)?.get(level);
  const override = numbering.overrides.get(id)?.get(level);
  const format = override?.format ?? definition?.format ?? 'bullet';
  return { id, ordered: format !== 'bullet' && format !== 'none', start: override?.start ?? definition?.start ?? 1 };
}

function extractRunTexts(inner: string): string {
  const texts: string[] = [];
  const tokenRe =
    /<w:tab\b[^/]*\/>|<w:tab\b[^>]*>\s*<\/w:tab>|<w:br\b[^>]*\/>|<w:br\b[^>]*>\s*<\/w:br>|<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g;
  let tm: RegExpExecArray | null;
  while ((tm = tokenRe.exec(inner)) !== null) {
    if (tm[0].startsWith('<w:tab')) texts.push('\t');
    else if (tm[0].startsWith('<w:br')) {
      if (/w:type=["']page["']/i.test(tm[0])) continue;
      texts.push('\n');
    } else texts.push(decodeXmlEntities(tm[1] ?? ''));
  }
  return texts.join('');
}

function isOnOffEnabled(rPr: string, tag: string): boolean {
  const re = new RegExp(`<w:${tag}\\b([^>]*)>`, 'i');
  const m = re.exec(rPr);
  if (!m) return false;
  const attrs = m[1];
  const val =
    /w:val="([^"]*)"/i.exec(attrs)?.[1] ?? /w:val='([^']*)'/i.exec(attrs)?.[1];
  if (val != null) {
    const v = val.toLowerCase();
    return v !== '0' && v !== 'false' && v !== 'off';
  }
  return true;
}

function flagsFromRPr(
  inner: string,
  charStyles: Map<string, CharStyleFlags>
): CharStyleFlags {
  const rPr = /<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/.exec(inner)?.[0] ?? '';
  const styleId =
    /<w:rStyle\b[^>]*w:val="([^"]+)"/.exec(rPr)?.[1] ??
    /<w:rStyle\b[^>]*w:val='([^']+)'/.exec(rPr)?.[1];
  const fromStyle = styleId ? charStyles.get(styleId) ?? {} : {};

  const bold =
    fromStyle.bold || isOnOffEnabled(rPr, 'b') || isOnOffEnabled(rPr, 'bCs');
  const italic =
    fromStyle.italic || isOnOffEnabled(rPr, 'i') || isOnOffEnabled(rPr, 'iCs');
  const strike =
    fromStyle.strike ||
    isOnOffEnabled(rPr, 'strike') ||
    isOnOffEnabled(rPr, 'dstrike');
  const underline =
    fromStyle.underline || isUnderlineEnabled(rPr);
  const vertAlign =
    /<w:vertAlign\b[^>]*w:val="([^"]+)"/i.exec(rPr)?.[1]?.toLowerCase() ??
    /<w:vertAlign\b[^>]*w:val='([^']+)'/i.exec(rPr)?.[1]?.toLowerCase();

  return {
    ...(bold ? { bold: true } : {}),
    ...(italic ? { italic: true } : {}),
    ...(strike ? { strike: true } : {}),
    ...(underline ? { underline: true } : {}),
    ...(vertAlign === 'superscript' ? { superscript: true } : {}),
    ...(vertAlign === 'subscript' ? { subscript: true } : {}),
  };
}

function parseRunElement(
  runXml: string,
  charStyles: Map<string, CharStyleFlags>,
  href?: string
): InlineRun | null {
  const fn =
    /<w:footnoteReference\b[^>]*w:id="([^"]+)"/.exec(runXml)?.[1] ??
    /<w:footnoteReference\b[^>]*w:id='([^']+)'/.exec(runXml)?.[1];
  if (fn != null && fn !== '0' && fn !== '-1') {
    return { text: `[^fn${fn}]`, footnoteRef: `fn${fn}` };
  }
  const en =
    /<w:endnoteReference\b[^>]*w:id="([^"]+)"/.exec(runXml)?.[1] ??
    /<w:endnoteReference\b[^>]*w:id='([^']+)'/.exec(runXml)?.[1];
  if (en != null && en !== '0' && en !== '-1') {
    return { text: `[^en${en}]`, footnoteRef: `en${en}` };
  }

  const text = extractRunTexts(runXml);
  if (!text) return null;
  const flags = flagsFromRPr(runXml, charStyles);
  const fonts = [
    ...runXml.matchAll(/w:(?:ascii|hAnsi|cs)="([^"]+)"/g),
    ...runXml.matchAll(/w:(?:ascii|hAnsi|cs)='([^']+)'/g),
  ].map((m) => m[1]);
  const code =
    fonts.length > 0 && fonts.every((f) => isMonospaceFont(f)) ? true : undefined;
  return {
    text,
    ...flags,
    ...(code ? { code: true } : {}),
    ...(href ? { href } : {}),
  };
}

function parseParagraphRuns(
  paraXml: string,
  charStyles: Map<string, CharStyleFlags>,
  rels: Map<string, string>
): InlineRun[] {
  const runs: InlineRun[] = [];
  const withoutPPr = paraXml.replace(/<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/, '');

  const tokenRe = /<w:hyperlink\b[^>]*>[\s\S]*?<\/w:hyperlink>|<w:r\b[^>]*>[\s\S]*?<\/w:r>/g;
  let m: RegExpExecArray | null;
  while ((m = tokenRe.exec(withoutPPr)) !== null) {
    const chunk = m[0];
    if (chunk.startsWith('<w:hyperlink')) {
      const open = chunk.match(/<w:hyperlink\b[^>]*>/)?.[0] ?? '';
      const rId = attr(open, 'r:id');
      const anchor = attr(open, 'w:anchor');
      let href: string | undefined;
      if (rId && rels.has(rId)) href = rels.get(rId);
      else if (anchor) href = `#${anchor}`;

      const innerRunRe = /<w:r\b[^>]*>[\s\S]*?<\/w:r>/g;
      let rm: RegExpExecArray | null;
      while ((rm = innerRunRe.exec(chunk)) !== null) {
        const run = parseRunElement(rm[0], charStyles, href);
        if (run) runs.push(run);
      }
    } else {
      const run = parseRunElement(chunk, charStyles);
      if (run) runs.push(run);
    }
  }

  if (runs.length === 0) {
    const text = extractRunTexts(withoutPPr);
    const cleaned = text.replace(/\t/g, ' ').replace(/\s+/g, ' ').trim();
    if (cleaned) runs.push({ text: cleaned });
  }
  return runs;
}

function paragraphStyleId(paraXml: string): string | undefined {
  return (
    /<w:pStyle\b[^>]*w:val="([^"]+)"/.exec(paraXml)?.[1] ??
    /<w:pStyle\b[^>]*w:val='([^']+)'/.exec(paraXml)?.[1]
  );
}

function paragraphAlign(paraXml: string): TextAlign | undefined {
  const pPr = /<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/.exec(paraXml)?.[0];
  if (!pPr) return undefined;
  const val =
    /<w:jc\b[^>]*w:val="([^"]+)"/i.exec(pPr)?.[1]?.toLowerCase() ??
    /<w:jc\b[^>]*w:val='([^']+)'/i.exec(pPr)?.[1]?.toLowerCase();
  if (val === 'left' || val === 'start') return 'left';
  if (val === 'center') return 'center';
  if (val === 'right' || val === 'end') return 'right';
  if (val === 'both' || val === 'distribute' || val === 'justify') return 'justify';
  return undefined;
}

function hasPageBreakBefore(paraXml: string): boolean {
  const pPr = /<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/.exec(paraXml)?.[0];
  if (!pPr) return false;
  return isOnOffEnabled(pPr, 'pageBreakBefore');
}

function hasInlinePageBreak(paraXml: string): boolean {
  return /<w:br\b[^>]*w:type=["']page["'][^>]*\/?\s*>/i.test(paraXml);
}

function codeParagraphMeta(paraXml: string): { isCode: boolean; language?: string } {
  const fromStyle = parseCodeStyleId(paragraphStyleId(paraXml));
  if (fromStyle.isCode) return fromStyle;
  if (isListItem(paraXml) || headingLevel(paraXml)) return { isCode: false };
  if (!isMonospaceOnlyParagraph(paraXml)) return { isCode: false };
  return { isCode: true };
}

function isMonospaceOnlyParagraph(paraXml: string): boolean {
  const runRe = /<w:r\b[^>]*>[\s\S]*?<\/w:r>/g;
  let m: RegExpExecArray | null;
  let sawText = false;
  while ((m = runRe.exec(paraXml)) !== null) {
    const text = extractRunTexts(m[0]);
    if (!text.trim()) continue;
    sawText = true;
    const fonts = [
      ...m[0].matchAll(/w:(?:ascii|hAnsi|cs)="([^"]+)"/g),
      ...m[0].matchAll(/w:(?:ascii|hAnsi|cs)='([^']+)'/g),
    ].map((fm) => fm[1]);
    if (!fonts.length) return false;
    if (!fonts.every((f) => isMonospaceFont(f))) return false;
  }
  return sawText;
}

function headingLevel(paraXml: string): 1 | 2 | 3 | 4 | 5 | 6 | null {
  const style = paragraphStyleId(paraXml);
  if (style) {
    if (/^Title$/i.test(style)) return 1;
    const hm = /^Heading\s*([1-6])$/i.exec(style) || /^heading\s*([1-6])$/i.exec(style);
    if (hm) return Number(hm[1]) as 1 | 2 | 3 | 4 | 5 | 6;
  }
  const outline = /<w:outlineLvl\b[^>]*w:val="(\d+)"/.exec(paraXml);
  if (outline) {
    const lvl = Number(outline[1]) + 1;
    if (lvl >= 1 && lvl <= 6) return lvl as 1 | 2 | 3 | 4 | 5 | 6;
  }
  return null;
}

function tocLevel(paraXml: string): number | null {
  const style = paragraphStyleId(paraXml);
  if (!style) return null;
  if (/^TOCHeading$/i.test(style)) return 0;
  const m = /^TOC([1-9])$/i.exec(style);
  if (m) return Number(m[1]) - 1;
  return null;
}

function isListItem(paraXml: string): boolean {
  return /<w:numPr[\s\S]*?<\/w:numPr>/.test(paraXml) || /<w:numPr\b[^/]*\/>/.test(paraXml);
}

function isQuoteParagraph(paraXml: string): boolean {
  return isQuoteStyleId(paragraphStyleId(paraXml));
}

function listLevel(paraXml: string): number {
  const n = numberingValue(paraXml.match(/<w:ilvl\b[^>]*>/)?.[0]);
  return n !== undefined && n >= 0 && n <= 8 ? n : 0;
}

function isDropCap(paraXml: string): boolean {
  return /w:dropCap="/.test(paraXml) || /w:dropCap='/.test(paraXml);
}

function compactTableText(rows: string[][]): string {
  return rows
    .map((r) => r.map((c) => c.replace(/\s+/g, ' ').trim()).filter(Boolean).join(' · '))
    .filter(Boolean)
    .join(' / ');
}

function normalizeMediaTarget(target: string): string {
  const cleaned = target.replace(/^\/+/, '').replace(/^\.\/+/, '');
  if (cleaned.startsWith('word/')) return cleaned;
  return `word/${cleaned}`;
}

function parseParagraphImages(paraXml: string, ctx: ParseCtx): ContentBlock[] {
  if (!ctx.media?.size) return [];
  const images: ContentBlock[] = [];
  const drawingRe = /<w:drawing\b[^>]*>[\s\S]*?<\/w:drawing>/g;
  let m: RegExpExecArray | null;
  while ((m = drawingRe.exec(paraXml)) !== null) {
    const drawing = m[0];
    const blip = /<a:blip\b[^>]*>/i.exec(drawing)?.[0];
    const rId = blip ? attr(blip, 'r:embed') : undefined;
    if (!rId) continue;
    const relTarget = ctx.rels.get(rId);
    if (!relTarget) continue;
    const normPath = normalizeMediaTarget(relTarget);
    const entry = ctx.media.get(normPath);
    if (!entry) continue;

    const docPr = /<wp:docPr\b[^>]*>/i.exec(drawing)?.[0];
    const alt =
      (docPr && (attr(docPr, 'descr') || attr(docPr, 'title') || attr(docPr, 'name'))) ||
      undefined;

    const extent = /<wp:extent\b[^>]*>/i.exec(drawing)?.[0];
    const cx = extent ? Number(attr(extent, 'cx')) : NaN;
    const cy = extent ? Number(attr(extent, 'cy')) : NaN;
    const width = Number.isFinite(cx) && cx > 0 ? Math.max(1, Math.round(cx / 9525)) : undefined;
    const height = Number.isFinite(cy) && cy > 0 ? Math.max(1, Math.round(cy / 9525)) : undefined;

    images.push({
      type: 'image',
      src: entry.dataUri,
      mediaType: entry.mediaType,
      ...(alt ? { alt } : {}),
      ...(width ? { width } : {}),
      ...(height ? { height } : {}),
    });
  }
  return images;
}

function parseTcProps(tcXml: string): { colspan: number; vMerge?: 'restart' | 'continue' } {
  const tcPr = /<w:tcPr\b[^>]*>[\s\S]*?<\/w:tcPr>/.exec(tcXml)?.[0] ?? '';
  const spanStr =
    /<w:gridSpan\b[^>]*w:val="(\d+)"/i.exec(tcPr)?.[1] ??
    /<w:gridSpan\b[^>]*w:val='(\d+)'/i.exec(tcPr)?.[1];
  const colspan = spanStr ? Math.max(1, Number(spanStr)) : 1;

  const vMergeTag = /<w:vMerge\b([^>]*)>/i.exec(tcPr);
  let vMerge: 'restart' | 'continue' | undefined;
  if (vMergeTag) {
    const val =
      /w:val="([^"]*)"/i.exec(vMergeTag[1])?.[1]?.toLowerCase() ??
      /w:val='([^']*)'/i.exec(vMergeTag[1])?.[1]?.toLowerCase();
    vMerge = val === 'restart' ? 'restart' : 'continue';
  }
  return { colspan, vMerge };
}

function parseCellRich(
  tcXml: string,
  ctx: ParseCtx
): { text: string; runs: InlineRun[]; align?: TextAlign } {
  const textParts: string[] = [];
  const runs: InlineRun[] = [];
  let align: TextAlign | undefined;

  const rest = tcXml.replace(/<w:tcPr\b[^>]*>[\s\S]*?<\/w:tcPr>/, '');
  let i = 0;
  while (i < rest.length) {
    const tblAt = rest.indexOf('<w:tbl', i);
    const pAt = rest.indexOf('<w:p', i);
    if (tblAt < 0 && pAt < 0) break;
    if (tblAt >= 0 && (pAt < 0 || tblAt < pAt)) {
      const after = rest.charAt(tblAt + 6);
      if (after && !/[\s/>]/.test(after)) {
        i = tblAt + 6;
        continue;
      }
      const end = findBalancedEnd(rest, tblAt, 'tbl');
      if (end < 0) {
        i = tblAt + 1;
        continue;
      }
      const nestedTable = parseTable(rest.slice(tblAt, end), ctx);
      const nestedRows = nestedTable.type === 'table' ? nestedTable.rows : [];
      const compact = compactTableText(nestedRows);
      if (compact) {
        if (runs.length) runs.push({ text: '\n' });
        runs.push({ text: compact });
        textParts.push(compact);
      }
      i = end;
    } else {
      const after = rest.charAt(pAt + 4);
      if (after && !/[\s/>]/.test(after)) {
        i = pAt + 4;
        continue;
      }
      const end = findBalancedEnd(rest, pAt, 'p');
      if (end < 0) {
        i = pAt + 1;
        continue;
      }
      const pXml = rest.slice(pAt, end);
      if (!align) align = paragraphAlign(pXml);
      const pRuns = parseParagraphRuns(pXml, ctx.charStyles, ctx.rels);
      const pText = pRuns.map((r) => r.text).join('').replace(/\t/g, ' ').trim();
      if (pText) {
        if (runs.length) runs.push({ text: '\n' });
        runs.push(...pRuns);
        textParts.push(pText);
      }
      i = end;
    }
  }
  return {
    text: textParts.join(' ').trim(),
    runs,
    ...(align ? { align } : {}),
  };
}

function parseTable(tblXml: string, ctx: ParseCtx): ContentBlock {
  const firstRow = tblXml.search(/<w:tr\b/);
  const opening = firstRow < 0 ? tblXml : tblXml.slice(0, firstRow);
  const properties = /<w:tblPr\b[^>]*>([\s\S]*?)<\/w:tblPr>/.exec(opening)?.[1] ?? '';
  const caption = attr(properties.match(/<w:tblCaption\b[^>]*>/)?.[0] ?? '', 'w:val');
  const flatRows: string[][] = [];
  const richRows: TableCell[][] = [];
  let headerRows = 0;
  let stillInHeader = true;

  const activeVMerge = new Map<number, { cell: TableCell; colspan: number }>();

  const inner = tblXml.replace(/^<w:tbl\b[^>]*>/, '').replace(/<\/w:tbl>$/, '');
  let i = 0;
  while (i < inner.length) {
    const trAt = inner.indexOf('<w:tr', i);
    if (trAt < 0) break;
    const after = inner.charAt(trAt + 5);
    if (after && !/[\s/>]/.test(after)) {
      i = trAt + 5;
      continue;
    }
    const trEnd = findBalancedEnd(inner, trAt, 'tr');
    if (trEnd < 0) {
      i = trAt + 1;
      continue;
    }
    const trXml = inner.slice(trAt, trEnd);
    const trPr = /<w:trPr\b[^>]*>[\s\S]*?<\/w:trPr>/.exec(trXml)?.[0] ?? '';
    const isHeaderRow = isOnOffEnabled(trPr, 'tblHeader');
    if (stillInHeader && isHeaderRow) {
      headerRows++;
    } else {
      stillInHeader = false;
    }

    const rowFlat: string[] = [];
    const rowRich: TableCell[] = [];
    let colIdx = 0;
    let j = 0;
    while (j < trXml.length) {
      const tcAt = trXml.indexOf('<w:tc', j);
      if (tcAt < 0) break;
      const afterTc = trXml.charAt(tcAt + 5);
      if (afterTc && !/[\s/>]/.test(afterTc)) {
        j = tcAt + 5;
        continue;
      }
      const tcEnd = findBalancedEnd(trXml, tcAt, 'tc');
      if (tcEnd < 0) {
        j = tcAt + 1;
        continue;
      }
      const tcXml = trXml.slice(tcAt, tcEnd);
      const { colspan, vMerge } = parseTcProps(tcXml);

      if (vMerge === 'continue') {
        const origin = activeVMerge.get(colIdx);
        if (origin) {
          origin.cell.rowspan = (origin.cell.rowspan ?? 1) + 1;
        }
        rowFlat.push('');
        colIdx += colspan;
        j = tcEnd;
        continue;
      }

      const parsed = parseCellRich(tcXml, ctx);
      const cell: TableCell = {
        text: parsed.text,
        ...(parsed.runs.length ? { runs: parsed.runs } : {}),
        ...(colspan > 1 ? { colspan } : {}),
        ...(isHeaderRow ? { isHeader: true } : {}),
        ...(parsed.align ? { align: parsed.align } : {}),
      };

      if (vMerge === 'restart') {
        for (let c = colIdx; c < colIdx + colspan; c++) {
          activeVMerge.set(c, { cell, colspan });
        }
      } else {
        for (let c = colIdx; c < colIdx + colspan; c++) {
          activeVMerge.delete(c);
        }
      }

      rowRich.push(cell);
      rowFlat.push(parsed.text);
      colIdx += colspan;
      j = tcEnd;
    }

    if (rowFlat.length || rowRich.length) {
      flatRows.push(rowFlat);
      richRows.push(rowRich);
    }
    i = trEnd;
  }

  return {
    type: 'table',
    rows: flatRows,
    cells: richRows,
    ...(caption ? { caption } : {}),
    ...(headerRows > 0 ? { headerRows } : {}),
  };
}

type ParseCtx = {
  charStyles: Map<string, CharStyleFlags>;
  numbering: NumberingIndex;
  rels: Map<string, string>;
  media?: Map<string, DocxMediaEntry>;
};

function paraToBlock(paraXml: string, ctx: ParseCtx): ContentBlock | null {
  const codeMeta = codeParagraphMeta(paraXml);
  if (codeMeta.isCode) {
    const text = extractRunTexts(paraXml).replace(/\r\n/g, '\n');
    return {
      type: 'code',
      text,
      ...(codeMeta.language ? { language: codeMeta.language } : {}),
    };
  }

  const runs = parseParagraphRuns(paraXml, ctx.charStyles, ctx.rels);
  const tocLvl = tocLevel(paraXml);
  if (tocLvl != null) {
    const plain = runs
      .map((r) => r.text)
      .join('')
      .split('\t')[0]
      .replace(/\s+/g, ' ')
      .trim();
    if (!plain) return null;
    if (/^TOCHeading$/i.test(paragraphStyleId(paraXml) ?? '')) {
      return { type: 'heading', level: 2, runs: [{ text: plain }] };
    }
    return {
      type: 'list_item',
      level: tocLvl,
      runs: [{ text: plain }],
    };
  }

  const plain = runs.map((r) => r.text).join('').trim();
  if (!plain && !isListItem(paraXml)) return null;

  const align = paragraphAlign(paraXml);
  const layout = align ? { align } : undefined;

  const level = headingLevel(paraXml);
  if (level) {
    return {
      type: 'heading',
      level,
      runs: runs.length ? runs : [{ text: plain }],
      ...(layout ? { layout } : {}),
    };
  }
  if (isListItem(paraXml)) {
    const ordered = paragraphNumbering(paraXml, ctx.numbering)?.ordered;
    return {
      type: 'list_item',
      level: listLevel(paraXml),
      ...(ordered ? { ordered: true } : {}),
      runs: runs.length ? runs : [{ text: plain || ' ' }],
    };
  }
  if (!plain) return null;
  return { type: 'paragraph', runs, ...(layout ? { layout } : {}) };
}

function parseNotesXml(
  xml: string | undefined,
  kind: 'footnote' | 'endnote',
  ctx: ParseCtx
): Array<Extract<ContentBlock, { type: 'footnote_def' }>> {
  if (!xml) return [];
  const tag = kind === 'footnote' ? 'footnote' : 'endnote';
  const prefix = kind === 'footnote' ? 'fn' : 'en';
  const re = new RegExp(
    `<w:${tag}\\b(?![^>]*/>)[^>]*>([\\s\\S]*?)<\\/w:${tag}>`,
    'g'
  );
  const out: Array<Extract<ContentBlock, { type: 'footnote_def' }>> = [];
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml)) !== null) {
    const open = m[0].slice(0, m[0].indexOf('>') + 1);
    const type = attr(open, 'w:type');
    if (type === 'separator' || type === 'continuationSeparator') continue;
    const id = attr(open, 'w:id');
    if (id == null || id === '-1' || id === '0') continue;

    const noteBlocks: ContentBlock[] = [];
    for (const part of iterBodyParts(m[1])) {
      if (part.kind === 'p') {
        const runs = parseParagraphRuns(part.xml, ctx.charStyles, ctx.rels);
        const cleanedText = runs.map((r) => r.text).join('').replace(/\s+/g, ' ').trim();
        if (cleanedText) {
          noteBlocks.push({ type: 'paragraph', runs });
        }
      }
    }
    if (!noteBlocks.length) {
      const fallback = extractRunTexts(m[1]).replace(/\s+/g, ' ').trim();
      if (fallback) noteBlocks.push({ type: 'paragraph', runs: [{ text: fallback }] });
    }
    if (noteBlocks.length) {
      out.push({ type: 'footnote_def', id: `${prefix}${id}`, blocks: noteBlocks });
    }
  }
  return out;
}

export function parseDocxBlocksFromPackage(parts: DocxPackageParts): ContentBlock[] {
  const ctx: ParseCtx = {
    charStyles: parseCharStyles(parts.stylesXml),
    numbering: parseNumbering(parts.numberingXml),
    rels: parseRels(parts.relsXml),
    media: parts.media,
  };

  const body = extractBodyInner(parts.documentXml);
  const blocks: ContentBlock[] = [];
  let dropCapBuf = '';
  let previousCaption: ContentBlock | undefined;
  const activeNumbering = new Map<number, string>();

  for (const part of iterBodyParts(body)) {
    const candidate = previousCaption;
    previousCaption = undefined;
    if (part.kind === 'tbl') {
      dropCapBuf = '';
      activeNumbering.clear();
      const table = parseTable(part.xml, ctx);
      if (table.type === 'table' && table.rows.length) {
        // A Word Caption paragraph matching its own table's native title is
        // the visible form of the same caption, not a second content block.
        if (table.caption && candidate?.type === 'paragraph' &&
            blocks.at(-1) === candidate &&
            candidate.runs.map((r) => r.text).join('').trim() === table.caption.trim()) {
          blocks.pop();
        }
        blocks.push(table);
      }
      continue;
    }

    if (isDropCap(part.xml)) {
      const letter = extractRunTexts(part.xml).trim();
      dropCapBuf += letter;
      continue;
    }

    if (hasPageBreakBefore(part.xml)) {
      blocks.push({ type: 'page_break' });
    }

    const images = parseParagraphImages(part.xml, ctx);
    const block = paraToBlock(part.xml, ctx);

    if (!block) {
      if (images.length) {
        blocks.push(...images);
      } else if (hasInlinePageBreak(part.xml)) {
        blocks.push({ type: 'page_break' });
      }
      continue;
    }

    let next: ContentBlock = block;
    if (dropCapBuf && (block.type === 'paragraph' || block.type === 'list_item')) {
      const runs = [...block.runs];
      if (runs.length) {
        runs[0] = { ...runs[0], text: dropCapBuf + runs[0].text };
      } else {
        runs.push({ text: dropCapBuf });
      }
      dropCapBuf = '';
      next = { ...block, runs };
    } else {
      dropCapBuf = '';
    }

    if (next.type === 'list_item') {
      const number = paragraphNumbering(part.xml, ctx.numbering);
      const previous = activeNumbering.get(next.level);
      for (const activeDepth of activeNumbering.keys()) {
        if (activeDepth > next.level) activeNumbering.delete(activeDepth);
      }
      if (number?.ordered) {
        if (number.id !== previous && (number.start !== 1 || previous !== undefined)) {
          next = { ...next, start: number.start };
        }
        activeNumbering.set(next.level, number.id);
      } else {
        activeNumbering.delete(next.level);
      }
    } else {
      activeNumbering.clear();
    }

    if (
      isQuoteParagraph(part.xml) &&
      (next.type === 'paragraph' || next.type === 'heading')
    ) {
      blocks.push({ type: 'blockquote', blocks: [next] });
    } else {
      blocks.push(next);
      if (next.type === 'paragraph' && !images.length &&
          /^Caption$/i.test(paragraphStyleId(part.xml) ?? '')) {
        previousCaption = next;
      }
    }

    if (images.length) {
      blocks.push(...images);
    }
    if (hasInlinePageBreak(part.xml)) {
      blocks.push({ type: 'page_break' });
    }
  }

  const footnotes = parseNotesXml(parts.footnotesXml, 'footnote', ctx);
  const endnotes = parseNotesXml(parts.endnotesXml, 'endnote', ctx);
  if (footnotes.length) blocks.push(...footnotes);
  if (endnotes.length) blocks.push(...endnotes);

  return coalesceAdjacentBlockquotes(blocks);
}

export function parseDocxBlocksFromXml(xml: string): ContentBlock[] {
  return parseDocxBlocksFromPackage({ documentXml: xml });
}

export function docxStructuredFromPackage(parts: DocxPackageParts): DocxStructured {
  const blocks = parseDocxBlocksFromPackage(parts);
  return {
    format: 'docx',
    blocks,
    paragraphs: flattenBlocksToParagraphs(blocks),
  };
}

export function docxStructuredFromXml(xml: string): DocxStructured {
  return docxStructuredFromPackage({ documentXml: xml });
}

export async function docxStructuredFromZip(zip: JSZip): Promise<DocxStructured> {
  const docFile = zip.file('word/document.xml');
  if (!docFile) {
    throw new DocumentError('PARSE_FAILED', 'Invalid docx: missing word/document.xml');
  }
  const documentXml = await docFile.async('string');
  const load = async (path: string) => {
    const f = zip.file(path);
    return f ? f.async('string') : undefined;
  };

  const media = new Map<string, DocxMediaEntry>();
  const mediaEntries = Object.keys(zip.files).filter(
    (p) => /^word\/media\/[^/]+$/i.test(p) && !zip.files[p].dir
  );
  for (const mediaPath of mediaEntries) {
    const ext = mediaPath.split('.').pop()?.toLowerCase() ?? '';
    const mediaType = MEDIA_MIME_BY_EXT[ext];
    if (!mediaType) continue;
    const f = zip.file(mediaPath);
    if (!f) continue;
    const b64 = await f.async('base64');
    media.set(mediaPath, {
      mediaType,
      dataUri: `data:${mediaType};base64,${b64}`,
    });
  }

  return docxStructuredFromPackage({
    documentXml,
    stylesXml: await load('word/styles.xml'),
    numberingXml: await load('word/numbering.xml'),
    relsXml: await load('word/_rels/document.xml.rels'),
    footnotesXml: await load('word/footnotes.xml'),
    endnotesXml: await load('word/endnotes.xml'),
    media,
  });
}
