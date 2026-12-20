import path from 'node:path';
import type { ExtractedImage } from '../types.js';
import { DocumentError } from '../utils/errors.js';
import { DEFAULT_LIMITS, type ResourceLimits } from '../utils/limits.js';
import { loadZipBuffer } from '../utils/zip.js';
import type { EmlAttachment } from './eml.js';

const EXT_MIME: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.bmp': 'image/bmp',
  '.svg': 'image/svg+xml',
  '.tif': 'image/tiff',
  '.tiff': 'image/tiff',
  '.emf': 'image/emf',
  '.wmf': 'image/wmf',
};

function mediaTypeFromPath(filePath: string): string {
  const ext = path.extname(filePath).toLowerCase();
  return EXT_MIME[ext] ?? 'application/octet-stream';
}

function makeExtractedImage(init: {
  id: string;
  mediaType: string;
  data: Uint8Array;
  alt?: string;
  width?: number;
  height?: number;
  source?: string;
}): ExtractedImage {
  const base64 = Buffer.from(
    init.data.buffer,
    init.data.byteOffset,
    init.data.byteLength
  ).toString('base64');
  return {
    id: init.id,
    mediaType: init.mediaType,
    ...(init.alt ? { alt: init.alt } : {}),
    ...(init.width !== undefined ? { width: init.width } : {}),
    ...(init.height !== undefined ? { height: init.height } : {}),
    data: init.data,
    base64,
    dataUri: `data:${init.mediaType};base64,${base64}`,
    byteLength: init.data.byteLength,
    ...(init.source ? { source: init.source } : {}),
  };
}

function assertImageBudget(totalBytes: number, maxBytes: number): void {
  if (totalBytes > maxBytes) {
    throw new DocumentError(
      'PARSE_FAILED',
      `Extracted images exceed maximum size (${totalBytes} > ${maxBytes} bytes)`
    );
  }
}

/** Extract embedded images from `word/media/*` inside a DOCX ZIP archive. */
export async function extractDocxImages(
  buf: Buffer,
  limits: ResourceLimits = DEFAULT_LIMITS
): Promise<ExtractedImage[]> {
  const zip = await loadZipBuffer(buf, limits);
  const mediaEntries = Object.keys(zip.files)
    .filter((name) => /^word\/media\//i.test(name) && !zip.files[name].dir)
    .sort();
  if (mediaEntries.length === 0) return [];

  // Map target path (e.g. media/image1.png) -> relationship id when available
  const targetToRel = new Map<string, string>();
  const relsFile = zip.file('word/_rels/document.xml.rels');
  if (relsFile) {
    const relsXml = await relsFile.async('string');
    for (const m of relsXml.matchAll(/<Relationship\b[^>]*>/gi)) {
      const tag = m[0];
      const id = /\bId="([^"]+)"/i.exec(tag)?.[1];
      const target = /\bTarget="([^"]+)"/i.exec(tag)?.[1];
      if (id && target) {
        const normalized = target.replace(/^\.?\//, '').replace(/^word\//i, '');
        targetToRel.set(normalized.toLowerCase(), id);
      }
    }
  }

  const images: ExtractedImage[] = [];
  let totalBytes = 0;
  for (let i = 0; i < mediaEntries.length; i++) {
    const entryName = mediaEntries[i];
    const file = zip.file(entryName);
    if (!file) continue;
    const raw = await file.async('uint8array');
    totalBytes += raw.byteLength;
    assertImageBudget(totalBytes, limits.maxFileBytes);
    const relTarget = entryName.replace(/^word\//i, '').toLowerCase();
    const id = targetToRel.get(relTarget) ?? `image-${i + 1}`;
    images.push(
      makeExtractedImage({
        id,
        mediaType: mediaTypeFromPath(entryName),
        data: raw,
        source: entryName,
      })
    );
  }
  return images;
}

function parseDimAttr(tag: string, name: string): number | undefined {
  const m = new RegExp(`\\b${name}\\s*=\\s*(?:"(\\d+)"|'(\\d+)'|(\\d+))`, 'i').exec(tag);
  const raw = m?.[1] ?? m?.[2] ?? m?.[3];
  if (!raw) return undefined;
  const n = Number(raw);
  return Number.isFinite(n) && n > 0 ? n : undefined;
}

/** Extract inline `data:image/...` images from HTML `<img>` tags. */
export function extractHtmlImages(
  html: string,
  limits: ResourceLimits = DEFAULT_LIMITS
): ExtractedImage[] {
  const images: ExtractedImage[] = [];
  let totalBytes = 0;
  let idx = 0;

  for (const m of html.matchAll(/<img\b[^>]*>/gi)) {
    const tag = m[0];
    const srcMatch = /\bsrc\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(tag);
    const src = (srcMatch?.[1] ?? srcMatch?.[2] ?? '').trim();
    if (!src.toLowerCase().startsWith('data:image/')) continue;

    const dataMatch = /^data:(image\/[a-z0-9.+-]+)(;base64)?,([\s\S]*)$/i.exec(src);
    if (!dataMatch) continue;
    const mediaType = dataMatch[1].toLowerCase();
    const isBase64 = Boolean(dataMatch[2]);
    const payload = dataMatch[3];

    let buf: Buffer;
    if (isBase64) {
      buf = Buffer.from(payload.replace(/\s+/g, ''), 'base64');
    } else {
      try {
        buf = Buffer.from(decodeURIComponent(payload), 'utf8');
      } catch {
        buf = Buffer.from(payload, 'utf8');
      }
    }

    totalBytes += buf.byteLength;
    assertImageBudget(totalBytes, limits.maxFileBytes);
    idx++;

    const altMatch = /\balt\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(tag);
    const alt = altMatch?.[1] ?? altMatch?.[2];
    const width = parseDimAttr(tag, 'width');
    const height = parseDimAttr(tag, 'height');

    images.push(
      makeExtractedImage({
        id: `img-${idx}`,
        mediaType,
        data: new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength),
        alt: alt || undefined,
        width,
        height,
        source: 'inline-data-uri',
      })
    );
  }
  return images;
}

/** Extract inline or attached `image/*` parts from parsed EML attachments. */
export function extractEmlImages(
  attachments: readonly EmlAttachment[],
  limits: ResourceLimits = DEFAULT_LIMITS
): ExtractedImage[] {
  const images: ExtractedImage[] = [];
  let totalBytes = 0;
  let idx = 0;

  for (const att of attachments) {
    if (!att.contentType.toLowerCase().startsWith('image/')) continue;
    if (!att.contentBase64) continue;
    const buf = Buffer.from(att.contentBase64, 'base64');
    totalBytes += buf.byteLength;
    assertImageBudget(totalBytes, limits.maxFileBytes);
    idx++;
    images.push(
      makeExtractedImage({
        id: att.contentId ?? `eml-img-${idx}`,
        mediaType: att.contentType.toLowerCase(),
        data: new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength),
        alt: att.filename,
        source: att.filename ?? (att.contentId ? `cid:${att.contentId}` : undefined),
      })
    );
  }
  return images;
}
