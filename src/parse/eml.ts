import { DocumentError } from '../utils/errors.js';

const MAX_DEPTH = 20;
const MAX_PARTS = 1000;
const MAX_HEADER_BYTES = 64 * 1024;

export interface EmlAttachment {
  filename?: string;
  contentType: string;
  contentId?: string;
  size: number;
  /** Present only when extractAttachments is true. Never written to disk. */
  contentBase64?: string;
}

export interface EmlMessage {
  subject?: string;
  from?: string;
  to?: string;
  cc?: string;
  date?: string;
  messageId?: string;
  text?: string;
  html?: string;
  attachments: EmlAttachment[];
}

type Headers = Map<string, string>;
type Bodies = { text?: string; html?: string };

function readHeaders(raw: string): { headers: Headers; body: string } {
  const empty = /^\r?\n/.exec(raw);
  if (empty) return { headers: new Map(), body: raw.slice(empty[0].length) };
  const match = /\r?\n\r?\n/.exec(raw);
  if (!match && raw.length > MAX_HEADER_BYTES) {
    throw new DocumentError('PARSE_FAILED', 'EML header exceeds maximum size');
  }
  const header = match ? raw.slice(0, match.index) : raw;
  if (header.length > MAX_HEADER_BYTES) {
    throw new DocumentError('PARSE_FAILED', 'EML header exceeds maximum size');
  }
  const headers: Headers = new Map();
  for (const line of header.replace(/\r?\n[ \t]+/g, ' ').split(/\r?\n/)) {
    const field = /^([!-9;-~]+):[ \t]*(.*)$/.exec(line);
    if (!field) continue;
    const name = field[1].toLowerCase();
    headers.set(name, headers.has(name) && /^(to|cc)$/.test(name)
      ? headers.get(name) + ', ' + field[2].trim()
      : headers.get(name) ?? field[2].trim());
  }
  return { headers, body: match ? raw.slice(match.index + match[0].length) : '' };
}

function mediaHeader(raw: string): { value: string; params: Map<string, string> } {
  const semi = raw.indexOf(';');
  const value = (semi === -1 ? raw : raw.slice(0, semi)).trim().toLowerCase();
  const params = new Map<string, string>();
  if (semi !== -1) {
    for (const m of raw.slice(semi).matchAll(/;\s*([^=;\s]+)\s*=\s*(?:"((?:\\.|[^"\\])*)"|([^;]*))/g)) {
      params.set(m[1].toLowerCase(), m[2] == null ? m[3].trim() : m[2].replace(/\\(.)/g, '$1'));
    }
  }
  return { value, params };
}

function percentBytes(value: string): Buffer {
  return Buffer.from(value.replace(/%([0-9a-f]{2})/gi, (_, hex: string) =>
    String.fromCharCode(parseInt(hex, 16))), 'latin1');
}

function extendedParam(params: Map<string, string>, name: string): string | undefined {
  const single = params.get(name + '*');
  const first = single ?? params.get(name + '*0*') ?? params.get(name + '*0');
  if (first === undefined) return params.get(name);
  const marker = /^([^']*)'[^']*'(.*)$/.exec(first);
  const segments = [marker ? percentBytes(marker[2]) : Buffer.from(first, 'latin1')];
  if (single === undefined) {
    for (let i = 1; i < params.size; i++) {
      const encoded = params.get(name + '*' + i + '*');
      const plain = params.get(name + '*' + i);
      if (encoded === undefined && plain === undefined) break;
      segments.push(encoded === undefined ? Buffer.from(plain!, 'latin1') : percentBytes(encoded));
    }
  }
  return decodeText(Buffer.concat(segments), marker?.[1]);
}

function decodeText(data: Buffer, charset?: string): string {
  try {
    return new TextDecoder(charset || 'utf-8').decode(data);
  } catch {
    return data.toString('utf8');
  }
}

function quotedPrintable(value: string): Buffer {
  return Buffer.from(value.replace(/=\r?\n/g, '').replace(/=([0-9a-f]{2})/gi,
    (_, hex: string) => String.fromCharCode(parseInt(hex, 16))), 'latin1');
}

function headerText(value?: string): string | undefined {
  return value?.replace(/(\?=)[ \t]+(?==\?)/g, '$1')
    .replace(/=\?([^?\s]+)\?([bq])\?([^?]*)\?=/gi, (_all, charset: string, method: string, data: string) =>
      decodeText(method.toLowerCase() === 'b' ? Buffer.from(data, 'base64')
        : quotedPrintable(data.replace(/_/g, ' ')), charset.split('*')[0]));
}

function transferBytes(body: string, encoding?: string): Buffer {
  switch (encoding?.trim().toLowerCase()) {
    case 'base64': return Buffer.from(body, 'base64');
    case 'quoted-printable': return quotedPrintable(body);
    default: return Buffer.from(body, 'latin1');
  }
}

function multipart(body: string, boundary: string): string[] {
  if (!boundary || boundary.length > 70 || /[\r\n]/.test(boundary)) {
    throw new DocumentError('PARSE_FAILED', 'Invalid EML multipart boundary');
  }
  const line = new RegExp('^--' + boundary.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    + '(--)?[ \\t]*(?:\\r?\\n|$)', 'gm');
  const parts: string[] = [];
  let previous: number | undefined;
  let closed = false;
  for (let m = line.exec(body); m; m = line.exec(body)) {
    if (previous !== undefined) {
      parts.push(body.slice(previous, m.index).replace(/\r?\n$/, ''));
      if (parts.length > MAX_PARTS) throw new DocumentError('PARSE_FAILED', 'EML has too many MIME parts');
    }
    if (m[1]) { closed = true; break; }
    previous = line.lastIndex;
  }
  if (!closed || previous === undefined) {
    throw new DocumentError('PARSE_FAILED', 'EML multipart boundary is incomplete');
  }
  return parts;
}

function readBody(
  entity: ReturnType<typeof readHeaders>,
  depth: number,
  state: { parts: number; attachments: EmlAttachment[]; extract: boolean }
): Bodies {
  if (depth > MAX_DEPTH || ++state.parts > MAX_PARTS) {
    throw new DocumentError('PARSE_FAILED', 'EML MIME nesting or part count exceeds limit');
  }
  const { headers, body } = entity;
  const type = mediaHeader(headers.get('content-type') ?? 'text/plain');
  const disp = mediaHeader(headers.get('content-disposition') ?? '');
  const contentId = headers.get('content-id')?.replace(/^<|>$/g, '');
  const filename = headerText(extendedParam(disp.params, 'filename') ?? extendedParam(type.params, 'name'));
  if (disp.value === 'attachment' || filename ||
      (!type.value.startsWith('multipart/') && !['text/plain', 'text/html'].includes(type.value))) {
    const data = transferBytes(body, headers.get('content-transfer-encoding'));
    state.attachments.push({
      filename, contentType: type.value, contentId, size: data.length,
      ...(state.extract ? { contentBase64: data.toString('base64') } : {}),
    });
    return {};
  }
  if (type.value.startsWith('multipart/')) {
    const entities = multipart(body, type.params.get('boundary') ?? '').map(readHeaders);
    const bodies = entities.map((part) => readBody(part, depth + 1, state));
    if (type.value === 'multipart/related') {
      const start = type.params.get('start')?.replace(/^<|>$/g, '');
      const root = start ? entities.findIndex((p) => p.headers.get('content-id')?.replace(/^<|>$/g, '') === start) : 0;
      return bodies[Math.max(0, root)] ?? {};
    }
    if (type.value === 'multipart/alternative') {
      return {
        text: bodies.slice().reverse().find((part) => part.text !== undefined)?.text,
        html: bodies.slice().reverse().find((part) => part.html !== undefined)?.html,
      };
    }
    const text = bodies.flatMap((part) => part.text == null ? [] : [part.text]);
    const html = bodies.flatMap((part) => part.html == null ? [] : [part.html]);
    return { text: text.length ? text.join('\n\n') : undefined, html: html.length ? html.join('\n\n') : undefined };
  }
  const decoded = decodeText(transferBytes(body, headers.get('content-transfer-encoding')), type.params.get('charset'));
  return type.value === 'text/html' ? { html: decoded } : { text: decoded };
}

/** Decode common RFC 5322/MIME messages as data; never follows links or opens attachments. */
export function parseEml(input: Buffer, extractAttachments = false): EmlMessage {
  // Latin-1 is a byte-preserving view; charset decoding happens per MIME part.
  const entity = readHeaders(input.toString('latin1'));
  if (entity.headers.size === 0) throw new DocumentError('PARSE_FAILED', 'EML message has no headers');
  const state = { parts: 0, attachments: [] as EmlAttachment[], extract: extractAttachments };
  const bodies = readBody(entity, 0, state);
  const h = (name: string) => {
    const value = entity.headers.get(name);
    return value == null ? undefined : headerText(decodeText(Buffer.from(value, 'latin1')));
  };
  return {
    subject: h('subject'), from: h('from'), to: h('to'), cc: h('cc'),
    date: h('date'), messageId: h('message-id'), ...bodies, attachments: state.attachments,
  };
}
