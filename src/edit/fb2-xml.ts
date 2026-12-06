import { readFile } from 'node:fs/promises';
import { DocumentError } from '../utils/errors.js';
import { decodeXmlEntities, escapeXml } from '../utils/xml.js';
import { writeFileAtomic } from '../utils/paths.js';
import { scanXml, xmlElementRanges, type XmlElementRange } from './xml-scan.js';
import { replaceVisibleTokenText, type VisibleTextToken } from './text-selection.js';

const TEXT_ELEMENTS = new Set(['p', 'subtitle', 'v', 'text-author', 'book-title']);

function innermost(ranges: XmlElementRange[]): XmlElementRange[] {
  return ranges.filter(
    (range) =>
      !ranges.some(
        (other) => other !== range && other.start > range.start && other.end < range.end
      )
  );
}

function replaceElement(xml: string, oldString: string, newString: string): { xml: string; count: number } {
  const tokens: VisibleTextToken[] = [];
  for (const piece of scanXml(xml)) {
    if (piece.kind === 'text' && piece.raw) {
      tokens.push({
        start: piece.start,
        end: piece.end,
        decoded: decodeXmlEntities(piece.raw),
      });
    }
  }
  if (!tokens.length) return { xml, count: 0 };
  const result = replaceVisibleTokenText(tokens, oldString, newString, true);
  if (!result.count) return { xml, count: 0 };
  let next = xml;
  for (let index = tokens.length - 1; index >= 0; index--) {
    if (result.texts[index] === tokens[index].decoded) continue;
    next =
      next.slice(0, tokens[index].start) +
      escapeXml(result.texts[index]) +
      next.slice(tokens[index].end);
  }
  return { xml: next, count: result.count };
}

function hasOwnTitle(xml: string, section: XmlElementRange): boolean {
  const inner = xml.slice(section.start, section.end);
  const body = inner.slice(inner.indexOf('>') + 1);
  const titleAt = body.search(/<title\b/i);
  if (titleAt < 0) return false;
  const nestedAt = body.search(/<section\b/i);
  return nestedAt < 0 || titleAt < nestedAt;
}

/** Top-level titled sections, in the same order as structured `chapters`. */
function topLevelSections(xml: string): XmlElementRange[] {
  const sections = xmlElementRanges(xml, new Set(['section']));
  return sections.filter(
    (section) =>
      hasOwnTitle(xml, section) &&
      !sections.some(
        (other) => other !== section && other.start < section.start && other.end > section.end
      )
  );
}

/**
 * Replace visible FB2 text in place. Binaries stay untouched.
 * `section` limits the replace to one top-level section (1-based).
 */
export async function editFb2Text(
  filePath: string,
  oldString: string,
  newString: string,
  replaceAll = false,
  section?: number
): Promise<{ message: string; changes: number }> {
  if (!oldString) {
    throw new DocumentError('INVALID_ARGUMENT', 'oldString cannot be empty');
  }
  const xml = await readFile(filePath, 'utf8');
  let ranges = innermost(xmlElementRanges(xml, TEXT_ELEMENTS));
  if (section != null) {
    const sections = topLevelSections(xml);
    if (!Number.isInteger(section) || section < 1 || section > sections.length) {
      throw new DocumentError(
        'INVALID_ARGUMENT',
        `Section must be between 1 and ${sections.length}`
      );
    }
    const chosen = sections[section - 1];
    ranges = ranges.filter((range) => range.start >= chosen.start && range.end <= chosen.end);
  }
  let total = 0;
  const edits: Array<{ start: number; end: number; xml: string }> = [];
  for (const range of ranges) {
    const result = replaceElement(xml.slice(range.start, range.end), oldString, newString);
    total += result.count;
    if (result.count) edits.push({ start: range.start, end: range.end, xml: result.xml });
  }
  if (total === 0) {
    throw new DocumentError(
      'EDIT_TARGET_NOT_FOUND',
      'Text not found in FB2. Re-read with output:"structured" and refine oldString or section.'
    );
  }
  if (total > 1 && !replaceAll) {
    throw new DocumentError(
      'MULTIPLE_MATCHES',
      `Found ${total} matches. Narrow oldString, set section, or set replaceAll: true.`
    );
  }
  let next = xml;
  for (let index = edits.length - 1; index >= 0; index--) {
    const edit = edits[index];
    next = next.slice(0, edit.start) + edit.xml + next.slice(edit.end);
  }
  await writeFileAtomic(filePath, next);
  return {
    message: `Replaced ${total} occurrence(s) in FB2: ${filePath}`,
    changes: total,
  };
}
