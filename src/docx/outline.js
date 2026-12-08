import { readParagraphFormats } from './format.js';

const HEADING_STYLE = /^(Heading|标题)\d*$/;

/**
 * Builds a navigation outline from a document's bytes by identifying heading paragraphs
 * (a `w:pStyle` matching `HeadingN`/`标题N`, or an explicit `w:outlineLvl`). Returns the
 * headings in document order with a 1-based level for indentation.
 */
export function buildOutline(bytes) {
  const formats = readParagraphFormats(bytes);
  const outline = [];
  for (const entry of formats.values()) {
    const level = headingLevel(entry);
    if (level === null) continue;
    const text = (entry.text ?? '').trim();
    if (!text) continue;
    outline.push({ level, text, blockId: entry.blockId });
  }
  return { ok: true, outline };
}

function headingLevel(entry) {
  // Explicit outline level wins when present.
  if (entry.outlineLvl !== null && entry.outlineLvl !== undefined) {
    return Math.min(Math.max(entry.outlineLvl + 1, 1), 9);
  }
  const styleId = entry.styleId ?? '';
  const match = HEADING_STYLE.exec(styleId);
  if (!match) return null;
  const digits = match[0].replace(/^(Heading|标题)/, '');
  const level = digits ? Number(digits) : 1;
  return Math.min(Math.max(level, 1), 9);
}