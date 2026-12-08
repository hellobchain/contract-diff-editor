import { readParagraphs } from './paragraphs.js';

/**
 * Extracts plain text from a document's bytes. Body paragraphs come first, then header /
 * footer / footnote / endnote stories in document order. Paragraphs within a story are
 * joined with newlines; stories are separated by a blank line.
 */
export function extractText(bytes) {
  const result = readParagraphs(bytes);
  if (!result.ok) return '';
  const groups = new Map();
  for (const para of result.paragraphs) {
    const part = para.blockId.slice(0, para.blockId.indexOf('#'));
    if (!groups.has(part)) groups.set(part, []);
    groups.get(part).push(para.text);
  }
  const lines = [];
  for (const paragraphs of groups.values()) {
    if (lines.length > 0) lines.push('');
    lines.push(...paragraphs);
  }
  return lines.join('\n');
}