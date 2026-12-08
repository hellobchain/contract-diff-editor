export const BODY_PREFIX = '/word/document.xml#';

const HEADER_PART = /^\/word\/header\d+\.xml#/;
const FOOTER_PART = /^\/word\/footer\d+\.xml#/;
const FOOTNOTE_PART = /^\/word\/footnotes\.xml#/;
const ENDNOTE_PART = /^\/word\/endnotes\.xml#/;

export function isBodyBlockId(blockId) {
  return blockId.startsWith(BODY_PREFIX);
}

export function storyKindOf(blockId) {
  if (isBodyBlockId(blockId)) return 'body';
  if (HEADER_PART.test(blockId)) return 'header';
  if (FOOTER_PART.test(blockId)) return 'footer';
  if (FOOTNOTE_PART.test(blockId)) return 'footnote';
  if (ENDNOTE_PART.test(blockId)) return 'endnote';
  return 'other';
}

export function isComparableBlockId(blockId, includeHeadersFooters) {
  const kind = storyKindOf(blockId);
  return (
    kind === 'body' ||
    (includeHeadersFooters &&
      (kind === 'header' || kind === 'footer' || kind === 'footnote' || kind === 'endnote'))
  );
}
