export const BODY_PREFIX = '/word/document.xml#';

export type StoryKind = 'body' | 'header' | 'footer' | 'other';

const HEADER_PART = /^\/word\/header\d+\.xml#/;
const FOOTER_PART = /^\/word\/footer\d+\.xml#/;

export function isBodyBlockId(blockId: string): boolean {
  return blockId.startsWith(BODY_PREFIX);
}

export function storyKindOf(blockId: string): StoryKind {
  if (isBodyBlockId(blockId)) return 'body';
  if (HEADER_PART.test(blockId)) return 'header';
  if (FOOTER_PART.test(blockId)) return 'footer';
  return 'other';
}

export function isComparableBlockId(blockId: string, includeHeadersFooters: boolean): boolean {
  const kind = storyKindOf(blockId);
  return kind === 'body' || (includeHeadersFooters && (kind === 'header' || kind === 'footer'));
}
