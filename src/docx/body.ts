export const BODY_PREFIX = '/word/document.xml#';

export function isBodyBlockId(blockId: string): boolean {
  return blockId.startsWith(BODY_PREFIX);
}
