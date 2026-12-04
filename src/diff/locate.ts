import type { DiffChunk } from './types';

export type Side = 'left' | 'right';

/** Index of the chunk that owns `blockId` on `side`, or -1 when the paragraph has no diff. */
export function findChunkIndexByBlockId(
  chunks: readonly DiffChunk[],
  side: Side,
  blockId: string,
): number {
  return chunks.findIndex((chunk) => chunk[side]?.blockId === blockId);
}
