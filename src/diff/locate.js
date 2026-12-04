/** Index of the chunk that owns `blockId` on `side`, or -1 when the paragraph has no diff. */
export function findChunkIndexByBlockId(
  chunks,
  side,
  blockId,
) {
  return chunks.findIndex((chunk) => chunk[side]?.blockId === blockId);
}
