import { findInsertAnchor } from '../diff/accept';
import type { Side } from '../diff/locate';
import type { ChunkKind, DiffChunk } from '../diff/types';
import { storyKindOf } from '../docx/body';
import type { I18nKey, Translate } from '../i18n';
import type { AppState } from './state';

const KIND_KEY: Record<ChunkKind, I18nKey> = {
  modified: 'kind.modified',
  added: 'kind.added',
  deleted: 'kind.deleted',
};

export function snippet(text: string | undefined, t: Translate): string {
  if (!text) return t('detail.empty');
  const flat = text.replace(/\s+/g, ' ').trim();
  if (flat.length === 0) return t('detail.empty');
  return flat.length > 90 ? `${flat.slice(0, 90)}…` : flat;
}

export function activeChunk(current: AppState): DiffChunk | null {
  const result = current.diff;
  const id = current.activeId;
  if (!result || !id) return null;
  return result.chunks.find((chunk) => chunk.id === id) ?? null;
}

export function activeIndex(current: AppState): number {
  const result = current.diff;
  const id = current.activeId;
  if (!result || !id) return -1;
  return result.chunks.findIndex((chunk) => chunk.id === id);
}

export function chunkStoryOf(chunk: DiffChunk): ReturnType<typeof storyKindOf> {
  return storyKindOf(chunk.left?.blockId ?? chunk.right?.blockId ?? '');
}

export function activeLabel(current: AppState, t: Translate): string | null {
  const chunk = activeChunk(current);
  if (!chunk) return null;
  const story = chunkStoryOf(chunk);
  return (
    t(KIND_KEY[chunk.kind]) +
    (story === 'header' ? ` · ${t('scope.header')}` : '') +
    (story === 'footer' ? ` · ${t('scope.footer')}` : '') +
    (chunk.sensitiveOnly ? ` · ${t('detail.sensitive')}` : '') +
    (chunk.formatChanged ? ` · ${t('detail.formatTag')}` : '')
  );
}

export function nearestRightBlockId(
  chunks: readonly DiffChunk[],
  index: number,
): string | null {
  for (let i = index; i >= 0; i -= 1) {
    if (chunks[i].right) return chunks[i].right!.blockId;
  }
  for (let i = index + 1; i < chunks.length; i += 1) {
    if (chunks[i].right) return chunks[i].right!.blockId;
  }
  return null;
}

/** The paragraph a side should scroll to for a chunk; added chunks use the insert anchor. */
export function anchorBlockId(
  chunks: readonly DiffChunk[],
  index: number,
  side: Side,
): string | null {
  const chunk = chunks[index];
  if (side === 'left') {
    if (chunk.left) return chunk.left.blockId;
    const anchor = findInsertAnchor(chunks, index);
    return anchor.afterBlockId ?? anchor.beforeBlockId;
  }
  return chunk.right?.blockId ?? nearestRightBlockId(chunks, index);
}
