import type { Editor } from '@docx-editor.dev/core';
import type { HighlightRange } from '@docx-editor.dev/core';
import type { DiffChunk, DiffResult, TextRange } from './types';

const COLORS = {
  blockLightDel: 'rgba(220, 38, 38, 0.08)',
  blockStrongDel: 'rgba(220, 38, 38, 0.16)',
  blockLightAdd: 'rgba(22, 163, 74, 0.08)',
  blockStrongAdd: 'rgba(22, 163, 74, 0.16)',
  inlineDel: 'rgba(220, 38, 38, 0.32)',
  inlineAdd: 'rgba(22, 163, 74, 0.30)',
  format: 'rgba(37, 99, 235, 0.20)',
  sensitive: 'rgba(245, 158, 11, 0.45)',
  focus: 'rgba(37, 99, 235, 0.28)',
};

const SETS = {
  blockLightDel: 'diff-blk-del',
  blockStrongDel: 'diff-blk-del-strong',
  blockLightAdd: 'diff-blk-add',
  blockStrongAdd: 'diff-blk-add-strong',
  inlineDel: 'diff-inl-del',
  inlineAdd: 'diff-inl-add',
  format: 'diff-format',
  sensitive: 'diff-sens',
  focus: 'diff-focus',
};

interface Sets {
  blockLight: HighlightRange[];
  blockStrong: HighlightRange[];
  inline: HighlightRange[];
  format: HighlightRange[];
  sensitive: HighlightRange[];
  focus: HighlightRange[];
}

const emptySets = (): Sets => ({
  blockLight: [],
  blockStrong: [],
  inline: [],
  format: [],
  sensitive: [],
  focus: [],
});

function rangeOf(
  blockId: string,
  text: string,
  range: TextRange,
  description?: string,
): HighlightRange | null {
  if (range.length <= 0 || range.start < 0) return null;
  const slice = text.slice(range.start, range.start + range.length);
  if (slice.length === 0) return null;
  return {
    blockId,
    start: range.start,
    length: range.length,
    expectedText: slice,
    description,
  };
}

function fullRange(blockId: string, text: string): HighlightRange | null {
  if (text.length === 0) return null;
  return { blockId, start: 0, length: text.length, expectedText: text };
}

function collectSide(
  sets: Sets,
  chunk: DiffChunk,
  side: 'left' | 'right',
  active: boolean,
): void {
  const para = side === 'left' ? chunk.left : chunk.right;
  if (!para) return;
  const text = para.text;
  const ranges = side === 'left' ? chunk.leftRanges : chunk.rightRanges;
  const sensitive = side === 'left' ? chunk.leftSensitive : chunk.rightSensitive;
  const isAddition = chunk.kind === 'added';
  const isDeletion = chunk.kind === 'deleted';

  if (text.length > 0) {
    if (isDeletion && side === 'left') {
      const full = fullRange(para.blockId, text);
      if (full) sets.blockStrong.push(full);
    } else if (isAddition && side === 'right') {
      const full = fullRange(para.blockId, text);
      if (full) sets.blockStrong.push(full);
    } else if (chunk.kind === 'modified') {
      const full = fullRange(para.blockId, text);
      if (full) sets.blockLight.push(full);
    }
  }

  for (const range of ranges) {
    const marked = rangeOf(para.blockId, text, range);
    if (marked) sets.inline.push(marked);
  }

  for (const mark of sensitive) {
    const marked = rangeOf(para.blockId, text, mark, '敏感字段变更');
    if (marked) sets.sensitive.push(marked);
  }

  if (chunk.formatChanged) {
    const full = fullRange(para.blockId, text);
    if (full) {
      sets.format.push({
        ...full,
        description: chunk.formatSummary ? `格式变更：${chunk.formatSummary}` : '格式变更',
      });
    }
  }

  if (active) {
    const full = fullRange(para.blockId, text);
    if (full) sets.focus.push(full);
  }
}

function applySets(editor: Editor, sets: Sets, additions: boolean): void {
  const blockLight = additions ? SETS.blockLightAdd : SETS.blockLightDel;
  const blockStrong = additions ? SETS.blockStrongAdd : SETS.blockStrongDel;
  const inline = additions ? SETS.inlineAdd : SETS.inlineDel;
  editor.setHighlights(blockLight, sets.blockLight, {
    color: additions ? COLORS.blockLightAdd : COLORS.blockLightDel,
    priority: 20,
  });
  editor.setHighlights(blockStrong, sets.blockStrong, {
    color: additions ? COLORS.blockStrongAdd : COLORS.blockStrongDel,
    priority: 25,
  });
  editor.setHighlights(inline, sets.inline, {
    color: additions ? COLORS.inlineAdd : COLORS.inlineDel,
    priority: 40,
    className: additions ? 'cd-diff-inline-add' : 'cd-diff-inline-del',
  });
  editor.setHighlights(SETS.format, sets.format, {
    color: COLORS.format,
    priority: 60,
    className: 'cd-diff-format',
  });
  editor.setHighlights(SETS.sensitive, sets.sensitive, {
    color: COLORS.sensitive,
    priority: 70,
    className: 'cd-diff-sensitive',
  });
  editor.setHighlights(SETS.focus, sets.focus, {
    color: COLORS.focus,
    priority: 80,
    className: 'cd-diff-focus',
  });
}

export function applyDiffHighlights(
  left: Editor,
  right: Editor,
  result: DiffResult,
  activeChunkId: string | null,
): void {
  const leftSets = emptySets();
  const rightSets = emptySets();
  for (const chunk of result.chunks) {
    const active = chunk.id === activeChunkId;
    collectSide(leftSets, chunk, 'left', active);
    collectSide(rightSets, chunk, 'right', active);
  }
  applySets(left, leftSets, false);
  applySets(right, rightSets, true);
}

export function clearDiffHighlights(editor: Editor): void {
  for (const name of Object.values(SETS)) {
    editor.setHighlights(name, [], {});
  }
}
