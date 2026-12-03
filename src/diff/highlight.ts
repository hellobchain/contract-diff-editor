import { acceptedTextRanges } from '@docx-editor.dev/core';
import type { Editor, HighlightRange, ParagraphText } from '@docx-editor.dev/core';
import { t } from '../i18n';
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

type ParagraphTexts = ReadonlyMap<string, ParagraphText>;

function paragraphTextsByBlock(editor: Editor): ParagraphTexts {
  const map = new Map<string, ParagraphText>();
  for (const paragraph of editor.getParagraphs()) {
    map.set(paragraph.blockId, paragraph);
  }
  return map;
}

/**
 * Diff offsets count in `acceptedText` (tracked changes accepted), while highlight
 * offsets count in the model `text`. Map one accepted range onto the model, splitting
 * it when a tracked deletion or hidden text sits inside the range.
 */
function acceptedRange(
  paragraph: ParagraphText | undefined,
  range: TextRange,
  description?: string,
): HighlightRange[] {
  if (!paragraph || range.length <= 0 || range.start < 0) return [];
  if (range.start + range.length > paragraph.acceptedText.length) return [];
  const mapped = acceptedTextRanges(paragraph, range.start, range.start + range.length);
  return description ? mapped.map((item) => ({ ...item, description })) : mapped;
}

function fullAcceptedRange(
  paragraph: ParagraphText | undefined,
  description?: string,
): HighlightRange[] {
  if (!paragraph) return [];
  return acceptedRange(
    paragraph,
    { start: 0, length: paragraph.acceptedText.length },
    description,
  );
}

function collectSide(
  sets: Sets,
  chunk: DiffChunk,
  side: 'left' | 'right',
  active: boolean,
  paragraphs: ParagraphTexts,
): void {
  const para = side === 'left' ? chunk.left : chunk.right;
  if (!para) return;
  const paragraph = paragraphs.get(para.blockId);
  const ranges = side === 'left' ? chunk.leftRanges : chunk.rightRanges;
  const sensitive = side === 'left' ? chunk.leftSensitive : chunk.rightSensitive;
  const isAddition = chunk.kind === 'added';
  const isDeletion = chunk.kind === 'deleted';

  if (isDeletion && side === 'left') {
    sets.blockStrong.push(...fullAcceptedRange(paragraph));
  } else if (isAddition && side === 'right') {
    sets.blockStrong.push(...fullAcceptedRange(paragraph));
  } else if (chunk.kind === 'modified') {
    sets.blockLight.push(...fullAcceptedRange(paragraph));
  }

  for (const range of ranges) {
    sets.inline.push(...acceptedRange(paragraph, range));
  }

  for (const mark of sensitive) {
    sets.sensitive.push(...acceptedRange(paragraph, mark, t('hl.sensitive')));
  }

  if (chunk.formatChanged) {
    const description = chunk.formatSummary
      ? t('hl.formatWith', { summary: chunk.formatSummary })
      : t('hl.format');
    sets.format.push(...fullAcceptedRange(paragraph, description));
  }

  if (active) {
    sets.focus.push(...fullAcceptedRange(paragraph));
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
  const leftParagraphs = paragraphTextsByBlock(left);
  const rightParagraphs = paragraphTextsByBlock(right);
  for (const chunk of result.chunks) {
    const active = chunk.id === activeChunkId;
    collectSide(leftSets, chunk, 'left', active, leftParagraphs);
    collectSide(rightSets, chunk, 'right', active, rightParagraphs);
  }
  applySets(left, leftSets, false);
  applySets(right, rightSets, true);
}

export function clearDiffHighlights(editor: Editor): void {
  for (const name of Object.values(SETS)) {
    editor.setHighlights(name, [], {});
  }
}
