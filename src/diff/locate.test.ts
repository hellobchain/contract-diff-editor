import { describe, expect, it } from 'vitest';
import type { DiffChunk, ParaInfo } from './types';
import { findChunkIndexByBlockId } from './locate';

const para = (blockId: string, text: string): ParaInfo => ({ blockId, text, index: 0 });

const chunk = (left?: ParaInfo, right?: ParaInfo): DiffChunk => ({
  id: `${left?.blockId ?? ''}:${right?.blockId ?? ''}`,
  kind: left && right ? 'modified' : left ? 'deleted' : 'added',
  left,
  right,
  leftRanges: [],
  rightRanges: [],
  leftSensitive: [],
  rightSensitive: [],
  edits: [],
  sensitiveOnly: false,
  formatChanged: false,
  formatSummary: '',
});

describe('findChunkIndexByBlockId', () => {
  const chunks = [
    chunk(para('l1', '旧'), para('r1', '新')),
    chunk(undefined, para('r2', '新增')),
    chunk(para('l3', '删除'), undefined),
  ];

  it('finds the chunk that owns a paragraph on the given side', () => {
    expect(findChunkIndexByBlockId(chunks, 'left', 'l1')).toBe(0);
    expect(findChunkIndexByBlockId(chunks, 'right', 'r2')).toBe(1);
    expect(findChunkIndexByBlockId(chunks, 'left', 'l3')).toBe(2);
  });

  it('returns -1 when the side has no such paragraph', () => {
    expect(findChunkIndexByBlockId(chunks, 'right', 'l1')).toBe(-1);
    expect(findChunkIndexByBlockId(chunks, 'left', 'r2')).toBe(-1);
    expect(findChunkIndexByBlockId(chunks, 'left', 'missing')).toBe(-1);
  });
});
