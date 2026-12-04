import { describe, expect, it } from 'vitest';
import { computeSimilarity, formatSimilarity } from './similarity';
import type { DiffChunk, ParaInfo } from './types';

function para(blockId: string, text: string, index = 0): ParaInfo {
  return { blockId, text, index };
}

function chunk(partial: Partial<DiffChunk> & Pick<DiffChunk, 'kind'>): DiffChunk {
  return {
    id: 'chunk',
    leftRanges: [],
    rightRanges: [],
    leftSensitive: [],
    rightSensitive: [],
    edits: [],
    sensitiveOnly: false,
    formatChanged: false,
    formatSummary: '',
    ...partial,
  };
}

describe('computeSimilarity', () => {
  it('is 1 when nothing changed', () => {
    const left = [para('l1', '合同价款人民币100,000元。')];
    const right = [para('r1', '合同价款人民币100,000元。')];
    const similarity = computeSimilarity([], left, right);
    expect(similarity.ratio).toBe(1);
    expect(similarity.changedChars).toBe(0);
  });

  it('is 1 when both sides are empty', () => {
    expect(computeSimilarity([], [], []).ratio).toBe(1);
  });

  it('counts replaced characters on both sides', () => {
    const left = [para('l1', 'abcd')];
    const right = [para('r1', 'abXY')];
    const chunks = [
      chunk({
        kind: 'modified',
        left: left[0],
        right: right[0],
        leftRanges: [{ start: 2, length: 2 }],
        rightRanges: [{ start: 2, length: 2 }],
      }),
    ];
    const similarity = computeSimilarity(chunks, left, right);
    expect(similarity.changedChars).toBe(4);
    expect(similarity.ratio).toBe(0.5);
  });

  it('counts added and deleted paragraphs by their full length', () => {
    const left = [para('l1', 'abcd')];
    const right = [para('r1', 'abcd'), para('r2', 'wxyz', 1)];
    const chunks = [
      chunk({
        kind: 'added',
        right: right[1],
        rightRanges: [{ start: 0, length: 4 }],
      }),
    ];
    expect(computeSimilarity(chunks, left, right).ratio).toBeCloseTo(1 - 4 / 12, 10);
  });

  it('ignores format-only differences', () => {
    const left = [para('l1', 'abcd')];
    const right = [para('r1', 'abcd')];
    const chunks = [
      chunk({ kind: 'modified', left: left[0], right: right[0], formatChanged: true }),
    ];
    expect(computeSimilarity(chunks, left, right).ratio).toBe(1);
  });
});

describe('formatSimilarity', () => {
  it('renders a percentage with one decimal', () => {
    expect(formatSimilarity(1)).toBe('100.0%');
    expect(formatSimilarity(0.9644)).toBe('96.4%');
  });
});
