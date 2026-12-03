import { describe, expect, it } from 'vitest';
import type { ChunkKind, DiffChunk } from './types';
import { findInsertAnchor } from './accept';

function chunk(kind: ChunkKind, leftId?: string, rightId?: string): DiffChunk {
  return {
    id: `${kind}:${leftId ?? ''}:${rightId ?? ''}`,
    kind,
    left: leftId
      ? { blockId: leftId, text: `left-${leftId}`, index: 0 }
      : undefined,
    right: rightId
      ? { blockId: rightId, text: `right-${rightId}`, index: 0 }
      : undefined,
    leftRanges: [],
    rightRanges: [],
    leftSensitive: [],
    rightSensitive: [],
    edits: [],
    sensitiveOnly: false,
    formatChanged: false,
    formatSummary: '',
  };
}

describe('findInsertAnchor', () => {
  it('anchors after the nearest preceding left paragraph', () => {
    const chunks = [chunk('modified', 'a', 'ra'), chunk('added', undefined, 'x'), chunk('modified', 'b', 'rb')];
    expect(findInsertAnchor(chunks, 1)).toEqual({ afterBlockId: 'a', beforeBlockId: null });
  });

  it('anchors before the next left paragraph when nothing precedes', () => {
    const chunks = [chunk('added', undefined, 'x'), chunk('modified', 'b', 'rb')];
    expect(findInsertAnchor(chunks, 0)).toEqual({ afterBlockId: null, beforeBlockId: 'b' });
  });

  it('skips deleted paragraphs when looking backwards', () => {
    const chunks = [
      chunk('modified', 'a', 'ra'),
      chunk('deleted', 'gone'),
      chunk('added', undefined, 'x'),
    ];
    expect(findInsertAnchor(chunks, 2)).toEqual({ afterBlockId: 'a', beforeBlockId: null });
  });

  it('falls back to the top when no left paragraph exists', () => {
    const chunks = [chunk('added', undefined, 'x')];
    expect(findInsertAnchor(chunks, 0)).toEqual({ afterBlockId: null, beforeBlockId: null });
  });

  it('skips added paragraphs when looking forwards', () => {
    const chunks = [
      chunk('added', undefined, 'x'),
      chunk('added', undefined, 'y'),
      chunk('modified', 'b', 'rb'),
    ];
    expect(findInsertAnchor(chunks, 1)).toEqual({ afterBlockId: null, beforeBlockId: 'b' });
  });
});
