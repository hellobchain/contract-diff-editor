import { describe, expect, it } from 'vitest';
import type { DocxEditorInstance } from '@docx-editor.dev/core';
import type { ChunkKind, DiffChunk } from './types';
import { acceptAllChunks, findInsertAnchor } from './accept';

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

function fakeInstance(): DocxEditorInstance {
  return {
    exec: () => ({ ok: true, changed: true }),
  } as unknown as DocxEditorInstance;
}

describe('acceptAllChunks', () => {
  it('accepts text chunks and skips format-only and kept chunks', async () => {
    const textChunk: DiffChunk = {
      ...chunk('modified', 'a', 'ra'),
      edits: [{ leftStart: 0, leftLength: 4, rightText: 'RIGHT' }],
    };
    const formatChunk: DiffChunk = {
      ...chunk('modified', 'b', 'rb'),
      formatChanged: true,
      formatSummary: '加粗',
    };
    const keptChunk: DiffChunk = {
      ...chunk('modified', 'c', 'rc'),
      edits: [{ leftStart: 0, leftLength: 4, rightText: 'NO' }],
    };
    const outcome = await acceptAllChunks(
      fakeInstance(),
      [textChunk, formatChunk, keptChunk],
      new Map(),
      new Set([keptChunk.id]),
    );
    expect(outcome.modified).toBe(1);
    expect(outcome.skippedFormat).toBe(1);
    expect(outcome.failed).toBe(0);
    expect(outcome.acceptedIds).toEqual([textChunk.id]);
    expect(outcome.message).toContain('修改 1 处');
    expect(outcome.message).toContain('跳过 1 处仅格式差异');
  });

  it('reports an empty diff set as nothing to accept', async () => {
    const outcome = await acceptAllChunks(fakeInstance(), [], new Map());
    expect(outcome.changed).toBe(false);
    expect(outcome.message).toBe('没有可批量接受的差异');
  });
});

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
