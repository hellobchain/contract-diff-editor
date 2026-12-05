import { describe, expect, it } from 'vitest';
import { toPlainDiffState } from './diffState.js';

const sample = () => ({
  chunks: [{ id: 'a', kind: 'modified', left: { blockId: 'L1' }, right: { blockId: 'R1' } }],
  groups: [{ chunks: [] }],
  leftToRight: new Map([
    ['L1', 'R1'],
    ['L2', 'R2'],
  ]),
  rightToLeft: new Map([['R1', 'L1']]),
  stats: { modified: 1, added: 0, deleted: 0, formatted: 0, total: 1, groups: 1 },
});

describe('toPlainDiffState', () => {
  it('returns null when there is no diff', () => {
    expect(toPlainDiffState(null)).toBeNull();
    expect(toPlainDiffState(undefined)).toBeNull();
  });

  it('turns leftToRight/rightToLeft Maps into plain objects', () => {
    const plain = toPlainDiffState(sample());
    expect(plain.leftToRight).toEqual({ L1: 'R1', L2: 'R2' });
    expect(plain.rightToLeft).toEqual({ R1: 'L1' });
    expect(plain.leftToRight instanceof Map).toBe(false);
    expect(plain.rightToLeft instanceof Map).toBe(false);
  });

  it('preserves chunks, groups and stats unchanged', () => {
    const source = sample();
    const plain = toPlainDiffState(source);
    expect(plain.chunks).toBe(source.chunks);
    expect(plain.groups).toBe(source.groups);
    expect(plain.stats).toBe(source.stats);
  });
});
