import { describe, expect, it } from 'vitest';
import type { ParaInfo } from './types';
import { DEFAULT_RULES } from './normalize';
import type { IgnoreRules } from './normalize';
import { computeDiff, toParaInfos } from './engine';

const para = (blockId: string, text: string, index: number): ParaInfo => ({
  blockId,
  text,
  index,
});

const leftParas: ParaInfo[] = [
  para('l0', '本合同由甲乙双方于 2024 年 1 月 1 日签订。', 0),
  para('l1', '第一条 定义', 1),
  para('l2', '“产品”指合同项下货物。', 2),
  para('l3', '第二条 付款', 3),
  para('l4', '甲方应在 30 日内付款。', 4),
  para('l5', '第三条 保密', 5),
  para('l6', '双方应对保密信息保密。', 6),
];

const rightParas: ParaInfo[] = [
  para('r0', '本合同由甲乙双方于 2024 年 1 月 1 日签订。', 0),
  para('r1', '第一条 定义', 1),
  para('r2', '“产品”指合同项下货物。', 2),
  para('r5', '第三条 保密', 3),
  para('r6', '双方应对保密信息保密。', 4),
  para('r3', '第二条 付款', 5),
  para('r4', '甲方应在 45 日内付款。', 6),
  para('r7', '第四条 争议解决', 7),
  para('r8', '争议提交仲裁委员会解决。', 8),
];

const rules = (overrides: Partial<IgnoreRules>): IgnoreRules => ({
  ...DEFAULT_RULES,
  ...overrides,
});

describe('computeDiff', () => {
  const result = computeDiff(leftParas, rightParas, DEFAULT_RULES);

  it('detects the modified payment term across a reordered clause', () => {
    const modified = result.chunks.filter((chunk) => chunk.kind === 'modified');
    expect(modified).toHaveLength(1);
    expect(modified[0].left?.blockId).toBe('l4');
    expect(modified[0].right?.blockId).toBe('r4');
    expect(modified[0].edits.length).toBeGreaterThan(0);
    expect(modified[0].leftSensitive.length).toBeGreaterThan(0);
  });

  it('reports the new clause as added paragraphs', () => {
    const added = result.chunks.filter((chunk) => chunk.kind === 'added');
    expect(added.map((chunk) => chunk.right?.blockId)).toEqual(['r7', 'r8']);
  });

  it('has no deletions when clauses only move', () => {
    expect(result.stats.deleted).toBe(0);
    expect(result.stats.modified).toBe(1);
    expect(result.stats.added).toBe(2);
    expect(result.stats.total).toBe(3);
  });

  it('keeps paragraph pairing maps for unchanged clauses', () => {
    expect(result.leftToRight.get('l6')).toBe('r6');
    expect(result.rightToLeft.get('r6')).toBe('l6');
    expect(result.leftToRight.get('l4')).toBe('r4');
  });

  it('produces stable chunk ids', () => {
    const again = computeDiff(leftParas, rightParas, DEFAULT_RULES);
    expect(again.chunks.map((chunk) => chunk.id)).toEqual(
      result.chunks.map((chunk) => chunk.id),
    );
  });

  it('collapses whitespace-only differences', () => {
    const quiet = computeDiff(
      [para('a', '甲方应在 30 日内付款。', 0)],
      [para('b', '甲方应在30日内付款。', 0)],
      rules({ whitespace: true }),
    );
    expect(quiet.chunks).toHaveLength(0);
    expect(quiet.stats.total).toBe(0);
  });

  it('ignores date-only changes when the date rule is on', () => {
    const quiet = computeDiff(
      [para('a', '签订日期：2024年1月1日。', 0)],
      [para('b', '签订日期：2024/01/01。', 0)],
      rules({ dates: true }),
    );
    expect(quiet.chunks).toHaveLength(0);
  });

  it('groups adjacent added chunks together', () => {
    expect(result.groups.length).toBeGreaterThanOrEqual(1);
    const addedGroup = result.groups.find((group) =>
      group.chunks.some((chunk) => chunk.kind === 'added'),
    );
    expect(addedGroup?.chunks).toHaveLength(2);
  });
});

describe('toParaInfos', () => {
  it('adapts editor paragraphs and assigns indices', () => {
    const infos = toParaInfos([
      { blockId: 'x', text: '甲' },
      { blockId: 'y', text: '乙' },
    ]);
    expect(infos).toEqual([
      { blockId: 'x', text: '甲', index: 0 },
      { blockId: 'y', text: '乙', index: 1 },
    ]);
  });
});
