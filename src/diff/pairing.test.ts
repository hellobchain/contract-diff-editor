import { describe, expect, it } from 'vitest';
import type { ParaInfo } from './types';
import { DEFAULT_RULES } from './normalize';
import { alignParagraphs, pairSections, textSimilarity } from './pairing';
import { buildSections } from './clause';

const para = (blockId: string, text: string, index: number): ParaInfo => ({
  blockId,
  text,
  index,
});

describe('textSimilarity', () => {
  it('ignores whitespace and width differences', () => {
    expect(textSimilarity('甲方 应付款', '甲方应付款', DEFAULT_RULES)).toBe(1);
    expect(textSimilarity('ＡＢＣ', 'ABC', DEFAULT_RULES)).toBe(1);
  });
});

describe('alignParagraphs', () => {
  it('pairs similar paragraphs and isolates insertions', () => {
    const left = [
      para('l1', '甲方应在 30 日内付款。', 0),
      para('l2', '乙方应保守商业秘密。', 1),
    ];
    const right = [
      para('r1', '甲方应在 45 日内付款。', 0),
      para('r2', '新增：验收标准另行约定。', 1),
      para('r3', '乙方应保守商业秘密。', 2),
    ];
    const steps = alignParagraphs(left, right, DEFAULT_RULES);
    expect(steps.map((step) => step.type)).toEqual(['pair', 'right', 'pair']);
  });

  it('marks unmatched left paragraphs as deletions', () => {
    const steps = alignParagraphs(
      [para('l1', '完全无关的旧条款内容甲。', 0)],
      [para('r1', '另一个主题的表述乙。', 0)],
      DEFAULT_RULES,
    );
    const types = steps.map((step) => step.type).sort();
    expect(types).toEqual(['left', 'right']);
  });

  it('pairs short table cell values by structural block path', () => {
    const path = '/word/document.xml#0.0.6.3.1.1';
    const steps = alignParagraphs([para(path, '10', 0)], [para(path, '12', 0)], DEFAULT_RULES);
    expect(steps.map((step) => step.type)).toEqual(['pair']);
  });

  it('pairs short table cell values after the table index shifted', () => {
    const steps = alignParagraphs(
      [para('/word/document.xml#0.0.6.3.1.1', '10', 0)],
      [para('/word/document.xml#0.0.4.3.1.1', '12', 0)],
      DEFAULT_RULES,
    );
    expect(steps.map((step) => step.type)).toEqual(['pair']);
  });

  it('does not structurally pair cells at different coordinates', () => {
    const steps = alignParagraphs(
      [para('/word/document.xml#0.0.6.3.1.1', '10', 0)],
      [para('/word/document.xml#0.0.6.4.1.1', '12', 0)],
      DEFAULT_RULES,
    );
    expect(steps.map((step) => step.type).sort()).toEqual(['left', 'right']);
  });

  it('does not structurally pair unrelated short top-level paragraphs', () => {
    const path = '/word/document.xml#0.0.9';
    const steps = alignParagraphs([para(path, '10', 0)], [para(path, '12', 0)], DEFAULT_RULES);
    expect(steps.map((step) => step.type).sort()).toEqual(['left', 'right']);
  });
});

describe('pairSections', () => {
  it('keeps clause pairs aligned after reordering', () => {
    const left = buildSections([
      para('l-h1', '第一条 定义', 0),
      para('l-p1', '“产品”指合同项下货物。', 1),
      para('l-h2', '第二条 付款', 2),
      para('l-p2', '甲方应在 30 日内付款。', 3),
      para('l-h3', '第三条 保密', 4),
      para('l-p3', '双方应对保密信息保密。', 5),
    ]);
    const right = buildSections([
      para('r-h1', '第一条 定义', 0),
      para('r-p1', '“产品”指合同项下货物。', 1),
      para('r-h3', '第三条 保密', 2),
      para('r-p3', '双方应对保密信息保密。', 3),
      para('r-h2', '第二条 付款', 4),
      para('r-p2', '甲方应在 45 日内付款。', 5),
    ]);

    const pairs = pairSections(left, right, DEFAULT_RULES);
    const paired = new Map(
      pairs
        .filter((pair) => pair.left && pair.right)
        .map((pair) => [pair.left!.key, pair.right!.key]),
    );
    expect(paired.get('条:一')).toBe('条:一');
    expect(paired.get('条:二')).toBe('条:二');
    expect(paired.get('条:三')).toBe('条:三');
  });

  it('inserts right-only sections next to their nearest paired neighbour', () => {
    const left = buildSections([
      para('l-h1', '第一条 定义', 0),
      para('l-h2', '第二条 付款', 1),
    ]);
    const right = buildSections([
      para('r-h1', '第一条 定义', 0),
      para('r-h2', '第二条 付款', 1),
      para('r-h4', '第四条 争议解决', 2),
      para('r-p4', '争议提交仲裁委员会解决。', 3),
    ]);
    const pairs = pairSections(left, right, DEFAULT_RULES);
    const last = pairs[pairs.length - 1];
    expect(last.left).toBeUndefined();
    expect(last.right?.key).toBe('条:四');
  });
});
