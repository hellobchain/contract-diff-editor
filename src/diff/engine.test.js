import { describe, expect, it } from 'vitest';
import { DEFAULT_RULES } from './normalize.js';
import { computeDiff, computeScopedDiff, toParaInfos } from './engine.js';

const para = (blockId, text, index) => ({
  blockId,
  text,
  index,
});

const run = (overrides = {}) => ({
  bold: false,
  italic: false,
  underline: false,
  strike: false,
  sizePt: null,
  font: null,
  color: null,
  highlight: null,
  verticalAlign: null,
  ...overrides,
});

const format = (blockId, text, runs, styleId = null) => ({
  blockId,
  text,
  runs,
  styleId,
  alignment: null,
  indentLeft: null,
  indentRight: null,
  firstLineIndent: null,
  spacingBefore: null,
  spacingAfter: null,
  lineSpacing: null,
  numbering: null,
});

const leftParas = [
  para('l0', '本合同由甲乙双方于 2024 年 1 月 1 日签订。', 0),
  para('l1', '第一条 定义', 1),
  para('l2', '“产品”指合同项下货物。', 2),
  para('l3', '第二条 付款', 3),
  para('l4', '甲方应在 30 日内付款。', 4),
  para('l5', '第三条 保密', 5),
  para('l6', '双方应对保密信息保密。', 6),
];

const rightParas = [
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

const rules = (overrides) => ({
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

  it('reports the new clause paragraphs', () => {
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
    expect(again.chunks.map((chunk) => chunk.id)).toEqual(result.chunks.map((chunk) => chunk.id));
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

  it('reports only the removed paragraph when an article paragraph is deleted', () => {
    const res = computeDiff(
      [
        para('h4', '第4条 付款', 0),
        para('l1', '第4条第1款：金额人民币100元。', 1),
        para('l2', '第4条第2款：期限为30日。', 2),
        para('l3', '第4条第3款：验收标准以附件为准。', 3),
      ],
      [
        para('h4', '第4条 付款', 0),
        para('r1', '第4条第1款：金额人民币100元。', 1),
        para('r3', '第4条第3款：验收标准以附件为准。', 2),
      ],
      DEFAULT_RULES,
    );
    expect(res.chunks.map((chunk) => chunk.kind)).toEqual(['deleted']);
    expect(res.chunks[0].left?.blockId).toBe('l2');
  });

  it('cancels identical paragraphs that only moved between sections', () => {
    const moved = computeDiff(
      [
        para('l1', '第一条 定义', 0),
        para('l2', '共同适用的定义条款。', 1),
        para('l3', '第二条 付款', 2),
        para('l4', '付款方式为转账。', 3),
      ],
      [
        para('r1', '第一条 定义', 0),
        para('r3', '第二条 付款', 1),
        para('r4', '付款方式为转账。', 2),
        para('r2', '共同适用的定义条款。', 3),
      ],
      DEFAULT_RULES,
    );
    expect(moved.chunks).toHaveLength(0);
    expect(moved.leftToRight.get('l2')).toBe('r2');
    expect(moved.rightToLeft.get('r2')).toBe('l2');
  });

  it('reports format-only changes when format maps are provided', () => {
    const formats = {
      left: new Map([['a', format('a', '特别约定', [run({ sizePt: 11 })])]]),
      right: new Map([['b', format('b', '特别约定', [run({ bold: true, sizePt: 13 })])]]),
    };
    const res = computeDiff(
      [para('a', '特别约定', 0)],
      [para('b', '特别约定', 0)],
      DEFAULT_RULES,
      formats,
    );
    expect(res.chunks).toHaveLength(1);
    const chunk = res.chunks[0];
    expect(chunk.kind).toBe('modified');
    expect(chunk.edits).toHaveLength(0);
    expect(chunk.formatChanged).toBe(true);
    expect(chunk.formatSummary).toContain('加粗');
    expect(chunk.formatSummary).toContain('字号');
    expect(res.stats.formatted).toBe(1);
  });

  it('marks text changes that also changed formatting', () => {
    const formats = {
      left: new Map([['a', format('a', '甲方应在30日内付款。', [run()])]]),
      right: new Map([
        ['b', format('b', '甲方应在45日内付款。', [run({ bold: true, sizePt: 12 })])],
      ]),
    };
    const res = computeDiff(
      [para('a', '甲方应在30日内付款。', 0)],
      [para('b', '甲方应在45日内付款。', 0)],
      DEFAULT_RULES,
      formats,
    );
    expect(res.chunks).toHaveLength(1);
    expect(res.chunks[0].edits.length).toBeGreaterThan(0);
    expect(res.chunks[0].formatChanged).toBe(true);
    expect(res.chunks[0].formatSummary).toContain('加粗');
  });
});

describe('computeScopedDiff', () => {
  const bodyId = (index) => `/word/document.xml#0.0.${index}`;
  const headerId = '/word/header1.xml#0.0';
  const footerId = '/word/footer1.xml#0.0';

  it('skips header and footer paragraphs by default', () => {
    const result = computeScopedDiff(
      [para(bodyId(0), '正文。', 0), para(headerId, '旧页眉', 1)],
      [para(bodyId(0), '正文。', 0), para(headerId, '新页眉', 1)],
      DEFAULT_RULES,
    );
    expect(result.chunks).toHaveLength(0);
  });

  it('diffs header and footer parts when enabled', () => {
    const result = computeScopedDiff(
      [para(bodyId(0), '正文。', 0), para(headerId, '旧页眉', 1), para(footerId, '页脚', 2)],
      [para(bodyId(0), '正文。', 0), para(headerId, '新页眉', 1), para(footerId, '页脚', 2)],
      DEFAULT_RULES,
      undefined,
      true,
    );
    expect(result.chunks).toHaveLength(1);
    expect(result.chunks[0].left?.blockId).toBe(headerId);
    expect(result.chunks[0].right?.blockId).toBe(headerId);
    expect(result.stats.modified).toBe(1);
    expect(result.stats.total).toBe(1);
  });

  it('does not cancel identical text across story boundaries', () => {
    const result = computeScopedDiff(
      [para(bodyId(0), '正文。', 0), para(headerId, '共享声明', 1)],
      [para(bodyId(0), '正文。', 0), para(bodyId(1), '共享声明', 1)],
      DEFAULT_RULES,
      undefined,
      true,
    );
    expect(result.chunks.map((chunk) => chunk.kind).sort()).toEqual(['added', 'deleted']);
    expect(result.leftToRight.has(headerId)).toBe(false);
  });

  it('skips footnotes by default and diffs them when enabled', () => {
    const footnoteId = '/word/footnotes.xml#0.0';
    const skipped = computeScopedDiff(
      [para(bodyId(0), '正文。', 0), para(footnoteId, '旧脚注', 1)],
      [para(bodyId(0), '正文。', 0), para(footnoteId, '新脚注', 1)],
      DEFAULT_RULES,
    );
    expect(skipped.chunks).toHaveLength(0);

    const enabled = computeScopedDiff(
      [para(bodyId(0), '正文。', 0), para(footnoteId, '旧脚注', 1)],
      [para(bodyId(0), '正文。', 0), para(footnoteId, '新脚注', 1)],
      DEFAULT_RULES,
      undefined,
      true,
    );
    expect(enabled.chunks).toHaveLength(1);
    expect(enabled.chunks[0].left?.blockId).toBe(footnoteId);
    expect(enabled.stats.modified).toBe(1);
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

  it('prefers acceptedText so tracked changes compare final version', () => {
    const infos = toParaInfos([
      { blockId: 'x', text: '甲方应在30日45日内付款', acceptedText: '甲方应在45日内付款' },
    ]);
    expect(infos[0].text).toBe('甲方应在45日内付款');
  });
});
