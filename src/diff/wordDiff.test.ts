import { describe, expect, it } from 'vitest';
import { DEFAULT_RULES } from './normalize';
import type { IgnoreRules } from './normalize';
import { diffParagraphs } from './wordDiff';

const rules = (overrides: Partial<IgnoreRules>): IgnoreRules => ({
  ...DEFAULT_RULES,
  ...overrides,
});

describe('diffParagraphs', () => {
  it('records word-level edits and sensitive marks for a numeric change', () => {
    const result = diffParagraphs(
      '甲方应在 30 日内付款。',
      '甲方应在 45 日内付款。',
      DEFAULT_RULES,
    );
    expect(result.kept).toBe(true);
    expect(result.edits).toHaveLength(1);
    expect(result.edits[0].rightText).toBe('45');
    expect(result.leftRanges.length).toBeGreaterThan(0);
    expect(result.rightRanges.length).toBeGreaterThan(0);
    expect(result.leftSensitive.length).toBeGreaterThan(0);
    expect(result.rightSensitive.length).toBeGreaterThan(0);
  });

  it('treats pure insertions as zero-width left edits', () => {
    const result = diffParagraphs('乙方应当保密', '乙方应当严格保密', DEFAULT_RULES);
    expect(result.kept).toBe(true);
    expect(result.edits).toHaveLength(1);
    expect(result.edits[0].leftLength).toBe(0);
    expect(result.edits[0].rightText).toBe('严格');
    expect(result.leftRanges).toHaveLength(0);
    expect(result.rightRanges).toHaveLength(1);
  });

  it('drops whitespace-only differences under the whitespace rule', () => {
    const result = diffParagraphs('付款 期限 为 30 天', '付款期限为30天', DEFAULT_RULES);
    expect(result.kept).toBe(false);
    expect(result.edits).toHaveLength(0);
  });

  it('keeps differences when the whitespace rule is off', () => {
    const result = diffParagraphs(
      '付款 期限',
      '付款期限',
      rules({ whitespace: false }),
    );
    expect(result.kept).toBe(true);
  });

  it('drops date-only differences when the date rule is on', () => {
    const result = diffParagraphs(
      '生效日期：2024年1月1日',
      '生效日期：2024/01/01',
      rules({ dates: true }),
    );
    expect(result.kept).toBe(false);
  });

  it('keeps sensitive amounts even when ignore rules would drop the surrounding change', () => {
    const result = diffParagraphs(
      '违约金为 100,000 元',
      '违约金为 100000 元',
      rules({ fullwidth: true }),
    );
    expect(result.kept).toBe(true);
    expect(result.leftSensitive.some((mark) => mark.kind === 'amount')).toBe(true);
    expect(result.edits.some((edit) => edit.rightText === '')).toBe(true);
  });

  it('drops company-name-only differences when configured', () => {
    const result = diffParagraphs(
      '甲方：晨光科技有限公司',
      '甲方：晨光公司',
      rules({ companyNames: true, companyKeywords: ['晨光科技有限公司', '晨光公司'] }),
    );
    expect(result.kept).toBe(false);
  });
});
