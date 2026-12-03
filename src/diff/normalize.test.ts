import { describe, expect, it } from 'vitest';
import {
  DATE_PATTERN,
  DEFAULT_RULES,
  isOnlyDates,
  normalizeText,
  replaceCompanyNames,
  textsEqual,
  toHalfwidth,
} from './normalize';
import type { IgnoreRules } from './normalize';

const rules = (overrides: Partial<IgnoreRules>): IgnoreRules => ({
  ...DEFAULT_RULES,
  ...overrides,
});

describe('toHalfwidth', () => {
  it('converts fullwidth characters and ideographic spaces', () => {
    expect(toHalfwidth('ＡＢＣ１２３　％')).toBe('ABC123 %');
  });
});

describe('replaceCompanyNames', () => {
  it('replaces configured names case-insensitively', () => {
    expect(replaceCompanyNames('ACME 与晨光科技', ['acme', '晨光科技'])).toBe(
      '〔公司〕 与〔公司〕',
    );
  });
});

describe('normalizeText', () => {
  it('strips whitespace and normalises width', () => {
    expect(normalizeText('甲 方 ： 晨 光', rules({}))).toBe('甲方:晨光');
  });

  it('canonicalises dates when the date rule is on', () => {
    const withDates = rules({ dates: true });
    expect(normalizeText('2024年1月1日', withDates)).toBe('〔日期〕');
    expect(normalizeText('2024/01/01', withDates)).toBe('〔日期〕');
    expect(textsEqual('合同于2024年1月1日生效', '合同于2024/01/01生效', withDates)).toBe(true);
  });

  it('leaves dates alone when the rule is off', () => {
    expect(normalizeText('2024年1月1日', rules({ dates: false }))).toBe('2024年1月1日');
  });

  it('replaces company keywords only when enabled', () => {
    const off = rules({ companyKeywords: ['晨光科技'] });
    const on = rules({ companyNames: true, companyKeywords: ['晨光科技'] });
    expect(normalizeText('晨光科技', off)).toBe('晨光科技');
    expect(normalizeText('晨光科技', on)).toBe('〔公司〕');
  });
});

describe('date helpers', () => {
  it('detects date-only text', () => {
    expect(isOnlyDates('2024-01-01')).toBe(true);
    expect(isOnlyDates('签署于2024年1月1日。')).toBe(false);
    expect('2024-01-01'.replace(DATE_PATTERN, '')).toBe('');
  });
});
