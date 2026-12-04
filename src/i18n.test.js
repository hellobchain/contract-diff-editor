import { afterEach, describe, expect, it } from 'vitest';
import { getLang, setLang, t } from './i18n.js';

afterEach(() => {
  setLang('zh');
});

describe('i18n', () => {
  it('defaults to Chinese', () => {
    expect(getLang()).toBe('zh');
    expect(t('nav.next')).toBe('下一处');
  });

  it('switches to English and interpolates parameters', () => {
    setLang('en');
    expect(getLang()).toBe('en');
    expect(t('nav.next')).toBe('Next');
    expect(t('stats.total', { count: 3 })).toBe('Total 3');
    expect(t('accept.batch.skippedFormat', { count: 1 })).toBe('skipped 1 format-only');
  });

  it('keeps the template when a parameter is missing', () => {
    setLang('en');
    expect(t('stats.total')).toBe('Total {count}');
  });
});
