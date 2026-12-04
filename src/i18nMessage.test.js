import { afterEach, describe, expect, it } from 'vitest';
import { setLang, t } from './i18n.js';
import { msg, renderMessage } from './i18nMessage.js';

afterEach(() => {
  setLang('zh');
});

describe('i18nMessage', () => {
  it('passes plain text through unchanged', () => {
    expect(renderMessage({ text: 'done' }, t)).toBe('done');
  });

  it('renders localized messages with literal and numeric params', () => {
    expect(renderMessage(msg('msg.keptAll', { count: 3 }), t)).toBe('已全部保留左版（3 处差异）');
  });

  it('renders nested specs and follows the current language', () => {
    const build = () =>
      msg('msg.loaded', {
        side: msg('msg.side.left'),
        name: 'a.docx',
        note: msg('msg.revisionNote'),
      });
    expect(renderMessage(build(), t)).toBe(
      '已加载左侧文档：a.docx；含修订，按最终稿比对，格式检测已暂停',
    );
    setLang('en');
    expect(renderMessage(build(), t)).toBe(
      'Loaded the left document: a.docx; tracked changes detected, comparing the final version',
    );
  });
});
