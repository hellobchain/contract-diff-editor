import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readParagraphFormats } from './format';
import { readParagraphs } from './paragraphs';

const readSample = (name: string): Uint8Array =>
  readFileSync(new URL(`../../samples/${name}`, import.meta.url));

describe('readParagraphs', () => {
  it('reads body paragraphs with the same block ids and text as the format reader', () => {
    const bytes = readSample('complex-old.docx');
    const result = readParagraphs(bytes);
    expect(result.ok).toBe(true);

    const formats = readParagraphFormats(bytes);
    const body = result.paragraphs.filter((para) =>
      para.blockId.startsWith('/word/document.xml#'),
    );
    expect(body.length).toBeGreaterThan(0);
    for (const para of body) {
      expect(formats.get(para.blockId)?.text).toBe(para.text);
    }
  });

  it('reads header and footer stories after the body', () => {
    const result = readParagraphs(readSample('complex-old.docx'));
    const stories = result.paragraphs.filter((para) =>
      /^\/word\/(header|footer)\d+\.xml#/.test(para.blockId),
    );
    expect(stories.length).toBeGreaterThan(0);
    expect(stories.some((para) => para.text.includes('华信科技'))).toBe(true);
    expect(result.paragraphs.at(-1)?.blockId).toMatch(/^\/word\/footer\d+\.xml#/);
  });

  it('matches the paragraph counts the editor reports for large documents', () => {
    expect(
      readParagraphs(readSample('large-old.docx')).paragraphs.filter((para) =>
        para.blockId.startsWith('/word/document.xml#'),
      ).length,
    ).toBe(879);
    expect(
      readParagraphs(readSample('huge-old.docx')).paragraphs.filter((para) =>
        para.blockId.startsWith('/word/document.xml#'),
      ).length,
    ).toBe(5164);
  });

  it('rejects bytes that are not a DOCX package', () => {
    const result = readParagraphs(new TextEncoder().encode('not a docx'));
    expect(result.ok).toBe(false);
    expect(result.paragraphs).toEqual([]);
  });

  it('keeps inserted runs and drops deleted runs', () => {
    const result = readParagraphs(readSample('revision-new.docx'));
    expect(result.ok).toBe(true);
    const texts = result.paragraphs.map((para) => para.text);
    expect(texts).toContain('甲方应在45日内支付合同价款人民币100,000元。');
    expect(texts).toContain('除双方另有书面约定外，合同有效期为一年，自2024年1月1日起。');
    expect(texts).toContain('双方应友好协商解决争议，必要时提交仲裁。');
    expect(texts.join('\n')).not.toContain('30日内');
    expect(texts.join('\n')).not.toContain('五年');
  });
});
