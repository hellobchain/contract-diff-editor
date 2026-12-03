import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readParagraphFormats } from './format';
import {
  compareParagraphFormat,
  formatKey,
  type FormatMap,
  type ParagraphFormat,
  type RunFormat,
} from './formatCompare';

const readSample = (name: string): Uint8Array =>
  readFileSync(new URL(`../../samples/${name}`, import.meta.url));

const find = (map: FormatMap, prefix: string) =>
  [...map.values()].find((para) => para.text.startsWith(prefix));

const runFormat = (overrides: Partial<RunFormat> = {}): RunFormat => ({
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

const paragraphFormat = (overrides: Partial<ParagraphFormat> = {}): ParagraphFormat => ({
  blockId: 'p',
  text: 'same text',
  styleId: null,
  alignment: null,
  indentLeft: null,
  indentRight: null,
  firstLineIndent: null,
  spacingBefore: null,
  spacingAfter: null,
  lineSpacing: null,
  numbering: null,
  runs: [runFormat()],
  ...overrides,
});

describe('readParagraphFormats', () => {
  const oldFormats = readParagraphFormats(readSample('complex-old.docx'));
  const newFormats = readParagraphFormats(readSample('complex-new.docx'));

  it('reads body paragraphs including table cells', () => {
    expect(oldFormats.size).toBeGreaterThan(10);
    expect([...oldFormats.values()].some((para) => para.text === '10')).toBe(true);
    expect([...newFormats.values()].some((para) => para.text === '12')).toBe(true);
  });

  it('excludes header and footer stories', () => {
    const texts = [...oldFormats.values()].map((para) => para.text).join('\n');
    expect(texts).not.toContain('法务部存档');
    expect(texts).not.toContain('设备采购合同（机密）');
  });

  it('detects bold and font-size changes on unchanged text', () => {
    const prefix = '乙方应在收到预付款后';
    const oldPara = find(oldFormats, prefix);
    const newPara = find(newFormats, prefix);
    expect(oldPara).toBeTruthy();
    expect(newPara).toBeTruthy();
    expect(formatKey(oldPara!)).not.toBe(formatKey(newPara!));
    const summary = compareParagraphFormat(oldPara!, newPara!);
    expect(summary).toContain('加粗');
    expect(summary).toContain('字号');
  });

  it('reports no formatting change for identical paragraphs', () => {
    const oldPara = find(oldFormats, '第五条 特别约定');
    const newPara = find(newFormats, '第五条 特别约定');
    expect(oldPara && newPara).toBeTruthy();
    expect(compareParagraphFormat(oldPara!, newPara!)).toBeNull();
  });

  it('detects run color, highlight and script changes', () => {
    const base = paragraphFormat();
    expect(
      compareParagraphFormat(base, paragraphFormat({ runs: [runFormat({ color: 'FF0000' })] })),
    ).toContain('颜色');
    expect(
      compareParagraphFormat(base, paragraphFormat({ runs: [runFormat({ highlight: 'yellow' })] })),
    ).toContain('高亮');
    expect(
      compareParagraphFormat(
        base,
        paragraphFormat({ runs: [runFormat({ verticalAlign: 'superscript' })] }),
      ),
    ).toContain('上下标');
  });

  it('detects paragraph alignment, indentation, spacing and numbering', () => {
    const base = paragraphFormat();
    expect(compareParagraphFormat(base, paragraphFormat({ alignment: 'center' }))).toContain(
      '对齐方式',
    );
    expect(compareParagraphFormat(base, paragraphFormat({ indentLeft: 420 }))).toContain('缩进');
    expect(compareParagraphFormat(base, paragraphFormat({ firstLineIndent: 420 }))).toContain(
      '缩进',
    );
    expect(compareParagraphFormat(base, paragraphFormat({ lineSpacing: '360/auto' }))).toContain(
      '行距',
    );
    expect(compareParagraphFormat(base, paragraphFormat({ spacingBefore: 120 }))).toContain(
      '段间距',
    );
    expect(compareParagraphFormat(base, paragraphFormat({ numbering: '1/0' }))).toContain('编号');
    expect(formatKey(base)).not.toBe(formatKey(paragraphFormat({ alignment: 'center' })));
    expect(compareParagraphFormat(base, paragraphFormat())).toBeNull();
  });
});
