import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
  compareParagraphFormat,
  formatKey,
  readParagraphFormats,
  type FormatMap,
} from './format';

const readSample = (name: string): Uint8Array =>
  readFileSync(new URL(`../../samples/${name}`, import.meta.url));

const find = (map: FormatMap, prefix: string) =>
  [...map.values()].find((para) => para.text.startsWith(prefix));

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
});
