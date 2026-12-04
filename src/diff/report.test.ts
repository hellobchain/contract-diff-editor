import { afterEach, describe, expect, it } from 'vitest';
import { setLang } from '../i18n';
import { buildDiffReport, diffReportFileName, type DiffReportInput } from './report';
import type { DiffChunk, DiffResult } from './types';

function chunk(overrides: Partial<DiffChunk> = {}): DiffChunk {
  return {
    id: 'c1',
    kind: 'modified',
    left: { blockId: 'left:0', text: '金额 10 <元>', index: 0 },
    right: { blockId: 'right:0', text: '金额 12 <元>', index: 0 },
    leftRanges: [],
    rightRanges: [],
    leftSensitive: [],
    rightSensitive: [],
    edits: [],
    sensitiveOnly: false,
    formatChanged: false,
    formatSummary: '',
    ...overrides,
  };
}

function result(chunks: DiffChunk[]): DiffResult {
  return {
    chunks,
    groups: [],
    leftToRight: new Map(),
    rightToLeft: new Map(),
    stats: {
      modified: chunks.filter((item) => item.kind === 'modified').length,
      added: chunks.filter((item) => item.kind === 'added').length,
      deleted: chunks.filter((item) => item.kind === 'deleted').length,
      formatted: chunks.filter((item) => item.formatChanged).length,
      total: chunks.length,
      groups: chunks.length,
    },
  };
}

function input(overrides: Partial<DiffReportInput> = {}): DiffReportInput {
  return {
    result: result([chunk()]),
    leftName: 'old.docx',
    rightName: 'new.docx',
    rules: {
      whitespace: true,
      fullwidth: false,
      dates: true,
      companyNames: true,
      companyKeywords: ['示例公司'],
    },
    kept: new Set(),
    generatedAt: new Date('2026-12-04T10:00:00Z'),
    ...overrides,
  };
}

afterEach(() => {
  setLang('zh');
});

describe('diff report', () => {
  it('renders a standalone zh report with escaped text', () => {
    const html = buildDiffReport(input());
    expect(html).toContain('<!doctype html>');
    expect(html).toContain('合同差异报告');
    expect(html).toContain('old.docx');
    expect(html).toContain('new.docx');
    expect(html).toContain('修改 1');
    expect(html).toContain('金额 10 &lt;元&gt;');
    expect(html).not.toContain('金额 10 <元>');
    expect(html).toContain('示例公司');
  });

  it('follows the current language', () => {
    setLang('en');
    const html = buildDiffReport(input());
    expect(html).toContain('Contract Diff Report');
    expect(html).toContain('Differences');
    expect(html).toContain('Modified 1');
  });

  it('marks kept and format-only rows in notes', () => {
    const html = buildDiffReport(
      input({
        result: result([
          chunk({ formatChanged: true, formatSummary: '加粗' }),
          chunk({ id: 'c2', kind: 'added', left: undefined }),
        ]),
        kept: new Set(['c2']),
      }),
    );
    expect(html).toContain('格式：加粗');
    expect(html).toContain('已保留左版');
    expect(html).toContain('（空）');
  });

  it('shows the empty state and builds the file name', () => {
    const html = buildDiffReport(input({ result: result([]) }));
    expect(html).toContain('当前没有差异');
    expect(diffReportFileName('合同.docx')).toBe('合同-差异报告.html');
    expect(diffReportFileName(null)).toBe('比对结果-差异报告.html');
  });
});
